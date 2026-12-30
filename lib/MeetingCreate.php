<?php
declare(strict_types=1);

require_once __DIR__ . '/ConfirmedWrite.php';
require_once __DIR__ . '/TaskCreate.php';

/**
 * Creates a Meeting item (Meetings list) the way the Meeting Tool does: status Scheduled, Online, Microsoft Teams, ALWAYS the one fixed
 * Teams join link. The caller becomes the Organizer. Preview first, real write only with the confirmToken.
 */
final class MeetingCreate
{
    public const LINK = 'https://teams.microsoft.com/meet/321215658970957?p=kizRK6Lx73gEQgk7hf';
    private const TYPES = ['Internal', 'Client', 'Project', 'Review', 'Planning', 'Stand-up'];

    public function __construct(private SharePoint $sp, private array $config, private ConfirmedWrite $cw, private TaskCreate $people)
    {
    }

    private function list(): string
    {
        return "https://graph.microsoft.com/v1.0/sites/{$this->config['sharepoint']['siteId']}/lists/{$this->config['sharepoint']['meetingsListId']}";
    }

    private function h(): array
    {
        return ['Authorization' => 'Bearer ' . $this->sp->getAccessToken(), 'Prefer' => 'HonorNonIndexedQueriesWarningMayFailRandomly'];
    }

    public function run(array $a, array $caller): array
    {
        $email = mb_strtolower(trim((string) ($caller['email'] ?? '')));
        if ($email === '') {
            throw new RuntimeException('Creating a meeting needs a signed-in person (they become the Organizer). Nothing was created.');
        }
        $title = trim(preg_replace('/\s+/u', ' ', (string) ($a['title'] ?? '')));
        if ($title === '' || mb_strlen($title) > 255) {
            throw new RuntimeException('title is required (max 255 characters).');
        }
        $tzName = trim((string) ($a['timeZone'] ?? '')) ?: 'Asia/Calcutta';
        try {
            $tz = new DateTimeZone($tzName === 'Asia/Calcutta' ? 'Asia/Kolkata' : $tzName);
            $start = new DateTimeImmutable((string) ($a['start'] ?? ''), $tz);
        } catch (Throwable $e) {
            throw new RuntimeException('start is required as local date and time, e.g. "2026-12-31 15:00" (India time unless timeZone is given).');
        }
        $minutes = (int) ($a['durationMinutes'] ?? 30);
        if ($minutes < 15 || $minutes > 600) {
            throw new RuntimeException('durationMinutes must be between 15 and 600 (default 30).');
        }
        if ($start->getTimestamp() < time() - 3600) {
            throw new RuntimeException('start is in the past. Nothing was created.');
        }
        $end = $start->modify("+$minutes minutes");
        $type = $this->pick((string) ($a['meetingType'] ?? 'Internal'), self::TYPES, 'meetingType');
        $vis = $this->pick((string) ($a['visibility'] ?? 'Personal'), ['Global', 'Personal'], 'visibility');

        $me = $this->people->resolvePeople([$email]);
        if (!$me) {
            throw new RuntimeException('Your sign-in email is not in the Task Users list, so you cannot be set as Organizer. Nothing was created.');
        }
        $ids = [$me[0]['id'] => 'Organizer'];
        $names = [$me[0]['name'] . ' (Organizer)'];
        foreach ($this->people->resolvePeople((array) ($a['participants'] ?? [])) as $p) {
            if (!isset($ids[$p['id']])) {
                $ids[$p['id']] = 'Participant';
                $names[] = $p['name'];
            }
        }
        $desc = trim((string) ($a['description'] ?? ''));
        $html = '<div>' . ($desc !== '' ? nl2br(htmlspecialchars($desc, ENT_QUOTES)) . '<br><br>' : '') . 'Microsoft Teams meeting<br>Join: ' . self::LINK . '</div>';
        $fields = [
            'Title' => $title,
            'Start' => $start->setTimezone(new DateTimeZone('UTC'))->format('Y-m-d\TH:i:s\Z'),
            'End' => $end->setTimezone(new DateTimeZone('UTC'))->format('Y-m-d\TH:i:s\Z'),
            'MeetingType' => $type, 'Visibility' => $vis, 'TimeZone' => $tzName,
            'Description' => $html, 'Category' => 'Online', 'Platform' => 'Microsoft Teams',
            'MeetingLink' => self::LINK, 'Status' => 'Scheduled',
            'ParticipantRoles' => json_encode($ids, JSON_UNESCAPED_UNICODE),
            'ParticipantsLookupId@odata.type' => 'Collection(Edm.Int32)',
            'ParticipantsLookupId' => array_map('intval', array_keys($ids)),
        ];
        $preview = ['title' => $title, 'startLocal' => $start->format('D d M Y H:i') . " ($tzName)", 'durationMinutes' => $minutes, 'type' => $type, 'visibility' => $vis,
            'link' => self::LINK, 'participants' => $names];

        $confirm = trim((string) ($a['confirmToken'] ?? ''));
        if ($confirm === '') {
            $same = $this->sameMeetings($title, $start);
            if ($same && ($a['createAnyway'] ?? false) !== true) {
                return ['created' => false, 'duplicateFound' => true, 'message' => 'A meeting with this title already exists on that day. Nothing was created and no confirmToken was issued.',
                    'existingMeetings' => $same, 'next' => 'Tell the user and ask if it is really a second meeting. Only then call create_meeting again with the same details plus createAnyway=true.'];
            }
            return ['created' => false, 'preview' => $preview, 'confirmToken' => $this->cw->token($fields, $email),
                'next' => 'Nothing was created. Show this preview (the Teams link is always the same fixed link). Only if the user says yes, call create_meeting again with the SAME arguments plus this confirmToken (valid 15 minutes). Invitations/notifications are NOT sent by this tool.'];
        }
        $sig = $this->cw->verify($confirm, $fields, $email);
        $res = $this->cw->once($sig, function () use ($fields) {
            $r = Http::postJson($this->list() . '/items', $this->h(), ['fields' => $fields]);
            if ($r['status'] >= 300) {
                throw new RuntimeException("SharePoint refused the new meeting: {$r['status']} " . substr($r['raw'], 0, 300) . ' Nothing was created.');
            }
            return ['id' => (int) ($r['body']['id'] ?? 0)];
        });
        $this->cw->log("$email created meeting {$res['id']}: $title");
        return ['created' => true, 'meetingId' => $res['id'], 'preview' => $preview, 'note' => 'Saved in the Meetings list. No invitation or notification was sent; the Meeting Tool shows it under Scheduled.'];
    }

    private function sameMeetings(string $title, DateTimeImmutable $start): array
    {
        $day0 = $start->setTime(0, 0)->setTimezone(new DateTimeZone('UTC'))->format('Y-m-d\TH:i:s\Z');
        $day1 = $start->setTime(0, 0)->modify('+1 day')->setTimezone(new DateTimeZone('UTC'))->format('Y-m-d\TH:i:s\Z');
        $f = "fields/Start ge '$day0' and fields/Start lt '$day1'";
        $r = Http::getJson($this->list() . '/items?' . http_build_query(['$expand' => 'fields($select=Title,Start,Status)', '$filter' => $f, '$top' => '200']), $this->h());
        $out = [];
        foreach ($r['body']['value'] ?? [] as $i) {
            $t = (string) ($i['fields']['Title'] ?? '');
            if (mb_strtolower(trim($t)) === mb_strtolower($title) && ($i['fields']['Status'] ?? '') !== 'Cancelled') {
                $out[] = ['meetingId' => (int) $i['id'], 'title' => $t, 'start' => $i['fields']['Start'] ?? null];
            }
        }
        return $out;
    }

    private function pick(string $v, array $allowed, string $name): string
    {
        foreach ($allowed as $x) {
            if (strcasecmp($x, trim($v)) === 0) {
                return $x;
            }
        }
        throw new RuntimeException("$name must be one of: " . implode(', ', $allowed));
    }
}
