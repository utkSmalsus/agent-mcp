<?php
declare(strict_types=1);

require_once __DIR__ . '/Http.php';

/**
 * Read-only Teams access for ONE signed-in user. Runs on that user's delegated token, so Graph
 * only ever returns chats they are a member of; on top of that only chatType "group" is exposed
 * (no 1:1 chats, no meeting chats).
 */
class Teams
{
    private const MAX_CHAT_PAGES = 4;
    private const MAX_MESSAGES = 200;

    public static string $graphBase = 'https://graph.microsoft.com/v1.0';
    private ?string $fixedToken = null;

    public function __construct(private TeamsAuth $auth)
    {
    }

    /** Use this Graph access token (the signed-in person's own, passed through by the AI service) instead of a stored one. */
    public function useToken(string $token): void
    {
        $this->fixedToken = $token;
    }

    protected function graph(string $email, string $pathOrUrl): array
    {
        $url = str_starts_with($pathOrUrl, 'http') ? $pathOrUrl : self::$graphBase . $pathOrUrl;
        $res = Http::request('GET', $url, [
            'Authorization' => 'Bearer ' . ($this->fixedToken ?? $this->auth->accessTokenFor($email)),
            'Accept' => 'application/json',
        ]);
        if ($res['status'] >= 400) {
            throw new RuntimeException('Microsoft Graph ' . $res['status'] . ': ' . ($res['body']['error']['message'] ?? substr($res['raw'], 0, 200)));
        }
        return $res['body'] ?? [];
    }

    public function listGroupChats(string $email, ?string $query, int $limit): array
    {
        $chats = [];
        // lastMessagePreview carries the time of the newest MESSAGE; a chat's own lastUpdatedDateTime only moves
        // when its name or members change, so on its own it hides chats where people are actively posting.
        $next = '/me/chats?$top=50&$expand=members,lastMessagePreview';
        for ($page = 0; $next && $page < self::MAX_CHAT_PAGES; $page++) {
            try {
                $data = $this->graph($email, $next);
            } catch (RuntimeException $e) {
                if ($page > 0 || !str_contains($next, 'lastMessagePreview')) {
                    throw $e;
                }
                $next = '/me/chats?$top=50&$expand=members';
                $data = $this->graph($email, $next);
            }
            foreach ($data['value'] ?? [] as $chat) {
                if (($chat['chatType'] ?? '') !== 'group') {
                    continue;
                }
                $members = array_values(array_filter(array_map(fn($m) => $m['displayName'] ?? '', $chat['members'] ?? [])));
                $chats[] = [
                    'chatId' => $chat['id'],
                    'topic' => ($chat['topic'] ?? '') !== '' ? $chat['topic'] : implode(', ', array_slice($members, 0, 6)),
                    'members' => $members,
                    'lastUpdated' => max((string) ($chat['lastMessagePreview']['createdDateTime'] ?? ''), (string) ($chat['lastUpdatedDateTime'] ?? '')) ?: null,
                ];
            }
            $next = $data['@odata.nextLink'] ?? null;
        }
        if ($query !== null && trim($query) !== '') {
            $needle = mb_strtolower(trim($query));
            $chats = array_values(array_filter($chats, fn($c) => str_contains(mb_strtolower($c['topic'] . ' ' . implode(' ', $c['members'])), $needle)));
        }
        usort($chats, fn($a, $b) => strcmp((string) $b['lastUpdated'], (string) $a['lastUpdated']));
        return array_slice($chats, 0, max(1, $limit));
    }

    public function readGroupChat(string $email, string $chatId, int $limit, ?string $sinceIso): array
    {
        $chatPath = '/chats/' . rawurlencode($chatId);
        $chat = $this->graph($email, $chatPath . '?$select=id,chatType,topic');
        if (($chat['chatType'] ?? '') !== 'group') {
            throw new RuntimeException('Only group chats can be read.');
        }
        $limit = max(1, min(self::MAX_MESSAGES, $limit));
        $messages = $this->fetchMessages($email, $chatId, $limit, $sinceIso);
        return [
            'chatId' => $chatId,
            'topic' => $chat['topic'] ?? '',
            'messages' => array_reverse($messages),
            'note' => count($messages) >= $limit ? 'Showing the newest ' . $limit . ' messages; pass a larger limit or "since" to go further.' : null,
        ];
    }

    /** Newest-first real messages of an already-verified group chat. */
    private function fetchMessages(string $email, string $chatId, int $limit, ?string $sinceIso): array
    {
        $chatPath = '/chats/' . rawurlencode($chatId);
        $messages = [];
        $next = $chatPath . '/messages?$top=50';
        while ($next && count($messages) < $limit) {
            $data = $this->graph($email, $next);
            foreach ($data['value'] ?? [] as $m) {
                if (($m['messageType'] ?? '') !== 'message' || !empty($m['deletedDateTime'])) {
                    continue;
                }
                if ($sinceIso !== null && ($m['createdDateTime'] ?? '') < $sinceIso) {
                    $next = null;
                    break 2;
                }
                $messages[] = [
                    'sentAt' => $m['createdDateTime'] ?? null,
                    'sentAtIST' => self::localTime($m['createdDateTime'] ?? null),
                    'from' => $m['from']['user']['displayName'] ?? $m['from']['application']['displayName'] ?? 'Unknown',
                    'text' => self::plainText((string) ($m['body']['content'] ?? '')),
                    'attachments' => array_values(array_filter(array_map(fn($a) => $a['name'] ?? null, $m['attachments'] ?? []))),
                ];
                if (count($messages) >= $limit) {
                    break 2;
                }
            }
            $next = $data['@odata.nextLink'] ?? null;
        }
        return $messages;
    }

    /**
     * EOD / status reports posted in the user's group chats in the last $sinceDays: a message counts when
     * the keyword appears near its start (e.g. "EOD Report — 8 Oct"). Only chats active in that window are read.
     */
    public function findReports(string $email, int $sinceDays, string $keyword, ?string $chatQuery, int $maxChats, ?string $topic = null): array
    {
        $sinceDays = max(1, min(30, $sinceDays));
        $sinceIso = gmdate('Y-m-d\TH:i:s\Z', time() - $sinceDays * 86400);
        $needle = mb_strtolower(trim($keyword) !== '' ? trim($keyword) : 'eod');
        $reports = [];
        $chatsRead = 0;
        foreach ($this->listGroupChats($email, $chatQuery, 100) as $chat) {
            if (($chat['lastUpdated'] ?? '') < $sinceIso || $chatsRead >= $maxChats) {
                continue;
            }
            $chatsRead++;
            foreach ($this->fetchMessages($email, $chat['chatId'], 80, $sinceIso) as $m) {
                // A report has its title near the start and real length; a short chat line that merely mentions EOD does not count.
                if (mb_strlen($m['text']) >= 120 && str_contains(mb_strtolower(mb_substr($m['text'], 0, 80)), $needle)) {
                    $reports[] = ['chat' => $chat['topic'], 'sentAt' => $m['sentAt'], 'sentAtIST' => $m['sentAtIST'], 'from' => $m['from'], 'text' => mb_substr($m['text'], 0, 6000)];
                }
            }
        }
        usort($reports, fn($a, $b) => strcmp((string) $b['sentAt'], (string) $a['sentAt']));
        $topic = trim((string) $topic);
        if ($topic !== '') {
            $reports = self::filterByTopic($reports, $topic);
        }
        return ['since' => $sinceIso, 'topic' => $topic !== '' ? $topic : null, 'chatsChecked' => $chatsRead, 'reportCount' => count($reports), 'reports' => array_slice($reports, 0, 40)];
    }

    /**
     * Keeps the reports that mention every word (3+ letters) of $topic, and adds the lines that mention it,
     * so a status answer can quote what the developer actually wrote about that topic.
     */
    public static function filterByTopic(array $reports, string $topic): array
    {
        $words = array_values(array_filter(
            preg_split('/[\s,;]+/u', mb_strtolower($topic)) ?: [],
            fn($w) => mb_strlen($w) >= 3 || preg_match('/\d/', $w)
        ));
        if (!$words) {
            return $reports;
        }
        $out = [];
        foreach ($reports as $r) {
            $lower = mb_strtolower($r['text']);
            foreach ($words as $w) {
                if (!str_contains($lower, $w)) {
                    continue 2;
                }
            }
            $mentions = [];
            foreach (preg_split('/\R/u', $r['text']) ?: [] as $line) {
                $l = mb_strtolower($line);
                foreach ($words as $w) {
                    if (str_contains($l, $w)) {
                        $mentions[] = mb_substr(trim($line), 0, 300);
                        break;
                    }
                }
                if (count($mentions) >= 6) {
                    break;
                }
            }
            $out[] = $r + ['mentions' => $mentions];
        }
        return $out;
    }

    /**
     * Teams HTML to readable text that keeps its structure: bold headings stay **bold**, list items become
     * "- " bullets (nested lists indented), and paragraphs / table rows keep their own lines. Flattening it all
     * into one paragraph is what made long EOD reports unreadable in answers.
     */
    public static function plainText(string $html): string
    {
        $depth = 0;
        $text = preg_replace_callback('~<(/?)(ul|ol|li)\b[^>]*>~i', function (array $m) use (&$depth): string {
            $tag = strtolower($m[2]);
            if ($tag === 'li') {
                return $m[1] === '' ? "\n" . str_repeat('  ', max(0, $depth - 1)) . '- ' : '';
            }
            if ($m[1] === '') {
                $depth++;
                return "\n";
            }
            $depth = max(0, $depth - 1);
            return "\n";
        }, $html) ?? $html;
        $text = preg_replace('~</?(b|strong)\b[^>]*>~i', '**', $text) ?? $text;
        $text = preg_replace('~<br\s*/?>|</p>|</div>|</h[1-6]>|</tr>~i', "\n", $text) ?? $text;
        $text = preg_replace('~</t[dh]>~i', ' | ', $text) ?? $text;
        $text = html_entity_decode(strip_tags($text), ENT_QUOTES | ENT_HTML5, 'UTF-8');
        $text = preg_replace('~\*\*\s*\*\*~', '', $text) ?? $text; // empty bold from adjacent tags
        $text = preg_replace("/[ \t]+\n|\n{3,}/", "\n\n", $text) ?? $text;
        $text = preg_replace("/\n\n(?=[ ]*- )/", "\n", $text) ?? $text;          // bullets stay together
        $text = preg_replace("/(\n[ ]*- [^\n]*)\n(?![ ]*- |\n)/", "$1\n\n", $text) ?? $text; // blank line after a list
        return trim($text);
    }

    /** Time the way the team reads it (India), computed here so the model never does time-zone arithmetic. */
    public static function localTime(?string $iso): ?string
    {
        if (!$iso) {
            return null;
        }
        try {
            return (new DateTimeImmutable($iso))->setTimezone(new DateTimeZone('Asia/Kolkata'))->format('d M Y, H:i') . ' IST';
        } catch (Throwable) {
            return null;
        }
    }
}
