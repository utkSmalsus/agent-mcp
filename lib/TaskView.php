<?php
declare(strict_types=1);

/** Turns one live SharePoint task list item into the readable record get_task_live returns. No network here. */
final class TaskView
{
    /** Fields already shown under their own name; everything else non-empty goes into "otherFields". */
    private const SHOWN = [
        'Title', 'TaskID', 'Status', 'TaskStatus', 'PercentComplete', 'DueDate', 'Body', 'FeedBack', 'Description',
        'Comments', 'AssignedTo', 'Responsible_x0020_Team', 'Team_x0020_Members', 'Project', 'Portfolio',
        'Project_x003a_ID', 'Portfolio_x003a_ID', 'Component', 'RelevantPortfolio', 'Created', 'Modified',
        'TeamMembers', 'ResponsibleTeam', 'BasicImageInfo',
        // list plumbing / duplicates of fields above
        'id', 'ContentType', 'LinkTitle', 'LinkTitleNoMenu', 'ItemChildCount', 'FolderChildCount', 'Attachments', 'Categories',
        'Checkmark', 'IsdocumentTag', 'DoNotAllow', 'SmartSuggestions', 'StepNo', 'Sitestagging', 'WorkingAction',
    ];

    /** @return array{id: int, site: ?string}|null accepts "37305", "T37305" or a Task-Management URL (taskId= and Site=) */
    public static function parseRef(string $ref): ?array
    {
        $ref = trim($ref);
        if (preg_match('/[?&]taskId=(\d+)/i', $ref, $m)) {
            preg_match('/[?&]Site=([A-Za-z0-9_-]+)/i', $ref, $s);
            return ['id' => (int) $m[1], 'site' => $s[1] ?? null];
        }
        return preg_match('/^T?(\d+)$/i', $ref, $m) ? ['id' => (int) $m[1], 'site' => null] : null;
    }

    public static function plain($value): string
    {
        if ($value === null || $value === '' || $value === []) {
            return '';
        }
        if (is_array($value)) {
            $parts = [];
            foreach ($value as $v) {
                $t = self::plain(is_array($v) ? ($v['LookupValue'] ?? $v['Title'] ?? $v['Email'] ?? $v['Description'] ?? $v['Name'] ?? null) : $v);
                if ($t !== '') {
                    $parts[] = $t;
                }
            }
            return implode(', ', $parts);
        }
        if (is_bool($value)) {
            return $value ? 'yes' : 'no';
        }
        $text = preg_replace('~<\s*(br|/p|/div|/li)\s*/?>~i', "\n", (string) $value);
        $text = html_entity_decode(strip_tags((string) $text), ENT_QUOTES | ENT_HTML5, 'UTF-8');
        return trim(preg_replace("/[ \t]+/", ' ', preg_replace("/\n{3,}/", "\n\n", $text)));
    }

    /** "Author — when — text" lines for the (possibly threaded) Comments JSON. */
    public static function comments($raw, int $depth = 0): array
    {
        $list = is_string($raw) ? json_decode($raw, true) : $raw;
        if (!is_array($list) || $depth > 2) {
            return [];
        }
        $lines = [];
        foreach ($list as $c) {
            if (!is_array($c)) {
                continue;
            }
            $text = self::plain($c['Description'] ?? $c['Title'] ?? '');
            if ($text !== '') {
                $lines[] = implode(' — ', array_filter([self::plain($c['AuthorName'] ?? $c['Author'] ?? ''), self::plain($c['Created'] ?? ''), $text]));
            }
            if (!empty($c['ReplyMessages'])) {
                array_push($lines, ...self::comments($c['ReplyMessages'], $depth + 1));
            }
        }
        return $lines;
    }

    /**
     * Names of the people the Task Management tool lists as working on this task on $dmy ("23/10/2026"): the WorkingDetails
     * entry inside the WorkingAction JSON holds one {WorkingDate, WorkingMember[]} per day.
     * @return string[]
     */
    public static function workingMembers($raw, string $dmy): array
    {
        $groups = is_string($raw) ? json_decode($raw, true) : $raw;
        if (!is_array($groups)) {
            return [];
        }
        $names = [];
        foreach ($groups as $group) {
            if (($group['Title'] ?? '') !== 'WorkingDetails') {
                continue;
            }
            foreach ($group['InformationData'] ?? [] as $entry) {
                if (trim((string) ($entry['WorkingDate'] ?? '')) === $dmy) {
                    foreach ($entry['WorkingMember'] ?? [] as $member) {
                        if (!empty($member['Title'])) {
                            $names[] = trim(preg_replace('/\s+/', ' ', (string) $member['Title'])); // some names are stored with a double space
                        }
                    }
                }
            }
        }
        return array_values(array_unique($names));
    }

    /** The numbered feedback / QA points stored as JSON in FeedBack (empty when it is plain text). */
    public static function feedbackPoints($raw): array
    {
        $list = is_string($raw) ? json_decode($raw, true) : null;
        if (!is_array($list)) {
            return [];
        }
        $points = [];
        foreach ($list as $entry) {
            foreach (($entry['FeedBackDescriptions'] ?? []) as $d) {
                $title = self::plain($d['Title'] ?? '');
                if ($title !== '') {
                    $points[] = $title . (!empty($d['Completed']) ? ' [completed]' : '');
                }
                foreach (($d['SubTextInfo'] ?? []) as $sub) {
                    $subTitle = self::plain($sub['Title'] ?? '');
                    if ($subTitle !== '') {
                        $points[] = '  - ' . $subTitle;
                    }
                }
            }
            $qa = self::plain($entry['qaComment'] ?? '');
            if ($qa !== '') {
                $points[] = 'QA comment: ' . $qa;
            }
        }
        return $points;
    }

    /** Screenshots attached to the task: name, link (without the cache-busting suffix), who and when. */
    public static function images($raw): array
    {
        $list = is_string($raw) ? json_decode($raw, true) : $raw;
        $out = [];
        foreach (is_array($list) ? $list : [] as $i) {
            if (is_array($i) && !empty($i['ImageUrl'])) {
                $out[] = array_filter([
                    'name' => $i['ImageName'] ?? null,
                    'url' => explode('?Update', (string) $i['ImageUrl'])[0],
                    'by' => $i['UserName'] ?? null,
                    'date' => $i['UploadeDate'] ?? null,
                    'note' => self::plain($i['Description'] ?? ''),
                ]);
            }
        }
        return $out;
    }

    /** @return array<int,?string> lookup id => name (null when the item only carries the id) */
    public static function lookups(array $fields, array $bases): array
    {
        $out = [];
        foreach ($bases as $base) {
            $v = $fields[$base] ?? null;
            if (is_array($v)) {
                foreach ($v as $e) {
                    if (is_array($e) && isset($e['LookupId'])) {
                        $out[(int) $e['LookupId']] = isset($e['LookupValue']) ? (string) $e['LookupValue'] : null;
                    }
                }
            }
            $ids = $fields[$base . 'LookupId'] ?? $fields[$base . 'Id'] ?? null;
            foreach ((array) $ids as $id) {
                if ($id !== null && $id !== '' && !array_key_exists((int) $id, $out)) {
                    $out[(int) $id] = null;
                }
            }
            if (is_numeric($v) && !array_key_exists((int) $v, $out)) {
                $out[(int) $v] = null;
            }
        }
        return array_filter($out, fn($_, $id) => $id > 0, ARRAY_FILTER_USE_BOTH);
    }

    /**
     * @param array $item Graph list item with expanded fields
     * @param array<int,?string> $projects  id => name
     * @param array<int,?string> $portfolios id => name
     */
    public static function build(array $item, array $projects, array $portfolios, string $site): array
    {
        $f = $item['fields'] ?? [];
        $first = function (array $names) use ($f): string {
            foreach ($names as $n) {
                $t = self::plain($f[$n] ?? null);
                if ($t !== '') {
                    return $t;
                }
            }
            return '';
        };
        $percent = $f['PercentComplete'] ?? null;
        if (is_numeric($percent)) {
            $percent = (float) $percent;
            $percent = round($percent > 0 && $percent <= 1 ? $percent * 100 : $percent) . '%';
        }
        $link = fn(array $set, callable $url) => array_map(
            fn($id, $name) => ['id' => $id, 'name' => $name, 'link' => $url($id), 'markdown' => $name ? '[' . str_replace(['[', ']'], ['(', ')'], $name) . '](' . $url($id) . ')' : null],
            array_keys($set),
            array_values($set)
        );

        $other = [];
        foreach ($f as $key => $value) {
            if (in_array($key, self::SHOWN, true) || $key[0] === '_' || $key[0] === '@' || str_contains($key, '@odata') || str_ends_with($key, 'LookupId')) {
                continue;
            }
            $text = is_array($value) ? (self::plain($value) ?: json_encode($value, JSON_UNESCAPED_UNICODE)) : self::plain($value);
            if ($text !== '' && $text !== '[]' && $text !== '{}') {
                $other[$key] = mb_strlen($text) > 800 ? mb_substr($text, 0, 800) . '…' : $text;
            }
            if (count($other) >= 60) {
                break;
            }
        }

        $description = $first(['Body', 'Description']);
        $feedbackRaw = $f['FeedBack'] ?? null;
        // Points already contained in the description are not repeated.
        $feedbackPoints = array_values(array_filter(self::feedbackPoints($feedbackRaw), fn($pt) => $description === '' || !str_contains($description, trim($pt, " -"))));
        $feedbackText = is_array(json_decode((string) $feedbackRaw, true)) ? '' : self::plain($feedbackRaw);

        // One canonical link (with the task's own site), used for both the plain and the Markdown form.
        $taskLink = Links::task($item['id']) ? str_replace('Site=HHHH', 'Site=' . rawurlencode($site), Links::task($item['id'])) : null;

        return array_filter([
            'taskId' => (int) $item['id'],
            'taskCode' => isset($f['TaskID']) ? (string) $f['TaskID'] : null,
            'title' => self::plain($f['Title'] ?? 'Untitled'),
            'link' => $taskLink,
            'markdown' => '[' . str_replace(['[', ']'], ['(', ')'], self::plain($f['Title'] ?? 'Untitled')) . '](' . ($taskLink ?? '') . ')',
            'site' => $site,
            'status' => $first(['Status', 'TaskStatus']),
            'percentComplete' => $percent,
            'dueDate' => $f['DueDate'] ?? null,
            'assignedTo' => $first(['AssignedTo']),
            'responsibleTeam' => $first(['ResponsibleTeam', 'Responsible_x0020_Team']),
            'teamMembers' => $first(['TeamMembers', 'Team_x0020_Members']),
            'images' => self::images($f['BasicImageInfo'] ?? null),
            'projects' => $link($projects, fn($id) => Links::project($id)),
            'portfolios' => $link($portfolios, fn($id) => Links::portfolio($id)),
            'description' => $description,
            'feedbackPoints' => $feedbackPoints,
            'feedback' => $feedbackText !== $description ? $feedbackText : '',
            'comments' => self::comments($f['Comments'] ?? null),
            'created' => $f['Created'] ?? ($item['createdDateTime'] ?? null),
            'createdBy' => $item['createdBy']['user']['displayName'] ?? null,
            'modified' => $f['Modified'] ?? ($item['lastModifiedDateTime'] ?? null),
            'modifiedBy' => $item['lastModifiedBy']['user']['displayName'] ?? null,
            'otherFields' => $other,
        ], fn($v) => $v !== null && $v !== '' && $v !== []);
    }
}
