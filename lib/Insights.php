<?php
/**
 * Pure helpers for the insight tools (get_time_entries, person_summary, missing_eod_or_timesheet, project_status).
 * No network: they work on payload arrays already read from the index, so they can be tested offline.
 */
final class Insights
{
    private const DONE_RE = '/^(task completed|completed|approved|ready to go)/i';
    public const TZ = 'Asia/Kolkata';

    /** "05/11/2026" or "2026-11-05..." -> "2026-11-05", else null. */
    public static function isoDay(?string $v): ?string
    {
        $v = trim((string) $v);
        if (preg_match('#^(\d{1,2})/(\d{1,2})/(\d{4})#', $v, $m)) {
            return sprintf('%04d-%02d-%02d', $m[3], $m[2], $m[1]);
        }
        if (preg_match('/^(\d{4})-(\d{2})-(\d{2})/', $v, $m)) {
            return "$m[1]-$m[2]-$m[3]";
        }
        return null;
    }

    /** today / yesterday / YYYY-MM-DD -> YYYY-MM-DD (India day). */
    public static function day(?string $when, ?DateTimeImmutable $now = null): string
    {
        $tz = new DateTimeZone(self::TZ);
        $now ??= new DateTimeImmutable('now', $tz);
        $when = strtolower(trim((string) $when)) ?: 'today';
        return match (true) {
            $when === 'today' => $now->format('Y-m-d'),
            $when === 'yesterday' => $now->modify('-1 day')->format('Y-m-d'),
            (bool) preg_match('/^\d{4}-\d{2}-\d{2}$/', $when) => $when,
            default => throw new RuntimeException('a date must be today, yesterday or YYYY-MM-DD'),
        };
    }

    /** Case-insensitive "contains" on a person's name. */
    public static function nameMatches(?string $name, string $needle): bool
    {
        return $needle === '' || ($name !== null && str_contains(mb_strtolower($name), mb_strtolower(trim($needle))));
    }

    public static function isDone(?string $status): bool
    {
        return (bool) preg_match(self::DONE_RE, (string) $status);
    }

    /**
     * Time entries -> hours per person, per project and per day, plus the newest entries.
     * @param array[] $entries payloads: authorName, timeHours, timeDate, title, projectName, portfolioName, taskId
     */
    public static function timeReport(array $entries, string $person, string $project, string $from, string $to, int $limit = 30): array
    {
        $rows = [];
        foreach ($entries as $e) {
            $d = self::isoDay($e['timeDate'] ?? null);
            if ($d === null || $d < $from || $d > $to) {
                continue;
            }
            if (!self::nameMatches($e['authorName'] ?? null, $person)) {
                continue;
            }
            $proj = (string) ($e['projectName'] ?? '') . ' ' . (string) ($e['portfolioName'] ?? '');
            if ($project !== '' && !str_contains(mb_strtolower($proj), mb_strtolower(trim($project)))) {
                continue;
            }
            $rows[] = ['date' => $d, 'person' => (string) ($e['authorName'] ?? ''), 'hours' => (float) ($e['timeHours'] ?? 0),
                'project' => (string) ($e['projectName'] ?: ($e['portfolioName'] ?? '')) ?: 'No project', 'taskId' => $e['taskId'] ?? null, 'title' => (string) ($e['title'] ?? '')];
        }
        $sum = function (string $key) use ($rows): array {
            $out = [];
            foreach ($rows as $r) {
                $out[$r[$key]] = ($out[$r[$key]] ?? 0) + $r['hours'];
            }
            arsort($out);
            return array_map(fn($h) => round($h, 2), $out);
        };
        $byDay = $sum('date');
        ksort($byDay);
        usort($rows, fn($a, $b) => [$b['date'], $a['person']] <=> [$a['date'], $b['person']]);
        return [
            'from' => $from, 'to' => $to,
            'entries' => count($rows),
            'totalHours' => round(array_sum(array_column($rows, 'hours')), 2),
            'hoursByPerson' => $sum('person'),
            'hoursByProject' => $sum('project'),
            'hoursByDay' => $byDay,
            'latest' => array_slice($rows, 0, $limit),
        ];
    }

    /**
     * Who has not filled the time sheet on $day: people with entries in the $lookback days before it, and none on it.
     * @return array{active: string[], filled: string[], missing: string[]}
     */
    public static function missingTimesheets(array $entries, string $day, int $lookback = 14, array $exclude = []): array
    {
        $since = (new DateTimeImmutable($day))->modify("-$lookback days")->format('Y-m-d');
        $skip = array_map('mb_strtolower', $exclude);
        $active = $filled = [];
        foreach ($entries as $e) {
            $name = trim((string) ($e['authorName'] ?? ''));
            $d = self::isoDay($e['timeDate'] ?? null);
            if ($name === '' || $d === null || in_array(mb_strtolower($name), $skip, true)) {
                continue;
            }
            if ($d >= $since && $d <= $day) {
                $active[$name] = true;
            }
            if ($d === $day && (float) ($e['timeHours'] ?? 0) > 0) {
                $filled[$name] = true;
            }
        }
        $active = array_keys($active);
        sort($active);
        $filled = array_keys($filled);
        sort($filled);
        return ['active' => $active, 'filled' => $filled, 'missing' => array_values(array_diff($active, $filled))];
    }

    /**
     * Task payloads of one project/portfolio -> status counts, open/overdue/stale lists.
     * @param array[] $tasks payloads: title, status, owner, dueDate, timestamp, sharePointItemId
     */
    public static function projectTasks(array $tasks, string $today, int $staleDays = 14): array
    {
        $byStatus = $open = $overdue = $stale = $seen = [];
        $staleBefore = (new DateTimeImmutable($today))->modify("-$staleDays days")->format('Y-m-d');
        $tasks = array_values(array_filter($tasks, function ($t) use (&$seen) { // a long task is stored as several chunks
            $id = $t['sharePointItemId'] ?? null;
            return $id === null || !isset($seen[$id]) && ($seen[$id] = true);
        }));
        foreach ($tasks as $t) {
            $status = trim((string) ($t['status'] ?? '')) ?: 'No status';
            $byStatus[$status] = ($byStatus[$status] ?? 0) + 1;
            if (self::isDone($status)) {
                continue;
            }
            $row = ['id' => $t['sharePointItemId'] ?? null, 'title' => $t['title'] ?? '', 'status' => $status, 'owner' => $t['owner'] ?? null,
                'dueDate' => $t['dueDate'] ?? null, 'lastUpdated' => self::isoDay($t['timestamp'] ?? null)];
            $open[] = $row;
            $due = self::isoDay($t['dueDate'] ?? null);
            if ($due !== null && $due < $today) {
                $overdue[] = $row;
            }
            if ($row['lastUpdated'] !== null && $row['lastUpdated'] < $staleBefore) {
                $stale[] = $row;
            }
        }
        arsort($byStatus);
        $newest = fn($a, $b) => strcmp((string) $b['lastUpdated'], (string) $a['lastUpdated']);
        usort($open, $newest);
        usort($stale, fn($a, $b) => strcmp((string) $a['lastUpdated'], (string) $b['lastUpdated']));
        return [
            'tasks' => count($tasks), 'open' => count($open), 'done' => count($tasks) - count($open),
            'byStatus' => $byStatus,
            'overdue' => array_slice($overdue, 0, 15), 'overdueCount' => count($overdue),
            'stale' => array_slice($stale, 0, 15), 'staleCount' => count($stale), 'staleAfterDays' => $staleDays,
            'openTasks' => array_slice($open, 0, 25),
        ];
    }

    /**
     * Projects/portfolios whose title is the name (exact, case-insensitive), else those containing every word of it.
     * A single exact match wins even when longer titles also contain the words.
     * @return array[] container payloads
     */
    public static function findContainers(array $items, string $name): array
    {
        $name = mb_strtolower(trim($name));
        $exact = array_values(array_filter($items, fn($p) => mb_strtolower(trim((string) ($p['title'] ?? ''))) === $name));
        if ($exact) {
            return $exact;
        }
        $words = array_filter(preg_split('/\s+/u', $name) ?: []);
        return $words ? array_values(array_filter($items, function ($p) use ($words) {
            $t = mb_strtolower((string) ($p['title'] ?? ''));
            foreach ($words as $w) {
                if (!str_contains($t, $w)) {
                    return false;
                }
            }
            return true;
        })) : [];
    }
}
