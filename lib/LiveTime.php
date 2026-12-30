<?php
/**
 * Time entries read straight from the two SharePoint timesheet lists (live), for the last few days.
 * The search index can be up to a day old, so today's entries are missing there; this fills the gap.
 * Each list row holds the day's entries as JSON in AdditionalTimeEntry; the task is in a Task*LookupId column.
 */
final class LiveTime
{
    /** Timesheet list ids (same as SP_TIMSHEET1/2 in the main .env); config sharepoint.timesheetListIds overrides. */
    private const LISTS = ['9ed5c649-3b4e-42db-a186-778ba43c5c93', '464fb776-e4b3-404c-8261-7d3c50ff343f'];
    public const WINDOW_DAYS = 3;

    /** First India day that comes from SharePoint instead of the index. */
    public static function windowStart(?DateTimeImmutable $now = null): string
    {
        $now ??= new DateTimeImmutable('now', new DateTimeZone(Insights::TZ));
        return $now->modify('-' . (self::WINDOW_DAYS - 1) . ' days')->format('Y-m-d');
    }

    /** True when the asked range reaches into the live window. */
    public static function needed(string $toDay): bool
    {
        return $toDay >= self::windowStart();
    }

    /**
     * @return array[]|null entries shaped like the index payloads (authorName, timeHours, timeDate, taskId, title), or null if SharePoint could not be read
     */
    public static function fetch(SharePoint $sp, array $config): ?array
    {
        try {
            $token = $sp->getAccessToken();
            $siteId = $config['siteId'] ?? null;
            if (!$token || !$siteId) {
                return null;
            }
            $start = self::windowStart();
            $since = gmdate('Y-m-d\TH:i:s\Z', strtotime($start . ' 00:00:00 Asia/Kolkata -1 day'));
            $out = [];
            foreach ((array) ($config['timesheetListIds'] ?? self::LISTS) as $listId) {
                $url = "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$listId/items?"
                    . http_build_query(['$expand' => 'fields', '$filter' => "fields/Modified ge '$since'", '$top' => '200']);
                for ($page = 0; $url && $page < 10; $page++) {
                    $res = Http::getJson($url, ['Authorization' => "Bearer $token", 'Prefer' => 'HonorNonIndexedQueriesWarningMayFailRandomly']);
                    if ($res['status'] !== 200) {
                        return null;
                    }
                    foreach (($res['body']['value'] ?? []) as $item) {
                        array_push($out, ...self::rowEntries($item['fields'] ?? []));
                    }
                    $url = $res['body']['@odata.nextLink'] ?? null;
                }
            }
            return $out;
        } catch (Throwable $e) {
            return null;
        }
    }

    /** One list row -> one entry per slice and linked task. */
    public static function rowEntries(array $fields): array
    {
        $slices = json_decode((string) ($fields['AdditionalTimeEntry'] ?? ''), true);
        if (!is_array($slices)) {
            return [];
        }
        $taskIds = [];
        foreach ($fields as $k => $v) {
            if (preg_match('/^Task[A-Za-z0-9]+LookupId$/', (string) $k) && $v !== null && $v !== '') {
                $taskIds[] = (int) $v;
            }
        }
        $rows = [];
        foreach ($slices as $s) {
            if (!is_array($s)) {
                continue;
            }
            $h = (float) ($s['TaskTime'] ?? 0);
            if ($h <= 0) {
                $h = round(((float) ($s['TaskTimeInMin'] ?? 0)) / 60, 2);
            }
            $name = trim(preg_replace('/\s+/u', ' ', (string) ($s['AuthorName'] ?? $s['Title'] ?? '')));
            $date = (string) ($s['TaskDate'] ?? $s['TaskDates'] ?? '');
            foreach ($taskIds ?: [null] as $tid) {
                $rows[] = ['authorName' => $name, 'timeHours' => $h, 'timeDate' => $date, 'taskId' => $tid,
                    'title' => $name . ' — ' . $h . 'h — ' . $date, 'projectName' => null, 'portfolioName' => null, 'live' => true];
            }
        }
        return $rows;
    }

    /** Index entries before the live window + live entries from the window on. */
    public static function merge(array $indexEntries, array $live): array
    {
        $start = self::windowStart();
        $keep = array_filter($indexEntries, fn($e) => (Insights::isoDay($e['timeDate'] ?? null) ?? '') < $start);
        $fresh = array_filter($live, fn($e) => (Insights::isoDay($e['timeDate'] ?? null) ?? '') >= $start);
        return array_merge(array_values($keep), array_values($fresh));
    }
}
