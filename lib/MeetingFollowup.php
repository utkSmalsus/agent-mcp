<?php
declare(strict_types=1);

/** Read-only: the last meeting (or a named one) with its summary and how many of its tasks are completed / pending. */
final class MeetingFollowup
{
    public function __construct(private SharePoint $sp, private array $config)
    {
    }

    private function h(): array
    {
        return ['Authorization' => 'Bearer ' . $this->sp->getAccessToken(), 'Prefer' => 'HonorNonIndexedQueriesWarningMayFailRandomly'];
    }

    private function base(string $list): string
    {
        return "https://graph.microsoft.com/v1.0/sites/{$this->config['sharepoint']['siteId']}/lists/$list";
    }

    public function run(array $a): array
    {
        $ml = $this->base((string) $this->config['sharepoint']['meetingsListId']);
        $id = (int) ($a['meetingId'] ?? 0);
        $q = mb_strtolower(trim((string) ($a['titleContains'] ?? '')));
        if ($id) {
            $r = Http::getJson("$ml/items/$id?\$expand=fields", $this->h());
            $m = $r['status'] === 200 ? $r['body'] : null;
        } else {
            $now = gmdate('Y-m-d\TH:i:s\Z');
            $r = Http::getJson("$ml/items?" . http_build_query(['$expand' => 'fields', '$filter' => "fields/Start le '$now' and fields/Status ne 'Cancelled'", '$orderby' => 'fields/Start desc', '$top' => '40']), $this->h());
            $m = null;
            foreach ($r['body']['value'] ?? [] as $i) {
                if ($q === '' || str_contains(mb_strtolower((string) ($i['fields']['Title'] ?? '')), $q)) {
                    $m = $i;
                    break;
                }
            }
        }
        if (!$m) {
            return ['found' => false, 'message' => 'No matching past meeting found.'];
        }
        $f = $m['fields'];
        $tasks = [];
        $done = $pending = 0;
        foreach ((array) ($f['Tasks'] ?? []) as $t) {
            $tid = (int) ($t['LookupId'] ?? 0);
            $tr = $tid ? Http::getJson($this->base((string) $this->config['sharepoint']['tasksListId']) . "/items/$tid?\$expand=fields(\$select=Title,Status,PercentComplete,TaskDueDate)", $this->h()) : ['status' => 0];
            if ($tr['status'] !== 200) {
                continue;
            }
            $tf = $tr['body']['fields'] ?? [];
            $pc = (float) ($tf['PercentComplete'] ?? 0);
            $isDone = $pc >= 1 || (bool) preg_match('/complete|done|closed|approved/i', (string) ($tf['Status'] ?? ''));
            $isDone ? $done++ : $pending++;
            $tasks[] = ['id' => $tid, 'title' => (string) ($tf['Title'] ?? ''), 'status' => $tf['Status'] ?? null, 'percentComplete' => (int) round($pc * 100), 'done' => $isDone, 'link' => Links::task($tid)];
        }
        $actionItems = json_decode((string) ($f['ActionItemJSON'] ?? '[]'), true);
        $summary = trim(preg_replace('/\s+/', ' ', html_entity_decode(strip_tags(str_replace(['</h3>', '</p>', '</li>', '<br>'], "\n", (string) ($f['AISummary'] ?? ''))))));
        return [
            'found' => true, 'meetingId' => (int) $m['id'], 'title' => $f['Title'] ?? '', 'startUtc' => $f['Start'] ?? null, 'status' => $f['Status'] ?? null,
            'summary' => mb_substr($summary, 0, 3000), 'actionItemsInSummary' => is_array($actionItems) ? count($actionItems) : 0,
            'linkedTasks' => ['total' => count($tasks), 'completed' => $done, 'pending' => $pending, 'tasks' => $tasks],
            'note' => 'Completed = 100% or status Completed/Done/Closed. Tasks are those linked to the meeting in the Meeting Tool.',
        ];
    }
}
