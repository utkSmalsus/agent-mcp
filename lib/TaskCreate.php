<?php
declare(strict_types=1);

require_once __DIR__ . '/Http.php';
require_once __DIR__ . '/JsonStore.php';

/**
 * create_task: adds ONE task to the main HHHH task list. Two steps so nothing is written by accident:
 * 1) call without confirmToken -> returns a preview and a short-lived confirmToken, writes nothing;
 * 2) after the user says yes, call again with the same arguments + that confirmToken -> creates the task.
 * The token is an HMAC over the exact fields + the caller's email, so it cannot be reused for different
 * content or by another person, and each token creates at most one task.
 * Column names and shapes mirror the Meeting Tool's createTaskFromActionItem (TaskType 2, same lookups).
 */
final class TaskCreate
{
    private const PRIORITY = ['high' => ['(1) High', 8], 'normal' => ['(2) Normal', 4], 'low' => ['(3) Low', 1]];
    private const TOKEN_SECONDS = 900;

    /** @param ?callable $finder fn(string $text): array of task payloads, most similar first (semantic search over the index) */
    public function __construct(private SharePoint $sp, private array $config, private string $storeDir, private string $hmacKey, private $finder = null)
    {
    }

    /** @return array preview, or the created task when a valid confirmToken is given */
    public function run(array $args, array $caller): array
    {
        $email = mb_strtolower(trim((string) ($caller['email'] ?? '')));
        if ($email === '') {
            throw new RuntimeException('Creating a task needs a signed-in person. Connect with your own Microsoft sign-in (not the shared token). Nothing was created.');
        }
        $plan = $this->plan($args, $caller);
        $confirm = trim((string) ($args['confirmToken'] ?? ''));
        if ($confirm === '') {
            $check = ($args['createAnyway'] ?? false) === true
                ? ['skipped' => true, 'hard' => [], 'soft' => []]
                : $this->findSimilar($plan['preview']['title'], (string) ($plan['preview']['description'] ?? ''));
            if ($check['hard']) {
                return [
                    'created' => false,
                    'duplicateFound' => true,
                    'message' => 'We already have a task that looks the same. Nothing was created and no confirmToken was issued.',
                    'existingTasks' => $check['hard'],
                    'next' => 'Tell the user which existing task(s) match (use the markdown links) and ask if they want to use one of them. '
                        . 'Only if the user says it is a different task and they still want a new one, call create_task again with the same details plus createAnyway=true.',
                ];
            }
            $exp = time() + self::TOKEN_SECONDS;
            $out = [
                'created' => false,
                'preview' => $plan['preview'],
                'duplicateCheck' => $check['skipped'] ?? false ? 'skipped on request (createAnyway)' : ($check['error'] ?? ($check['soft'] ? 'similar tasks found, see similarTasks' : 'no similar task found')),
            ];
            if ($check['soft']) {
                $out['similarTasks'] = $check['soft'];
                $out['warning'] = 'These existing tasks are related. Show them to the user together with the preview and ask if the new task is really needed.';
            }
            $out['confirmToken'] = $exp . '.' . $this->sign($plan['fields'], $email, $exp);
            $out['next'] = 'Nothing was created. Show this preview to the user. Only if they say yes, call create_task again with the SAME arguments plus this confirmToken (valid 15 minutes).';
            return $out;
        }
        if (!preg_match('/^(\d+)\.([a-f0-9]{64})$/', $confirm, $m)) {
            throw new RuntimeException('confirmToken is not valid. Call create_task without it first to get a preview.');
        }
        if ((int) $m[1] < time()) {
            throw new RuntimeException('confirmToken expired (15 minutes). Call create_task again without it to get a new preview. Nothing was created.');
        }
        if (!hash_equals($this->sign($plan['fields'], $email, (int) $m[1]), $m[2])) {
            throw new RuntimeException('The task details differ from the preview that was confirmed. Call create_task without confirmToken again. Nothing was created.');
        }
        $store = new JsonStore($this->storeDir . '/created-tasks.json');
        $already = $store->mutate(function (array &$d) use ($m) {
            if (isset($d[$m[2]])) {
                return $d[$m[2]];
            }
            $d[$m[2]] = 'pending';
            return null;
        });
        if ($already !== null) {
            throw new RuntimeException($already === 'pending'
                ? 'This confirmation was already used. Nothing new was created.'
                : "This confirmation was already used: task $already was created from it. Nothing new was created.");
        }
        try {
            $id = $this->post($plan['fields']);
        } catch (Throwable $e) {
            $store->mutate(function (array &$d) use ($m) { unset($d[$m[2]]); });
            throw $e;
        }
        $store->mutate(function (array &$d) use ($m, $id) { $d[$m[2]] = (string) $id; });
        @file_put_contents($this->storeDir . '/create_task.log', gmdate('c') . " $email created task $id: " . $plan['fields']['Title'] . "\n", FILE_APPEND | LOCK_EX);
        return [
            'created' => true,
            'taskId' => $id,
            'link' => Links::task($id),
            'markdown' => '[' . $plan['fields']['Title'] . '](' . Links::task($id) . ')',
            'preview' => $plan['preview'],
        ];
    }

    /** Validates and resolves everything; touches SharePoint only to READ (project/portfolio titles, people). */
    private function plan(array $a, array $caller): array
    {
        $title = trim(preg_replace('/\s+/', ' ', (string) ($a['title'] ?? '')));
        if ($title === '') {
            throw new RuntimeException('title is required.');
        }
        if (mb_strlen($title) > 255) {
            throw new RuntimeException('title is longer than 255 characters. Put the detail in description.');
        }
        $desc = trim((string) ($a['description'] ?? ''));
        $prioKey = strtolower(trim((string) ($a['priority'] ?? 'normal')));
        if (!isset(self::PRIORITY[$prioKey])) {
            throw new RuntimeException('priority must be high, normal or low.');
        }
        [$prioLabel, $prioRank] = self::PRIORITY[$prioKey];
        $due = trim((string) ($a['dueDate'] ?? ''));
        if ($due !== '' && !(preg_match('/^\d{4}-\d{2}-\d{2}$/', $due) && checkdate((int) substr($due, 5, 2), (int) substr($due, 8, 2), (int) substr($due, 0, 4)))) {
            throw new RuntimeException('dueDate must be a real date as YYYY-MM-DD.');
        }

        $preview = ['title' => $title, 'priority' => $prioLabel, 'status' => 'Not Started', 'dueDate' => $due ?: null];
        $fields = ['Title' => $title, 'Status' => 'Not Started', 'PercentComplete' => 0, 'Priority' => $prioLabel, 'PriorityRank' => $prioRank, 'TaskTypeLookupId' => '2'];
        foreach (['project' => 'projectId', 'portfolio' => 'portfolioId'] as $kind => $key) {
            $id = trim((string) ($a[$key] ?? ''));
            if ($id === '') {
                $preview[$kind] = null;
                continue;
            }
            if (!ctype_digit($id)) {
                throw new RuntimeException("$key must be the numeric id of the $kind (find it with list_records or search_knowledge).");
            }
            $name = $this->sp->fetchMasterTitle((int) $id);
            if ($name === null) {
                throw new RuntimeException("No $kind with id $id was found. Check the id with list_records. Nothing was created.");
            }
            $preview[$kind] = ['id' => (int) $id, 'name' => $name, 'link' => $kind === 'project' ? Links::project($id) : Links::portfolio($id)];
            $fields[ucfirst($kind) . 'LookupId'] = $id;
            if ($kind === 'portfolio') {
                $fields['RelevantPortfolioLookupId'] = [(int) $id];
                $fields['RelevantPortfolioLookupId@odata.type'] = 'Collection(Edm.Int32)';
            }
        }
        $cat = trim((string) ($a['category'] ?? ''));
        if ($cat !== '') {
            $fields['Categories'] = $cat . ';';
            $preview['category'] = $cat;
        }
        if ($due !== '') {
            $fields['DueDate'] = $due . 'T00:00:00Z';
        }
        $people = $this->resolvePeople((array) ($a['assignedTo'] ?? []));
        $preview['assignedTo'] = array_map(fn($p) => $p['name'], $people);
        if ($people) {
            $ids = array_map(fn($p) => (int) $p['id'], $people);
            foreach (['AssignedToLookupId', 'TeamMembersLookupId'] as $col) {
                $fields[$col] = $ids;
                $fields[$col . '@odata.type'] = 'Collection(Edm.Int32)';
            }
        }
        $by = trim((string) ($caller['name'] ?? $caller['email']));
        $note = 'Created via the HHHH MCP by ' . $by . ' on ' . gmdate('Y-m-d');
        $body = $desc === '' ? $note : $desc . "\n\n" . $note;
        $fields['Body'] = $body;
        $fields['Comments'] = '[]';
        $fields['FeedBack'] = json_encode([[
            'Title' => 'FeedBackPicture' . (int) (microtime(true) * 1000),
            'FeedBackDescriptions' => [['Title' => '<p>' . htmlspecialchars($body, ENT_QUOTES) . '</p>', 'Completed' => false]],
            'QATested' => '', 'qaImages' => [], 'qaComment' => '', 'ImageDate' => (string) (int) (microtime(true) * 1000), 'Completed' => '',
        ]], JSON_UNESCAPED_UNICODE);
        $preview['description'] = $desc === '' ? null : $desc;
        $preview['createdBy'] = $by;
        // FeedBack holds a timestamp; keep it out of the signature so preview and create sign the same content.
        return ['fields' => $fields, 'preview' => $preview];
    }

    /** @return list<array{id:string,name:string}> person => SharePoint user id, matched on email or full name in the Task Users list */
    public function resolvePeople(array $wanted): array
    {
        $wanted = array_values(array_filter(array_map(fn($w) => mb_strtolower(trim((string) $w)), $wanted), 'strlen'));
        if (!$wanted) {
            return [];
        }
        $sp = $this->config['sharepoint'];
        $token = (string) $this->sp->getAccessToken();
        $listId = $sp['taskUsersListId'] ?? 'b318ba84-e21d-4876-8851-88b94b9dc300';
        $url = "https://graph.microsoft.com/v1.0/sites/{$sp['siteId']}/lists/$listId/items?\$expand=fields(\$select=Title,AssingedToUserLookupId,Email)&\$top=999";
        $rows = [];
        for ($page = 0; $url && $page < 10; $page++) {
            $res = Http::getJson($url, ['Authorization' => "Bearer $token"]);
            if ($res['status'] !== 200) {
                throw new RuntimeException("Could not read the Task Users list: {$res['status']}");
            }
            foreach ($res['body']['value'] ?? [] as $r) {
                $f = $r['fields'] ?? [];
                if (($f['AssingedToUserLookupId'] ?? '') !== '') {
                    $rows[] = ['id' => (string) $f['AssingedToUserLookupId'], 'name' => trim((string) ($f['Title'] ?? '')), 'email' => mb_strtolower(trim((string) ($f['Email'] ?? '')))];
                }
            }
            $url = $res['body']['@odata.nextLink'] ?? null;
        }
        $out = [];
        foreach ($wanted as $w) {
            $hits = array_values(array_filter($rows, fn($r) => $r['email'] === $w || mb_strtolower($r['name']) === $w));
            if (!$hits) {
                $hits = array_values(array_filter($rows, fn($r) => $r['name'] !== '' && str_contains(mb_strtolower($r['name']), $w)));
            }
            $unique = array_values(array_unique(array_column($hits, 'id')));
            if (count($unique) !== 1) {
                throw new RuntimeException(count($unique) === 0
                    ? "No team member matches \"$w\". Use the full name or the work email. Nothing was created."
                    : "\"$w\" matches more than one person (" . implode(', ', array_unique(array_column($hits, 'name'))) . '). Use the full name or email. Nothing was created.');
            }
            $out[$unique[0]] = ['id' => $unique[0], 'name' => $hits[0]['name']];
        }
        return array_values($out);
    }


    private const GENERIC = ['the','and','for','with','from','into','that','this','your','our','new','add','create','creating','make','fix','bug','update','implement','develop','build','task','tasks','tool','app','page','item','work','test','check','investigate','investigation','research','review','improve','improvement','issue','using','use','how','what','why','der','die','das','und','für','mit','von','neu','neue'];

    /** @return list<string> significant, lightly stemmed words of a title */
    public static function words(string $t): array
    {
        preg_match_all('/[a-z0-9äöüß]{3,}/u', mb_strtolower($t), $m);
        $out = [];
        foreach ($m[0] as $w) {
            if (in_array($w, self::GENERIC, true)) {
                continue;
            }
            foreach (['ations', 'ation', 'ings', 'ing', 'ions', 'ion', 'ed', 'es', 's', 'e'] as $suf) {
                if (str_ends_with($w, $suf) && mb_strlen($w) - mb_strlen($suf) >= 4) {
                    $w = mb_substr($w, 0, mb_strlen($w) - mb_strlen($suf));
                    break;
                }
            }
            $out[$w] = true;
        }
        return array_keys($out);
    }

    /** 'hard' = clearly the same task (same words), 'soft' = related. Uses the semantic index plus a live exact-title lookup. */
    private function findSimilar(string $title, string $desc): array
    {
        $cands = [];
        $error = null;
        try {
            // Exact title in the live list (the index can be a day old).
            foreach ($this->liveSameTitle($title) as $c) {
                $cands[$c['id']] = $c + ['exact' => true];
            }
        } catch (Throwable $e) {
            $error = 'live title check failed: ' . $e->getMessage();
        }
        if ($this->finder) {
            try {
                foreach (($this->finder)(trim($title . ' ' . mb_substr($desc, 0, 400))) as $p) {
                    $id = (string) ($p['sharePointItemId'] ?? '');
                    if ($id === '' || isset($cands[$id])) {
                        continue;
                    }
                    $cands[$id] = ['id' => $id, 'title' => (string) ($p['title'] ?? ''), 'status' => $p['status'] ?? null, 'owner' => $p['owner'] ?? null,
                        'project' => $p['projectName'] ?? null, 'portfolio' => $p['portfolioName'] ?? null];
                }
            } catch (Throwable $e) {
                $error = ($error ? $error . '; ' : '') . 'semantic check unavailable: ' . $e->getMessage();
            }
        } else {
            $error = ($error ? $error . '; ' : '') . 'semantic check not configured';
        }
        $mine = self::words($title);
        $hard = $soft = [];
        foreach ($cands as $c) {
            $theirs = self::words($c['title']);
            $shared = count(array_intersect($mine, $theirs));
            $overlap = ($mine && $theirs) ? $shared / min(count($mine), count($theirs)) : 0.0;
            $same = !empty($c['exact']) || mb_strtolower(trim($c['title'])) === mb_strtolower($title);
            $row = ['taskId' => $c['id'], 'title' => $c['title'], 'status' => $c['status'], 'owner' => $c['owner'], 'project' => $c['project'], 'portfolio' => $c['portfolio'],
                'markdown' => '[' . $c['title'] . '](' . Links::task($c['id']) . ')'];
            if ($same || ($shared >= 2 && $overlap >= 0.7)) {
                $hard[] = $row;
            } elseif ($shared >= 2 && $overlap >= 0.4) {
                $soft[] = $row;
            }
        }
        return ['hard' => array_slice($hard, 0, 5), 'soft' => array_slice($soft, 0, 5), 'error' => $error ? 'duplicate check incomplete (' . $error . '), tell the user' : null];
    }

    /** @return list<array{id:string,title:string,status:?string,owner:?string,project:?string,portfolio:?string}> */
    private function liveSameTitle(string $title): array
    {
        $sp = $this->config['sharepoint'];
        $token = (string) $this->sp->getAccessToken();
        $url = "https://graph.microsoft.com/v1.0/sites/{$sp['siteId']}/lists/{$sp['tasksListId']}/items?"
            . http_build_query(['$filter' => "fields/Title eq '" . str_replace("'", "''", $title) . "'", '$expand' => 'fields($select=Title,Status)', '$top' => 5]);
        $res = Http::getJson($url, ['Authorization' => "Bearer $token", 'Prefer' => 'HonorNonIndexedQueriesWarningMayFailRandomly']);
        if ($res['status'] !== 200) {
            throw new RuntimeException("status {$res['status']}");
        }
        $out = [];
        foreach ($res['body']['value'] ?? [] as $r) {
            $out[] = ['id' => (string) $r['id'], 'title' => (string) ($r['fields']['Title'] ?? ''), 'status' => $r['fields']['Status'] ?? null, 'owner' => null, 'project' => null, 'portfolio' => null];
        }
        return $out;
    }

    private function sign(array $fields, string $email, int $exp): string
    {
        unset($fields['FeedBack']); // contains a creation timestamp
        return hash_hmac('sha256', json_encode($fields, JSON_UNESCAPED_UNICODE) . '|' . $email . '|' . $exp, $this->hmacKey);
    }

    private function post(array $fields): int
    {
        $sp = $this->config['sharepoint'];
        $token = (string) $this->sp->getAccessToken();
        $res = Http::postJson(
            "https://graph.microsoft.com/v1.0/sites/{$sp['siteId']}/lists/{$sp['tasksListId']}/items",
            ['Authorization' => "Bearer $token"],
            ['fields' => $fields]
        );
        if ($res['status'] >= 300) {
            throw new RuntimeException("SharePoint refused the new task: {$res['status']} " . substr($res['raw'], 0, 300) . ' Nothing was created.');
        }
        return (int) ($res['body']['id'] ?? 0);
    }
}
