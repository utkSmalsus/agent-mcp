<?php
declare(strict_types=1);

require_once __DIR__ . '/ConfirmedWrite.php';
require_once __DIR__ . '/TaskCreate.php';
require_once __DIR__ . '/Links.php';

/**
 * Creates a Project (P###) or a Portfolio item (Component C###, SubComponent -S<n>, Feature -F<n>) in the Master Tasks list.
 * Numbering follows the HHHH AI Playbook: label = parent label + (highest sibling level + 1); label and level are written together;
 * roots are zero-padded. Preview first (nothing written), real write only with the confirmToken. Never moves or edits existing items
 * (except adding a new portfolio item to the Portfolios tag list of projects the user names).
 */
final class StructureCreate
{
    private const CSF = ['Component', 'SubComponent', 'Feature'];
    private const LETTER = ['SubComponent' => 'S', 'Feature' => 'F'];
    private const ROOT_PREFIX = ['component' => 'C', 'service' => 'S', 'events' => 'E'];

    public function __construct(private SharePoint $sp, private array $config, private ConfirmedWrite $cw)
    {
    }

    private function site(): string
    {
        return (string) $this->config['sharepoint']['siteId'];
    }

    private function master(): string
    {
        return (string) ($this->config['sharepoint']['masterListId'] ?? '');
    }

    private function h(): array
    {
        return ['Authorization' => 'Bearer ' . $this->sp->getAccessToken(), 'Prefer' => 'HonorNonIndexedQueriesWarningMayFailRandomly'];
    }

    /** @return array[] rows (fields) of the Master Tasks list matching an OData filter */
    private function rows(string $filter, string $select = 'Title,Item_x0020_Type,PortfolioLevel,PortfolioStructureID'): array
    {
        $url = "https://graph.microsoft.com/v1.0/sites/{$this->site()}/lists/{$this->master()}/items?" . http_build_query(['$expand' => "fields(\$select=$select)", '$filter' => $filter, '$top' => '500']);
        $out = [];
        for ($p = 0; $url && $p < 30; $p++) {
            $r = Http::getJson($url, $this->h());
            if ($r['status'] !== 200) {
                throw new RuntimeException("Could not read the Master Tasks list ({$r['status']}): " . substr($r['raw'], 0, 200));
            }
            foreach ($r['body']['value'] ?? [] as $i) {
                $f = $i['fields'] ?? [];
                $f['_id'] = (int) $i['id'];
                $out[] = $f;
            }
            $url = $r['body']['@odata.nextLink'] ?? null;
        }
        return $out;
    }

    private function item(int $id): ?array
    {
        $r = Http::getJson("https://graph.microsoft.com/v1.0/sites/{$this->site()}/lists/{$this->master()}/items/$id?\$expand=fields", $this->h());
        if ($r['status'] === 404) {
            return null;
        }
        if ($r['status'] !== 200) {
            throw new RuntimeException("Could not read item $id ({$r['status']})");
        }
        $f = $r['body']['fields'] ?? [];
        $f['_id'] = $id;
        return $f;
    }

    private static function maxLevel(array $rows): int
    {
        $m = 0;
        foreach ($rows as $r) {
            $m = max($m, (int) ($r['PortfolioLevel'] ?? 0));
        }
        return $m;
    }

    /** exact same title (hard) or nearly the same words (hard) / related (soft) among rows of the same type. */
    private function similar(string $title, array $rows): array
    {
        $norm = fn(string $t) => preg_replace('/\s+/u', ' ', mb_strtolower(trim($t)));
        $mine = TaskCreate::words($title);
        $hard = $soft = [];
        foreach ($rows as $r) {
            $t = (string) ($r['Title'] ?? '');
            $row = ['id' => (string) $r['_id'], 'title' => $t, 'label' => (string) ($r['PortfolioStructureID'] ?? '')];
            $row['link'] = in_array($r['Item_x0020_Type'] ?? '', ['Project', 'Sprint', 'Cycle'], true) ? Links::project($r['_id']) : Links::portfolio($r['_id']);
            if ($norm($t) === $norm($title)) {
                $hard[] = $row;
                continue;
            }
            $theirs = TaskCreate::words($t);
            $shared = count(array_intersect($mine, $theirs));
            $den = max(1, min(count($mine), count($theirs)));
            if ($shared >= 2 && $shared / $den >= 0.8) {
                $hard[] = $row;
            } elseif ($shared >= 2 && $shared / $den >= 0.5) {
                $soft[] = $row;
            }
        }
        return ['hard' => array_slice($hard, 0, 5), 'soft' => array_slice($soft, 0, 5)];
    }

    /** CSF ids -> [id, title, label, type], each checked to be Component / SubComponent / Feature. */
    private function csfTags(array $ids): array
    {
        $out = [];
        foreach (array_values(array_unique(array_map('intval', $ids))) as $id) {
            $f = $id > 0 ? $this->item($id) : null;
            if (!$f || !in_array($f['Item_x0020_Type'] ?? '', self::CSF, true)) {
                throw new RuntimeException("portfolioIds: item $id is not a Component, SubComponent or Feature. Nothing was created.");
            }
            $out[] = ['id' => $id, 'title' => (string) ($f['Title'] ?? ''), 'label' => (string) ($f['PortfolioStructureID'] ?? ''), 'type' => (string) $f['Item_x0020_Type']];
        }
        return $out;
    }

    private function portfolioTypes(): array
    {
        $colUrl = "https://graph.microsoft.com/v1.0/sites/{$this->site()}/lists/{$this->master()}/columns/PortfolioType";
        $c = Http::getJson($colUrl, $this->h());
        $listId = $c['body']['lookup']['listId'] ?? null;
        if (!$listId) {
            return ['component' => 1];
        }
        $r = Http::getJson("https://graph.microsoft.com/v1.0/sites/{$this->site()}/lists/$listId/items?\$expand=fields(\$select=Title)&\$top=50", $this->h());
        $out = [];
        foreach ($r['body']['value'] ?? [] as $i) {
            $out[mb_strtolower((string) ($i['fields']['Title'] ?? ''))] = (int) $i['id'];
        }
        return $out ?: ['component' => 1];
    }

    // ------------------------------------------------------------------ PROJECT

    public function project(array $a, array $caller): array
    {
        $title = $this->title($a);
        $tags = $this->csfTags((array) ($a['portfolioIds'] ?? []));
        $rows = $this->rows("fields/Item_x0020_Type eq 'Project'");
        $level = self::maxLevel($rows) + 1;
        $label = 'P' . str_pad((string) $level, 3, '0', STR_PAD_LEFT);
        if (array_filter($rows, fn($r) => ($r['PortfolioStructureID'] ?? '') === $label)) {
            throw new RuntimeException("Label $label already exists although it is the next number: the list needs repair (Restructure tool). Nothing was created.");
        }
        $fields = ['Title' => $title, 'Item_x0020_Type' => 'Project', 'PortfolioLevel' => $level, 'PortfolioStructureID' => $label, 'PriorityRank' => 4, 'Priority' => '(4) Normal'];
        if (trim((string) ($a['description'] ?? '')) !== '') {
            $fields['Background'] = trim((string) $a['description']);
        }
        if ($tags) {
            $fields['PortfoliosLookupId@odata.type'] = 'Collection(Edm.Int32)';
            $fields['PortfoliosLookupId'] = array_column($tags, 'id');
        }
        $preview = ['type' => 'Project', 'title' => $title, 'label' => $label, 'taggedToPortfolios' => array_map(fn($t) => "{$t['label']} {$t['title']} ({$t['type']})", $tags)];
        if (!$tags) {
            $preview['warning'] = 'No portfolio tags: the project will not be linked to any Component/SubComponent/Feature. Add portfolioIds if it should be.';
        }
        return $this->flow('create_project', $a, $caller, $fields, $preview, $this->similar($title, $rows), 'project');
    }

    // ---------------------------------------------------------------- PORTFOLIO

    public function portfolio(array $a, array $caller): array
    {
        $title = $this->title($a);
        $type = $this->csfType((string) ($a['type'] ?? 'Component'));
        $parentId = (int) ($a['parentId'] ?? 0);
        $parent = null;
        $fields = ['Title' => $title, 'Item_x0020_Type' => $type];
        if ($type === 'Component') {
            if ($parentId) {
                throw new RuntimeException('A Component is a root and has no parent. Use type SubComponent or Feature to put it under one.');
            }
            $types = $this->portfolioTypes();
            $ptName = mb_strtolower(trim((string) ($a['portfolioType'] ?? 'Component')));
            if (!isset($types[$ptName]) || !isset(self::ROOT_PREFIX[$ptName])) {
                throw new RuntimeException('portfolioType must be one of: ' . implode(', ', array_intersect(array_keys($types), array_keys(self::ROOT_PREFIX))) . '. Nothing was created.');
            }
            $rows = $this->rows("fields/Item_x0020_Type eq 'Component'");
            $level = self::maxLevel($rows) + 1; // global over all portfolio types
            $label = self::ROOT_PREFIX[$ptName] . str_pad((string) $level, 3, '0', STR_PAD_LEFT);
            $fields['PortfolioTypeLookupId'] = $types[$ptName];
            $where = 'a new root ' . ucfirst($ptName);
        } else {
            $parent = $parentId ? $this->item($parentId) : null;
            $allowed = $type === 'SubComponent' ? ['Component'] : ['Component', 'SubComponent'];
            if (!$parent || !in_array($parent['Item_x0020_Type'] ?? '', $allowed, true)) {
                throw new RuntimeException("A $type needs parentId = the id of an existing " . implode(' or ', $allowed) . '. Nothing was created.');
            }
            if (trim((string) ($parent['PortfolioStructureID'] ?? '')) === '') {
                throw new RuntimeException("The parent (id $parentId) has no label, so a child label cannot be built. Fix it in the Restructure tool first. Nothing was created.");
            }
            $rows = $this->rows("fields/Item_x0020_Type eq '$type' and fields/ParentLookupId eq $parentId", 'Title,Item_x0020_Type,PortfolioLevel,PortfolioStructureID,ParentLookupId');
            $level = self::maxLevel($rows) + 1;
            $label = $parent['PortfolioStructureID'] . '-' . self::LETTER[$type] . $level;
            $fields['ParentLookupId'] = $parentId;
            if (($parent['PortfolioTypeLookupId'] ?? '') !== '') {
                $fields['PortfolioTypeLookupId'] = (int) $parent['PortfolioTypeLookupId'];
            }
            if (($parent['FeatureTypeLookupId'] ?? '') !== '') {
                $fields['FeatureTypeLookupId'] = (int) $parent['FeatureTypeLookupId'];
            }
            $where = "under {$parent['PortfolioStructureID']} {$parent['Title']}";
        }
        $fields['PortfolioLevel'] = $level;
        $fields['PortfolioStructureID'] = $label;
        if (trim((string) ($a['description'] ?? '')) !== '') {
            $fields['Background'] = trim((string) $a['description']);
        }
        // duplicates: same type; for children only under the same parent
        $same = $type === 'Component' ? $rows : $rows;
        $projects = [];
        foreach (array_values(array_unique(array_map('intval', (array) ($a['tagToProjectIds'] ?? [])))) as $pid) {
            $p = $pid > 0 ? $this->item($pid) : null;
            if (!$p || !in_array($p['Item_x0020_Type'] ?? '', ['Project', 'Sprint', 'Cycle'], true)) {
                throw new RuntimeException("tagToProjectIds: item $pid is not a Project, Sprint or Cycle. Nothing was created.");
            }
            $projects[] = ['id' => $pid, 'label' => (string) ($p['PortfolioStructureID'] ?? ''), 'title' => (string) ($p['Title'] ?? '')];
        }
        $preview = ['type' => $type, 'title' => $title, 'label' => $label, 'where' => $where,
            'alsoAddedToProjectTags' => array_map(fn($p) => "{$p['label']} {$p['title']}", $projects)];
        $signed = $fields;
        $res = $this->flow('create_portfolio', $a, $caller, $signed, $preview, $this->similar($title, $same), 'portfolio', ['tagProjects' => array_column($projects, 'id')]);
        return $res;
    }


    // ------------------------------------------------------------ SPRINT / CYCLE

    /** Sprint under a Project (P###-X<n>) or Cycle under a Sprint (P###-X<n>-C<n>), Master Tasks list. Portfolio tags are inherited from the parent. */
    public function pxc(array $a, array $caller): array
    {
        $title = $this->title($a);
        $type = ucfirst(strtolower(trim((string) ($a['type'] ?? 'Sprint'))));
        if (!in_array($type, ['Sprint', 'Cycle'], true)) {
            throw new RuntimeException('type must be Sprint or Cycle.');
        }
        $want = $type === 'Sprint' ? 'Project' : 'Sprint';
        $parentId = (int) ($a['parentId'] ?? 0);
        $parent = $parentId ? $this->item($parentId) : null;
        if (!$parent || ($parent['Item_x0020_Type'] ?? '') !== $want) {
            throw new RuntimeException("A $type needs parentId = the id of an existing $want (find it with list_records). Nothing was created.");
        }
        $plabel = trim((string) ($parent['PortfolioStructureID'] ?? ''));
        if ($plabel === '') {
            throw new RuntimeException("The parent (id $parentId) has no label, so a child label cannot be built. Fix it in the Restructure tool first. Nothing was created.");
        }
        $rows = $this->rows("fields/Item_x0020_Type eq '$type' and fields/ParentLookupId eq $parentId", 'Title,Item_x0020_Type,PortfolioLevel,PortfolioStructureID,ParentLookupId');
        $level = self::maxLevel($rows) + 1;
        $label = $plabel . '-' . ($type === 'Sprint' ? 'X' : 'C') . $level;
        $tags = [];
        foreach ((array) ($parent['Portfolios'] ?? []) as $x) {
            if ((int) ($x['LookupId'] ?? 0) > 0) {
                $tags[(int) $x['LookupId']] = true;
            }
        }
        $extra = $this->csfTags((array) ($a['portfolioIds'] ?? []));
        foreach ($extra as $t) {
            $tags[$t['id']] = true;
        }
        $fields = ['Title' => $title, 'Item_x0020_Type' => $type, 'ParentLookupId' => $parentId, 'PortfolioLevel' => $level, 'PortfolioStructureID' => $label, 'PriorityRank' => 4, 'Priority' => '(4) Normal'];
        if (trim((string) ($a['description'] ?? '')) !== '') {
            $fields['Background'] = trim((string) $a['description']);
        }
        if ($tags) {
            $fields['PortfoliosLookupId@odata.type'] = 'Collection(Edm.Int32)';
            $fields['PortfoliosLookupId'] = array_keys($tags);
        }
        $preview = ['type' => $type, 'title' => $title, 'label' => $label, 'where' => "under $plabel " . ($parent['Title'] ?? ''), 'portfolioTagsInherited' => max(0, count($tags) - count($extra)),
            'extraPortfolioTags' => array_map(fn($t) => "{$t['label']} {$t['title']}", $extra)];
        if (!$tags) {
            $preview['warning'] = 'No portfolio tags: neither the parent nor this call has any. Add portfolioIds if it should be linked.';
        }
        return $this->flow('create_sprint_cycle', $a, $caller, $fields, $preview, $this->similar($title, $rows), 'pxc');
    }

    // ---------------------------------------------------------- ACTIVITY / WORKSTREAM

    private function taskList(): string
    {
        return (string) ($this->config['sharepoint']['tasksListId'] ?? '');
    }

    private function taskRows(string $filter, string $select): array
    {
        $url = "https://graph.microsoft.com/v1.0/sites/{$this->site()}/lists/{$this->taskList()}/items?" . http_build_query(['$expand' => "fields(\$select=$select)", '$filter' => $filter, '$top' => '500']);
        $out = [];
        for ($p = 0; $url && $p < 40; $p++) {
            $r = Http::getJson($url, $this->h());
            if ($r['status'] !== 200) {
                throw new RuntimeException("Could not read the task list ({$r['status']}): " . substr($r['raw'], 0, 200));
            }
            foreach ($r['body']['value'] ?? [] as $i) {
                $f = $i['fields'] ?? [];
                $f['_id'] = (int) $i['id'];
                $out[] = $f;
            }
            $url = $r['body']['@odata.nextLink'] ?? null;
        }
        return $out;
    }

    private function taskItem(int $id): ?array
    {
        $r = Http::getJson("https://graph.microsoft.com/v1.0/sites/{$this->site()}/lists/{$this->taskList()}/items/$id?\$expand=fields", $this->h());
        if ($r['status'] === 404) {
            return null;
        }
        if ($r['status'] !== 200) {
            throw new RuntimeException("Could not read task item $id ({$r['status']})");
        }
        $f = $r['body']['fields'] ?? [];
        $f['_id'] = $id;
        return $f;
    }

    /** Activity (A<n>, list-wide numbering) or Workstream under an Activity (<activity>-W<n>), task list. Tasks are made with create_task. */
    public function activity(array $a, array $caller): array
    {
        $title = $this->title($a);
        $type = ucfirst(strtolower(trim((string) ($a['type'] ?? 'Activity'))));
        if (!in_array($type, ['Activity', 'Workstream'], true)) {
            throw new RuntimeException('type must be Activity or Workstream (use create_task for a Task).');
        }
        $parent = null;
        $fields = ['Title' => $title, 'TaskTypeLookupId' => $type === 'Activity' ? '1' : '3', 'Status' => 'Not Started', 'PercentComplete' => 0, 'PriorityRank' => 4, 'Priority' => '(4) Normal'];
        $tagP = $tagJ = null;
        if ($type === 'Activity') {
            if (!empty($a['parentId'])) {
                throw new RuntimeException('An Activity is a root and has no parent. Use type Workstream with parentId to put one under an Activity.');
            }
            $rows = $this->taskRows('fields/TaskTypeLookupId eq 1', 'Title,TaskID,TaskLevel');
            $level = 0;
            foreach ($rows as $r) {
                $level = max($level, (int) ($r['TaskLevel'] ?? 0));
            }
            $level++;
            $label = 'A' . $level;
            if (array_filter($rows, fn($r) => ($r['TaskID'] ?? '') === $label)) {
                throw new RuntimeException("Label $label already exists although it is the next number: the list needs repair. Nothing was created.");
            }
            $where = 'a new Activity';
            $pid = (int) ($a['portfolioId'] ?? 0);
            $jid = (int) ($a['projectId'] ?? 0);
            $tagP = $pid ? $this->item($pid) : null;
            $tagJ = $jid ? $this->item($jid) : null;
            if ($pid && (!$tagP || !in_array($tagP['Item_x0020_Type'] ?? '', self::CSF, true))) {
                throw new RuntimeException("portfolioId $pid is not a Component, SubComponent or Feature. Nothing was created.");
            }
            if ($jid && (!$tagJ || !in_array($tagJ['Item_x0020_Type'] ?? '', ['Project', 'Sprint', 'Cycle'], true))) {
                throw new RuntimeException("projectId $jid is not a Project, Sprint or Cycle. Nothing was created.");
            }
            $day = gmdate('j M Y');
            $fields['Sitestagging'] = json_encode([['ClienTimeDescription' => '100', 'Title' => 'HHHH', 'localSiteComposition' => true,
                'SiteImages' => 'https://hhhhteams.sharepoint.com/sites/HHHH/SiteCollectionImages/ICONS/Foundation/icon_hhhh.png', 'Date' => $day, 'ClientCategory' => []]], JSON_UNESCAPED_SLASHES);
        } else {
            $parentId = (int) ($a['parentId'] ?? 0);
            $parent = $parentId ? $this->taskItem($parentId) : null;
            if (!$parent || (string) ($parent['TaskTypeLookupId'] ?? '') !== '1') {
                throw new RuntimeException('A Workstream needs parentId = the id of an existing Activity (find it with list_records or get_task_live). Nothing was created.');
            }
            $plabel = trim((string) ($parent['TaskID'] ?? ''));
            if ($plabel === '') {
                throw new RuntimeException("The Activity (id $parentId) has no label (TaskID), so a Workstream label cannot be built. Fix it first. Nothing was created.");
            }
            $rows = $this->taskRows("fields/TaskTypeLookupId eq 3 and fields/ParentTaskLookupId eq $parentId", 'Title,TaskID,TaskLevel');
            $level = 0;
            foreach ($rows as $r) {
                $level = max($level, (int) ($r['TaskLevel'] ?? 0));
            }
            $level++;
            $label = $plabel . '-W' . $level;
            $fields['ParentTaskLookupId'] = $parentId;
            foreach (['PortfolioLookupId', 'ProjectLookupId', 'Sitestagging', 'SiteCompositionSettings'] as $k) {
                if (($parent[$k] ?? '') !== '' && $parent[$k] !== null) {
                    $fields[$k] = $parent[$k];
                }
            }
            $where = "under $plabel " . ($parent['Title'] ?? '');
        }
        $fields['TaskLevel'] = $level;
        $fields['TaskID'] = $label;
        if ($tagP) {
            $fields['PortfolioLookupId'] = (string) $tagP['_id'];
            $fields['RelevantPortfolioLookupId'] = [(int) $tagP['_id']];
            $fields['RelevantPortfolioLookupId@odata.type'] = 'Collection(Edm.Int32)';
        }
        if ($tagJ) {
            $fields['ProjectLookupId'] = (string) $tagJ['_id'];
        }
        $people = (new TaskCreate($this->sp, $this->config, sys_get_temp_dir(), 'x'))->resolvePeople((array) ($a['assignedTo'] ?? []));
        if ($people) {
            $ids = array_map(fn($p) => (int) $p['id'], $people);
            foreach (['AssignedToLookupId', 'TeamMembersLookupId'] as $col) {
                $fields[$col] = $ids;
                $fields[$col . '@odata.type'] = 'Collection(Edm.Int32)';
            }
        }
        if (trim((string) ($a['description'] ?? '')) !== '') {
            $fields['Body'] = trim((string) $a['description']);
        }
        $due = trim((string) ($a['dueDate'] ?? ''));
        if ($due !== '') {
            if (!(preg_match('/^\d{4}-\d{2}-\d{2}$/', $due) && checkdate((int) substr($due, 5, 2), (int) substr($due, 8, 2), (int) substr($due, 0, 4)))) {
                throw new RuntimeException('dueDate must be a real date as YYYY-MM-DD.');
            }
            $fields['DueDate'] = $due . 'T00:00:00Z';
        }
        $tagged = $tagP ? "{$tagP['PortfolioStructureID']} {$tagP['Title']}" : ($parent && ($parent['PortfolioLookupId'] ?? '') !== '' ? 'inherited from the Activity' : null);
        $project = $tagJ ? "{$tagJ['PortfolioStructureID']} {$tagJ['Title']}" : ($parent && ($parent['ProjectLookupId'] ?? '') !== '' ? 'inherited from the Activity' : null);
        $preview = ['type' => $type, 'title' => $title, 'label' => $label, 'where' => $where, 'portfolio' => $tagged, 'project' => $project, 'assignedTo' => array_map(fn($p) => $p['name'], $people)];
        if (!$tagged && !$project) {
            $preview['warning'] = 'Not tagged to any portfolio item or project. Add portfolioId and/or projectId so the ' . $type . ' shows in the tree.';
        }
        // duplicates: same title among Activities (list-wide) or among the Workstreams of the same Activity
        $norm = fn(string $t) => preg_replace('/\s+/u', ' ', mb_strtolower(trim($t)));
        $hard = [];
        foreach ($rows as $r) {
            if ($norm((string) ($r['Title'] ?? '')) === $norm($title)) {
                $hard[] = ['id' => (string) $r['_id'], 'title' => (string) $r['Title'], 'label' => (string) ($r['TaskID'] ?? ''), 'link' => Links::task($r['_id'])];
            }
        }
        return $this->flow('create_activity', $a, $caller, $fields, $preview, ['hard' => array_slice($hard, 0, 5), 'soft' => []], 'activity');
    }

    // ------------------------------------------------------------------- shared

    private function title(array $a): string
    {
        $t = trim(preg_replace('/\s+/u', ' ', (string) ($a['title'] ?? '')));
        if ($t === '' || mb_strlen($t) > 255) {
            throw new RuntimeException('title is required (max 255 characters).');
        }
        return $t;
    }

    private function csfType(string $t): string
    {
        foreach (self::CSF as $c) {
            if (strcasecmp($c, trim($t)) === 0) {
                return $c;
            }
        }
        throw new RuntimeException('type must be Component, SubComponent or Feature.');
    }

    private function flow(string $tool, array $a, array $caller, array $fields, array $preview, array $sim, string $kind, array $extra = []): array
    {
        $email = mb_strtolower(trim((string) ($caller['email'] ?? '')));
        if ($email === '') {
            throw new RuntimeException('This needs a signed-in person. Nothing was created.');
        }
        $confirm = trim((string) ($a['confirmToken'] ?? ''));
        $signed = $fields + ['_extra' => $extra];
        if ($confirm === '') {
            if (($a['createAnyway'] ?? false) !== true && $sim['hard']) {
                return ['created' => false, 'duplicateFound' => true, 'message' => "We already have a {$preview['type']} that looks the same. Nothing was created and no confirmToken was issued.",
                    'existingItems' => $sim['hard'], 'next' => "Tell the user which existing item(s) match (with the links) and ask if they want to use one of them. Only if the user says it is different and still wants a new one, call $tool again with the same details plus createAnyway=true."];
            }
            $out = ['created' => false, 'preview' => $preview];
            if ($sim['soft']) {
                $out['similarItems'] = $sim['soft'];
                $out['warning'] = 'These existing items are related. Show them to the user with the preview and ask if a new one is really needed.';
            }
            $out['numbering'] = 'The label is allocated as highest existing number + 1 and is checked again at the moment of creating; if someone else created one meanwhile the confirmation is refused and a new preview is needed.';
            $out['confirmToken'] = $this->cw->token($signed, $email);
            $out['next'] = "Nothing was created. Show this preview to the user. Only if they say yes, call $tool again with the SAME arguments plus this confirmToken (valid 15 minutes).";
            return $out;
        }
        $sig = $this->cw->verify($confirm, $signed, $email);
        $res = $this->cw->once($sig, function () use ($fields, $extra, $kind, $preview) {
            $fields['ComponentGuid'] = $kind === 'portfolio' ? self::uuid() : null;
            if ($fields['ComponentGuid'] === null) {
                unset($fields['ComponentGuid']);
            }
            $list = $kind === 'activity' ? $this->taskList() : $this->master();
            $r = Http::postJson("https://graph.microsoft.com/v1.0/sites/{$this->site()}/lists/$list/items", $this->h(), ['fields' => $fields]);
            if ($r['status'] >= 300) {
                throw new RuntimeException("SharePoint refused the new item: {$r['status']} " . substr($r['raw'], 0, 300) . ' Nothing was created.');
            }
            $id = (int) ($r['body']['id'] ?? 0);
            $tagged = [];
            foreach ((array) ($extra['tagProjects'] ?? []) as $pid) {
                $tagged[] = $this->addTag((int) $pid, $id);
            }
            return ['id' => $id, 'tagged' => $tagged];
        });
        $id = (int) $res['id'];
        $link = $kind === 'activity' ? Links::task($id) : (in_array($kind, ['project', 'pxc'], true) ? Links::project($id) : Links::portfolio($id));
        $this->cw->log("$email created {$preview['type']} $id {$preview['label']}: {$preview['title']}");
        return ['created' => true, 'itemId' => $id, 'label' => $preview['label'], 'link' => $link, 'markdown' => '[' . $preview['title'] . '](' . $link . ')', 'preview' => $preview,
            'projectTags' => $res['tagged'] ?: null];
    }

    private function addTag(int $projectId, int $newId): string
    {
        $p = $this->item($projectId);
        $ids = [];
        foreach ((array) ($p['Portfolios'] ?? []) as $x) {
            $ids[] = (int) ($x['LookupId'] ?? 0);
        }
        $ids = array_values(array_unique(array_filter(array_merge($ids, [$newId]))));
        $r = Http::request('PATCH', "https://graph.microsoft.com/v1.0/sites/{$this->site()}/lists/{$this->master()}/items/$projectId/fields",
            $this->h() + ['Content-Type' => 'application/json'], json_encode(['PortfoliosLookupId@odata.type' => 'Collection(Edm.Int32)', 'PortfoliosLookupId' => $ids]));
        return $r['status'] < 300 ? "project $projectId tagged" : "project $projectId NOT tagged ({$r['status']}): add the tag by hand";
    }

    private static function uuid(): string
    {
        $d = random_bytes(16);
        $d[6] = chr((ord($d[6]) & 0x0f) | 0x40);
        $d[8] = chr((ord($d[8]) & 0x3f) | 0x80);
        return vsprintf('%s%s-%s-%s-%s-%s%s%s', str_split(bin2hex($d), 4));
    }
}
