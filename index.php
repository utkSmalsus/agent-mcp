<?php
declare(strict_types=1);

// PHP's date.timezone defaults to UTC when unset — confirmed live that dogado's shared hosting
// (and this Mac's local PHP CLI) both silently do exactly that. Every "today"/"yesterday"/"this
// week" filter in StructuredFilters.php uses DateTimeImmutable('today'), which is UTC midnight,
// not this organization's actual IST work day — for roughly 5.5 hours after real IST midnight
// (00:00-05:30 IST), "today" would still resolve to yesterday's UTC date. Set explicitly rather
// than relying on the host's default, which is not guaranteed and already proven wrong once.
date_default_timezone_set('Asia/Kolkata');

require_once __DIR__ . '/lib/Mcp.php';
require_once __DIR__ . '/lib/Qdrant.php';
require_once __DIR__ . '/lib/Embedder.php';
require_once __DIR__ . '/lib/Hybrid.php';
require_once __DIR__ . '/lib/MeetingAccess.php';
require_once __DIR__ . '/lib/SharePoint.php';
require_once __DIR__ . '/lib/StructuredFilters.php';
require_once __DIR__ . '/lib/TextMatch.php';
require_once __DIR__ . '/lib/ContainerResolver.php';
require_once __DIR__ . '/lib/Prompts.php';
require_once __DIR__ . '/lib/GitHub.php';
require_once __DIR__ . '/lib/Links.php';
require_once __DIR__ . '/lib/TaskView.php';
require_once __DIR__ . '/lib/TeamsAuth.php';
require_once __DIR__ . '/lib/McpOAuth.php';
require_once __DIR__ . '/lib/Teams.php';
require_once __DIR__ . '/lib/Insights.php';
require_once __DIR__ . '/lib/ToolGuide.php';
require_once __DIR__ . '/lib/TaskCreate.php';
require_once __DIR__ . '/lib/StructureCreate.php';
require_once __DIR__ . '/lib/MeetingCreate.php';
require_once __DIR__ . '/lib/MeetingFollowup.php';
require_once __DIR__ . '/lib/LiveTime.php';
require_once __DIR__ . '/lib/HrData.php';

/**
 * Every tool handler here is declared `: string` and returns json_encode(...) directly — PHP's
 * strict_types then requires that call to actually produce a string. json_encode() returns `false`
 * instead when ANY string anywhere in the data isn't valid UTF-8, which throws a raw TypeError
 * ("Return value must be of type string, false returned") that aborts the whole request with no
 * useful error message. Confirmed live: a real meeting record ingested with a corrupted/invalid
 * UTF-8 byte sequence (likely from a Hindi/Devanagari transcript import) crashed
 * investigate_transcript_context outright whenever it ranked into that call's top matches — not a
 * rare edge case, roughly 2 of 3 real targeted lookups hit it in one live test. JSON_INVALID_UTF8_
 * SUBSTITUTE replaces the bad bytes with the standard U+FFFD replacement character instead of
 * failing the whole encode — the affected field reads slightly garbled instead of crashing the tool.
 * The real fix (re-ingesting that record with clean text) is a separate, later cleanup; this is the
 * safety net so one bad record can never take down every query that happens to match it.
 */
function jsonEncode($data): string
{
    return json_encode($data, JSON_PRETTY_PRINT | JSON_INVALID_UTF8_SUBSTITUTE);
}

// Only the fields ContainerResolver actually needs — requesting the full payload (including every
// portfolio/project's `text` blob) for ~3400 records was confirmed live to add several seconds on
// top of an already near-30s-limit request.
const CONTAINER_RESOLUTION_FIELDS = ['title', 'type', 'parentId', 'sharePointItemId', 'status', 'timestamp'];

// Every field StructuredFilters/ContainerResolver's filtering, sorting, deduping, and person/
// container matching actually reads — deliberately excludes `title`/`text`/display-only fields.
// Qdrant is a CLOUD instance (not local) here — confirmed live that fetching the FULL payload
// (with `text`) for count_records' worst case (14,833 tasks, no type filter) took 35s+ and
// regularly exceeded PHP's 30s execution limit; without `text` alone it dropped to ~17s. count_records
// never displays a record, so it never needs `title`/`text`/`projectName`/etc. at all.
const FILTER_FIELDS = [
    'type', 'sharePointItemId', 'sourceKey', 'chunkIndex', 'owner', 'authorName', 'status',
    'dueDate', 'timeDate', 'timestamp', 'start', 'projectId', 'portfolioId', 'itemType',
];
// list_records additionally needs to DISPLAY a record — every field its own output includes,
// except `text` (hydrated separately, see hydrateShownText(), only for the few rows actually shown).
const LIST_DISPLAY_FIELDS = ['title', 'projectName', 'portfolioName', 'hierarchyPath', 'timeHours', 'taskId'];

// Exactly the fields TextMatch::recordSearchText()/scoreRecordMatch()/compactRecord() read — unlike
// count_records/list_records this genuinely needs `text` (that's the whole evidence a report gets
// written from), so this can't be trimmed the same way; it only drops the OTHER, unused metadata
// (site/list ids, structureId, chunk bookkeeping, dueDate/timeDate/timeHours, etc.), which still
// meaningfully shrinks the transfer for a type like "meeting" where those extra fields multiply
// across thousands of records.
const INVESTIGATE_FIELDS = [
    'type', 'title', 'projectName', 'portfolioName', 'hierarchyPath', 'itemType',
    'taskId', 'taskCode', 'meetingId', 'authorName', 'status', 'timestamp', 'text', 'sharePointItemId',
    'projectId', 'portfolioId', 'owner', 'dueDate',
];
// Confirmed live: a full-payload "meeting" scroll (real transcripts included) can be ~19MB and
// exceed both cURL's and PHP's default 30s limits — this handler is inherently heavier than a
// count/list call (it exists to read whole transcripts), so it gets a longer budget rather than
// being squeezed into the same window as a fast lookup.
const INVESTIGATE_TIMEOUT_SECONDS = 60;

/** Fetches `text` only for the small slice of records actually being returned to the caller —
 *  the expensive part of a full scroll is transferring every record's `text` blob over the network
 *  to a cloud Qdrant instance, which is wasted work for the thousands of rows filtered out before
 *  ever being shown. Merges by Qdrant's own point id (`_qid`, attached by scrollPayloads/
 *  fetchPayloadsByPointIds) rather than sharePointItemId, which has no payload index on this
 *  collection. */
/**
 * Percent complete is not a stored field: it only exists inside each record's text ("Completion: 80%"). So this keeps the
 * records whose percent matches $spec (">=90", "<50", "80", "=100"), reading the text in batches ONLY for the records that
 * already passed every other filter. Returns [kept records, null], or [[], message] when there are too many to read in time.
 * Records without a percent in their text are left out.
 */
function filterByCompletion(Qdrant $qdrant, array $items, string $spec): array
{
    if (!preg_match('/^\s*(>=|<=|>|<|=)?\s*(\d{1,3})(?:\.\d+)?\s*%?\s*$/', $spec, $m)) {
        throw new RuntimeException('completion must look like "80", ">=90" or "<50"');
    }
    $op = $m[1] ?: '=';
    $want = (int) $m[2];
    if (count($items) > 20000) {
        return [[], 'Too many records to read the percent from. Narrow it by person, project, status or date first.'];
    }
    set_time_limit(150);
    $started = time();
    $kept = [];
    foreach (array_chunk($items, 1000) as $batch) {
        if (time() - $started > 100) {
            return [[], 'Reading the percent from this many records took too long. Narrow it by person, project, status or date first.'];
        }
        $textByQid = [];
        foreach ($qdrant->fetchPayloadsByPointIds(array_column($batch, '_qid'), ['text']) as $p) {
            $textByQid[$p['_qid']] = (string) ($p['text'] ?? '');
        }
        foreach ($batch as $item) {
            if (!preg_match('/\bCompletion:\s*(\d+(?:\.\d+)?)\s*%/i', $textByQid[$item['_qid'] ?? null] ?? '', $c)) {
                continue;
            }
            $have = (float) $c[1];
            $ok = match ($op) { '>=' => $have >= $want, '<=' => $have <= $want, '>' => $have > $want, '<' => $have < $want, default => $have == $want };
            if ($ok) {
                $item['_completion'] = $have;
                $kept[] = $item;
            }
        }
    }
    return [$kept, null];
}

function hydrateShownText(Qdrant $qdrant, array $shown): array
{
    if (!$shown) {
        return $shown;
    }
    $qids = array_column($shown, '_qid');
    $textByQid = [];
    foreach ($qdrant->fetchPayloadsByPointIds($qids, ['text']) as $p) {
        $textByQid[$p['_qid']] = $p['text'] ?? null;
    }
    return array_map(function ($item) use ($textByQid) {
        $item['text'] = $textByQid[$item['_qid'] ?? null] ?? null;
        return $item;
    }, $shown);
}

/** Fetched ONCE per request and shared by both resolvePersonFilterWithFallback() (to rule out a
 *  project name being mis-tried as a person) and the inline container resolution in each handler
 *  below — avoids a second ~2-5s scroll for the same data. Skipped entirely (empty array) when the
 *  question has no real content to name a container with — the vast majority of plain date/status/
 *  person questions ("how many meetings last week") reference no project at all, so paying for this
 *  scroll on every single count/list call was pure waste on top of an already tight time budget. */
function fetchContainerItems(Qdrant $qdrant, string $question): array
{
    if (!ContainerResolver::hasRealContentWords(ContainerResolver::sanitizeForEntityResolution($question))) {
        return [];
    }
    return $qdrant->scrollPayloads(['portfolio', 'project'], 30000, 2000, CONTAINER_RESOLUTION_FIELDS);
}

$config = require __DIR__ . '/config.php';
Links::setBase($config['spa']['baseUrl'] ?? null);
Teams::$graphBase = $config['graphBase'] ?? Teams::$graphBase;

/**
 * This URL had no authentication at all until now — confirmed live that a plain curl request with
 * no credentials returned full task/meeting/project data. Checked BEFORE any tool is registered or
 * any request is dispatched, so a missing/wrong token never reaches real logic.
 *
 * Per the MCP spec's own Authorization Server Requests section, an access token SHOULD travel in
 * the `Authorization: Bearer <token>` header, never the URL query string (a URL is exactly what
 * gets pasted into connector configs, screenshotted, and shared — a token embedded in it leaks
 * right along with it) — used for every client that lets you set a custom header (Claude Code,
 * Codex). getallheaders()/apache_request_headers() is the fallback because some PHP-on-Apache
 * setups (confirmed a real risk on shared hosting like dogado) don't populate
 * $_SERVER['HTTP_AUTHORIZATION'] unless mod_rewrite is configured to pass it through explicitly.
 *
 * `?key=` query-param fallback exists ONLY because ChatGPT's custom-connector UI (confirmed live)
 * offers no way to attach a static header at all — its Authentication dropdown is OAuth / Mixed /
 * No Auth, nothing else. Accepted as a deliberate, narrower exception for that one client (with
 * "No Auth" selected there) rather than the primary method — still strictly better than the
 * no-auth-at-all state this replaces.
 *
 * Fails closed on a missing config['authToken'] (rejects every request) rather than silently
 * running open — a forgotten/misconfigured config.local.php on a fresh deploy must never be the
 * difference between "protected" and "wide open" without at least a clear, loud 401 (visible
 * immediately in any client's first request) as the signal something's missing.
 */
function checkAuth(array $config): ?array
{
    $expected = $config['authToken'] ?? null;

    $header = $_SERVER['HTTP_AUTHORIZATION']
        ?? $_SERVER['REDIRECT_HTTP_AUTHORIZATION']
        ?? null;
    if ($header === null && function_exists('getallheaders')) {
        foreach (getallheaders() as $name => $value) {
            if (strcasecmp($name, 'Authorization') === 0) {
                $header = $value;
                break;
            }
        }
    }

    $provided = null;
    if ($header !== null && preg_match('/^Bearer\s+(.+)$/i', trim($header), $m)) {
        $provided = $m[1];
    } elseif (isset($_GET['key'])) {
        $provided = $_GET['key'];
    }

    if ($expected !== null && $provided !== null && hash_equals($expected, $provided)) {
        return null; // shared token: full access to the knowledge tools, no personal identity
    }
    $serviceToken = $config['serviceToken'] ?? null;
    if ($serviceToken && $provided !== null && hash_equals($serviceToken, $provided)) {
        // The AI service (Meeting Tool assistant). On its own it is read-only (SERVICE_TOOLS). When it also passes
        // the signed-in person's own Microsoft token, that person is verified and acts with all their tools
        // (Teams chats, EOD reports, saving), exactly as in Claude Code.
        $userToken = $_SERVER['HTTP_X_USER_GRAPH_TOKEN'] ?? null;
        if ($userToken === null || $userToken === '') {
            return ['service' => true, 'name' => 'ai-service'];
        }
        $me = Http::request('GET', Teams::$graphBase . '/me?$select=displayName,mail,userPrincipalName', ['Authorization' => 'Bearer ' . $userToken]);
        $email = strtolower(trim((string) ($me['body']['mail'] ?? $me['body']['userPrincipalName'] ?? '')));
        $teamsAuth = new TeamsAuth($config);
        if ($me['status'] !== 200 || $email === '' || !$teamsAuth->isEmailAllowed($email)) {
            http_response_code(401);
            header('Content-Type: application/json');
            echo json_encode(['error' => ['code' => -32001, 'message' => 'The signed-in user is not valid or not on the allowed list']]);
            exit;
        }
        return ['service' => true, 'name' => (string) ($me['body']['displayName'] ?? $email), 'email' => $email, 'graphToken' => $userToken];
    }

    // A personal token from connect.php identifies one signed-in person (needed for Teams tools).
    $teamsAuth = new TeamsAuth($config);
    $caller = $provided !== null ? $teamsAuth->findByMcpToken($provided) : null;
    if ($caller === null && $provided !== null && $teamsAuth->isConfigured()) {
        $caller = (new McpOAuth($teamsAuth))->findByAccessToken($provided);
    }
    if ($caller === null) {
        http_response_code(401);
        // Tells MCP apps where the sign-in lives, so "add custom MCP" can start the login by itself.
        $challenge = 'Bearer realm="hhhh-mcp"' . ($provided !== null ? ', error="invalid_token"' : '');
        if ($teamsAuth->isConfigured()) {
            $challenge .= ', resource_metadata="' . (new McpOAuth($teamsAuth))->protectedResourceUrl() . '"';
        }
        header('WWW-Authenticate: ' . $challenge);
        header('Content-Type: application/json');
        echo json_encode(['error' => ['code' => -32001, 'message' => 'Unauthorized — missing or invalid Authorization: Bearer token']]);
        exit;
    }
    return $caller;
}

$caller = checkAuth($config);

$qdrant = new Qdrant($config);
$embedder = new Embedder($config);
$sharepoint = new SharePoint($config);
$github = new GitHub($config);
$teamsAuth = new TeamsAuth($config);
$teams = new Teams($teamsAuth);

const RECORD_TYPES = ['portfolio', 'project', 'task', 'meeting', 'timeentry'];
const LISTABLE_TYPES = ['portfolio', 'project', 'task', 'timeentry'];

/** Real owner/author names across one or more types, for person-filter validation. */
function collectRealNamesAcrossTypes(array $itemsByType, array $types): array
{
    $names = [];
    foreach ($types as $t) {
        foreach (StructuredFilters::collectRealNames($itemsByType[$t] ?? [], $t) as $n) {
            $names[$n] = true;
        }
    }
    return array_keys($names);
}

/**
 * Resolves the person filter against the (possibly container-narrowed) $itemsByType first — the
 * fast path, since that data was already fetched for counting/listing anyway. If that comes back
 * "unresolved" AND a container filter narrowed what was fetched, a REAL person can still fail this
 * incorrectly just because they happen to own nothing in that specific project/portfolio (confirmed
 * live: "how many tasks does Deepak Trivedi have in SPA" — a real, active person — wrongly blocked
 * as an unknown person, because the SPA-scoped task set alone didn't happen to include his name).
 * Falls back to a full, unscoped scroll of the same types ONLY in that specific case, to correctly
 * distinguish "real person, zero matches in this project" (should count as 0) from "not a real
 * person at all" (must fail closed) — the container-scoped $itemsByType stays authoritative for the
 * actual count either way, only the name-validation pool widens.
 * @return array{0: array, 1: ?string} [personFilter, blockedMessage-or-null]
 */
function resolvePersonFilterWithFallback(
    string $question,
    array $itemsByType,
    array $types,
    array $containerTitles,
    ?array $container,
    Qdrant $qdrant
): array {
    $names = collectRealNamesAcrossTypes($itemsByType, $types);
    $personFilter = StructuredFilters::resolvePersonFilter($question, $names, $containerTitles);
    if ($personFilter['ambiguous']) {
        return [$personFilter, StructuredFilters::ambiguousPersonAnswer($personFilter['candidateText'], $personFilter['ambiguous'])];
    }
    if ($personFilter['requested'] && !$personFilter['resolvedName'] && $container !== null) {
        $fullItemsByType = [];
        foreach ($types as $t) {
            $fullItemsByType[$t] = $qdrant->scrollPayloads([$t], 30000, 2000, FILTER_FIELDS);
        }
        $fullNames = collectRealNamesAcrossTypes($fullItemsByType, $types);
        $retry = StructuredFilters::resolvePersonFilter($question, $fullNames, $containerTitles);
        if (!$retry['ambiguous'] && ($retry['resolvedName'] || !$retry['requested'])) {
            return [$retry, null];
        }
    }
    if ($personFilter['requested'] && !$personFilter['resolvedName']) {
        return [$personFilter, StructuredFilters::unresolvedPersonAnswer($personFilter['candidateText'])];
    }
    return [$personFilter, null];
}

$mcp = new Mcp();
// The AI service gets data and code lookups only: no saving into meetings, no Teams (those need a person).
const SERVICE_TOOLS = [
    'list_records', 'count_records', 'find_recent_meetings', 'get_task_live', 'investigate_transcript_context', 'search_knowledge',
    'start_project_intelligence_report', 'github_list_repos', 'github_search_code', 'github_read_file', 'github_list_commits', 'github_list_branches', 'github_compare_branches',
    'who_is_working_today',
];
if (!empty($caller['service']) && empty($caller['email'])) {
    $mcp->setAllowedTools(SERVICE_TOOLS);
}
$mcp->setInstructions(
    "HHHH company assistant. Answering rules:\n" .
    "- How a tool, screen, button or popup WORKS (Meeting Tool, HR Management, Task Profile, the MCP itself, the daily reports): call tool_guide FIRST and answer only from its passages; if they do not cover it, say so.\n" .
    "- Creating: create_task, create_project, create_portfolio, create_sprint_cycle, create_activity, create_meeting all work in two steps (preview, then confirmToken after the user's yes). Always show the preview and any duplicate warning; reuse an existing item when one fits. Meetings always use the one fixed Teams link. \"Summarise the last meeting / what is done and pending\": meeting_followup.\n" .
    "- Leave, attendance and salary-related questions: use leave_summary / attendance_summary (people see only their own unless they are HR viewers); never guess a salary deduction. Claude usage: claude_usage. \"How many leaves do I have left\": leave_summary (its allowance part, never subtract by guessing); \"what is the leave policy / rule\": leave_policy (quote it). Active / ex task users: task_users.\n" .
    "- When the user gives a task id or a Task-Management link (taskId=...): call get_task_live FIRST. It reads that task live from SharePoint, " .
    "so it is current even if the search index is a day old. Then use teams_find_eod_reports with the task id for recent updates.\n" .
    "- Status / progress / \"what is going on\" questions about a project, portfolio, task or person: use list_records " .
    "(and investigate_transcript_context when helpful) AND teams_find_eod_reports with a topic. Developers post an EOD " .
    "report every day (mandatory) but often do not update tasks, so the EOD reports are usually the most recent source. " .
    "If the task data is empty or old, say so and answer from the EOD reports, quoting who posted what and when.\n" .
    "- \"Who is working on what today / yesterday\", \"what is X working on today\": call who_is_working_today (live from SharePoint, the tasks people marked as working on that day). It only knows tasks people marked, so for \"what did X work on\" also check list_records (tasks updated), time entries, github_list_commits and the EOD reports.\n" .
    "- If teams_find_eod_reports says a personal sign-in is needed, answer from the data you have and say EOD reports were not checked.\n" .
    "- Write tasks, projects and portfolios as Markdown links using the markdown / projectMarkdown / portfolioMarkdown values returned.\n" .
    "- Never invent updates, ids or links.\n\n" .
    "CHAT MESSAGE FORMAT (when asked for the latest/recent message or what someone wrote in a Teams chat; never one long paragraph):\n" .
    "**<chat name>** (one line), then \"Posted by <name> on <sentAtIST>\" (use sentAtIST, never convert time zones yourself).\n" .
    "Then the message itself rebuilt with its own structure: a short bold heading per topic, then one bullet per item with nested bullets kept as they are, a blank line between topics. Keep the wording, do not rewrite it into a summary unless asked. Start with a one-line gist (\"EOD report: React Shared UI, OMT fixes, deployment\") when the message is longer than about 10 lines.\n" .
    "If you list several messages, list them newest first as a table | When (IST) | Who | Gist |.\n" .
    "Never mention other chats unless they are relevant to the question.\n\n" .
    "STATUS ANSWER FORMAT (always, in this order, with these headings; no scattered paragraphs):\n" .
    "1. **Summary** — 3 to 5 plain sentences at the very top: what the project/topic is (with its project and portfolio links), the overall " .
    "state, what moved in the last days, and the one or two things that need attention. Someone reading only this must understand the situation.\n" .
    "2. **Tasks** — one table: | Task (link) | Status | Owner | Last updated | Latest update |. Latest update comes from the newest EOD report that " .
    "mentions the task, else the task record, else \"No update found\". Newest first.\n" .
    "3. **Recent EOD updates** — grouped by date (newest first), then by person, as short bullets; each bullet says what was done. " .
    "Add the chat in brackets, e.g. (AI Core Group).\n" .
    "4. **Gaps and things to check** — bullets: tasks with stale status or percentage versus the EOD reports, tasks with no owner, " .
    "work reported in EOD that has no task, tasks with no update at all.\n" .
    "5. **Sources** — one line: how many EOD reports, over how many days, from how many chats, and the date of the newest task update.\n" .
    "Keep every section short and factual; leave a section out only if it has nothing in it."
);

$mcp->registerTool(
    'count_records',
    [
        'description' =>
            'Use for EXACT counting questions scoped by type/person/status/overdue/date/project-or-' .
            'portfolio-NAME — e.g. "how many meetings happened last week", "how many tasks does ' .
            'Ankush Das have", "how many overdue tasks", "how many tasks in SPA". A named project/ ' .
            'portfolio is matched against real titles and its FULL descendant subtree (not just ' .
            'exact-title items) — this does NOT apply to "meeting" (a meeting can span multiple ' .
            'projects, so it is silently excluded from a container-scoped multi-type count rather ' .
            'than shown unscoped). Never use semantic/vector search for counting. The returned ' .
            '"count" is exact — report it verbatim. Never recompute, round, or substitute a ' .
            'different number from memory or a separate estimate — a wrong reported count when the ' .
            'tool itself returned the right one is a reporting failure, not a data problem. ' .
            'BREAKDOWNS: set group_by to split the count server-side, never count rows yourself — ' .
            '"itemType" gives the kind of record (projects are Project, Sprint or Cycle; portfolios are ' .
            'Feature, SubComponent, Component, …), "status" gives one count per status. For "how many sprints / ' .
            'cycles / projects" call type "project" with group_by "itemType" and leave sprint/cycle words out of ' .
            'the question text. PERCENT COMPLETE: pass completion ("80", ">=90", "<50") for tasks/projects; it needs a person, project, ' .
            'status or date in the question to stay fast, so narrow first. A date word (today, yesterday, this week) filters by when a record was ' .
            'last UPDATED, not by due date.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'question' => ['type' => 'string', 'description' => 'e.g. "how many meetings happened last week"'],
                'type' => ['type' => 'string', 'enum' => RECORD_TYPES, 'description' => 'Optional: restrict to one record type. Omit to count every type.'],
                'group_by' => ['type' => 'string', 'enum' => ['itemType', 'status'], 'description' => 'Optional: also return the count per value of this field (e.g. Sprint / Project / Cycle for projects).'],
                'completion' => ['type' => 'string', 'description' => 'Optional, tasks/projects only: keep records at this percent complete, e.g. "80", ">=90", "<50". Combine it with a person, project, status or date in the question to keep it fast.'],
            ],
            'required' => ['question'],
        ],
    ],
    function (array $args) use ($qdrant): string {
        $question = $args['question'] ?? '';
        if (!$question) {
            throw new RuntimeException('question is required');
        }
        $question = ContainerResolver::withoutCompanyName($question) ?: $question;
        $type = $args['type'] ?? null;
        if ($type && !in_array($type, RECORD_TYPES, true)) {
            throw new RuntimeException('type must be one of: ' . implode(', ', RECORD_TYPES));
        }
        $typesToCount = $type ? [$type] : RECORD_TYPES;
        $completion = trim((string) ($args['completion'] ?? ''));
        $groupBy = $args['group_by'] ?? null;
        if ($groupBy !== null && !in_array($groupBy, ['itemType', 'status'], true)) {
            throw new RuntimeException('group_by must be one of: itemType, status');
        }

        $statusFilter = StructuredFilters::resolveStatusFilter($question);
        $overdueRequested = StructuredFilters::isOverdueRequested($question);

        // Resolve the container BEFORE scrolling any type's items — a resolved container lets every
        // subsequent scroll go straight to the server-side-filtered (indexed) subtree instead of
        // transferring the WHOLE type's records over the network just to filter them out client-
        // side. Confirmed live: this cut "how many things are in SPA" (all 5 types, no container
        // filtering) from a guaranteed 30s+ timeout to a few seconds.
        // "not completed" is a status, not the start of a project name: keep it out of the container match.
        $containerQuestion = StructuredFilters::withoutStatusNegation($question);
        $containerItems = fetchContainerItems($qdrant, $containerQuestion);
        $containerTitles = array_column($containerItems, 'title');
        $candidateTexts = StructuredFilters::matchNameCandidates($question);
        $containerFilter = $containerItems
            ? ContainerResolver::resolveContainerFilter($containerQuestion, $containerItems, StructuredFilters::matchNameCandidates($containerQuestion), null)
            : ['requested' => false, 'resolved' => null, 'ambiguous' => null, 'candidateText' => null];
        if ($containerFilter['ambiguous']) {
            return jsonEncode(['blocked' => true, 'message' => ContainerResolver::ambiguousContainerAnswer($containerFilter['ambiguous'])]);
        }
        $container = $containerFilter['resolved'];

        // A type with no single-project link (meeting) can't be scoped to a requested container —
        // showing its unconstrained total next to the correctly-scoped types would misread as if it
        // were also about that project. Omit it from a container-scoped multi-type count rather than
        // showing a number that has nothing to do with the question asked.
        $relevantTypes = $container
            ? array_values(array_filter($typesToCount, fn($t) => $t !== 'meeting'))
            : $typesToCount;

        // Fetch every relevant type's items once — resolving the person filter per-type
        // independently was confirmed live to wrongly BLOCK a whole multi-type count just because
        // the person owns no portfolios/projects (a normal, valid state, not "unresolved"): e.g.
        // "how many things does Ankush Das have" failed closed even though he clearly resolves fine
        // for task/timeentry alone. resolvePersonFilterWithFallback() below resolves ONCE against
        // the combined pool across all of them.
        $itemsByType = [];
        foreach ($relevantTypes as $t) {
            $itemsByType[$t] = $container
                ? $qdrant->scrollPayloadsInContainer($t, $container['descendantIds'], 30000, 2000, FILTER_FIELDS)
                : $qdrant->scrollPayloads([$t], 30000, 2000, FILTER_FIELDS);
        }

        [$personFilter, $personBlocked] = resolvePersonFilterWithFallback($question, $itemsByType, $relevantTypes, $containerTitles, $container, $qdrant);
        if ($personBlocked !== null) {
            return jsonEncode(['blocked' => true, 'message' => $personBlocked]);
        }
        if ($containerFilter['requested'] && !$container) {
            return jsonEncode(['blocked' => true, 'message' => ContainerResolver::unresolvedContainerAnswer($containerFilter['candidateText'])]);
        }

        // A type with no person field (meeting) can't be scoped to the requested person either —
        // same reasoning as the container exclusion above, narrowing further.
        if ($personFilter['resolvedName'] !== null) {
            $relevantTypes = array_values(array_filter($relevantTypes, fn($t) => StructuredFilters::personField($t) !== null));
        }

        $counts = [];
        foreach ($relevantTypes as $t) {
            $dateFilter = StructuredFilters::resolveDateFilter($question, $t);
            $filtered = StructuredFilters::applyFilters($itemsByType[$t], $t, $personFilter, $statusFilter, $overdueRequested, $dateFilter);
            if ($completion !== '' && in_array($t, ['task', 'project', 'portfolio'], true)) {
                [$filtered, $tooMany] = filterByCompletion($qdrant, $filtered, $completion);
                if ($tooMany !== null) {
                    return jsonEncode(['blocked' => true, 'message' => $tooMany]);
                }
            }
            $row = ['type' => $t, 'count' => count($filtered)];
            if ($groupBy !== null) {
                $groups = [];
                foreach ($filtered as $item) {
                    $key = trim((string) ($item[$groupBy] ?? '')) ?: '(none)';
                    $groups[$key] = ($groups[$key] ?? 0) + 1;
                }
                arsort($groups);
                $row['groupBy'] = $groupBy;
                $row['groups'] = $groups;
            }
            $counts[] = $row;
        }
        $scope = count($typesToCount) === 1
            ? StructuredFilters::buildScopeText($personFilter, $statusFilter, $overdueRequested, StructuredFilters::resolveDateFilter($question, $typesToCount[0]))
            : StructuredFilters::buildScopeText($personFilter, $statusFilter, $overdueRequested, ['requested' => false, 'range' => null]);
        if ($container) {
            $scope = " in {$container['title']}" . $scope;
        }

        return jsonEncode(['counts' => $counts, 'scope' => $scope ?: null]);
    }
);

$mcp->registerTool(
    'list_records',
    [
        'description' =>
            'Use for filtered/date-scoped LIST questions by type/person/status/overdue/date/project-' .
            'or-portfolio-NAME — e.g. "which tasks are due this week", "time entries logged by ' .
            'Ankush Das today", "latest 5 projects", "tasks in SPA". A named project/portfolio is ' .
            'matched against real titles and its full descendant subtree; for timeentry this only ' .
            'catches entries whose linked task itself resolved to a project/portfolio at ingest time ' .
            '(not guaranteed for every entry). This does NOT do keyword/topic search on title or ' .
            'content (e.g. "tasks about the login bug") — never claim a topic match this tool did ' .
            'not actually filter on; a named PROJECT is a real structural filter, a described TOPIC ' .
            'is not the same thing. Never use semantic/vector search for this. Every field in the ' .
            'result (owner, projectName, portfolioName, status, dates) is the real value from ' .
            'SharePoint — quote it EXACTLY in your answer. Never paraphrase, shorten, or substitute a ' .
            'different-sounding project/portfolio/owner name. Each row also carries link / projectLink / ' .
            'portfolioLink (SPA pages): write task, project and portfolio names as Markdown links using them, ' .
            'copied exactly. A date word (today, yesterday, this week) filters by when a record was last UPDATED, so for ' .
            '"priorities", "open work" or "what is X working on now" leave date words out and ask for the person\'s tasks that are ' .
            'not completed. For percent complete pass completion ("80", ">=90"); long lists come back with shortened text.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'type' => ['type' => 'string', 'enum' => LISTABLE_TYPES],
                'question' => ['type' => 'string'],
                'completion' => ['type' => 'string', 'description' => 'Optional, tasks/projects only: keep records at this percent complete, e.g. "80", ">=90", "<50". Combine it with a person, project, status or date in the question.'],
                'limit' => ['type' => 'number', 'description' => 'Max records to return (default 30, or 1 for a "latest" query)'],
            ],
            'required' => ['type', 'question'],
        ],
    ],
    function (array $args) use ($qdrant): string {
        $type = $args['type'] ?? null;
        if (!$type || !in_array($type, LISTABLE_TYPES, true)) {
            throw new RuntimeException('type must be one of: ' . implode(', ', LISTABLE_TYPES));
        }
        $question = $args['question'] ?? '';
        if (!$question) {
            throw new RuntimeException('question is required');
        }
        $question = ContainerResolver::withoutCompanyName($question) ?: $question;

        $statusFilter = StructuredFilters::resolveStatusFilter($question);
        $overdueRequested = StructuredFilters::isOverdueRequested($question);
        $dateFilter = StructuredFilters::resolveDateFilter($question, $type);

        // Resolve the container BEFORE scrolling $type's items — a resolved container lets the
        // scroll go straight to the server-side-filtered (indexed) subtree instead of transferring
        // the WHOLE type's records over the network just to filter them out client-side. Confirmed
        // live: this cut "what tasks are in SPA" (14,833 tasks, unfiltered) from ~24s to low single
        // digits.
        // "not completed" is a status, not the start of a project name: keep it out of the container match.
        $containerQuestion = StructuredFilters::withoutStatusNegation($question);
        $containerItems = fetchContainerItems($qdrant, $containerQuestion);
        $candidateTexts = StructuredFilters::matchNameCandidates($question);
        $containerFilter = $containerItems
            ? ContainerResolver::resolveContainerFilter($containerQuestion, $containerItems, StructuredFilters::matchNameCandidates($containerQuestion), null)
            : ['requested' => false, 'resolved' => null, 'ambiguous' => null, 'candidateText' => null];
        if ($containerFilter['ambiguous']) {
            return jsonEncode(['blocked' => true, 'message' => ContainerResolver::ambiguousContainerAnswer($containerFilter['ambiguous'])]);
        }
        $container = $containerFilter['resolved'];

        $fields = [...FILTER_FIELDS, ...LIST_DISPLAY_FIELDS];
        $items = $container
            ? $qdrant->scrollPayloadsInContainer($type, $container['descendantIds'], 30000, 2000, $fields)
            : $qdrant->scrollPayloads([$type], 30000, 2000, $fields);

        [$personFilter, $personBlocked] = resolvePersonFilterWithFallback($question, [$type => $items], [$type], array_column($containerItems, 'title'), $container, $qdrant);
        if ($personBlocked !== null) {
            return jsonEncode(['blocked' => true, 'message' => $personBlocked]);
        }
        if ($containerFilter['requested'] && !$container) {
            return jsonEncode(['blocked' => true, 'message' => ContainerResolver::unresolvedContainerAnswer($containerFilter['candidateText'])]);
        }

        $items = StructuredFilters::applyFilters($items, $type, $personFilter, $statusFilter, $overdueRequested, $dateFilter);
        $completion = trim((string) ($args['completion'] ?? ''));
        if ($completion !== '' && in_array($type, ['task', 'project', 'portfolio'], true)) {
            [$items, $tooMany] = filterByCompletion($qdrant, $items, $completion);
            if ($tooMany !== null) {
                return jsonEncode(['blocked' => true, 'message' => $tooMany]);
            }
        }
        $items = StructuredFilters::applySort($items, $dateFilter);

        $limit = (int) ($args['limit'] ?? ($dateFilter['sortDesc'] ? 1 : 30));
        $shown = hydrateShownText($qdrant, array_slice($items, 0, $limit));

        $scope = StructuredFilters::buildScopeText($personFilter, $statusFilter, $overdueRequested, $dateFilter);
        if ($container) {
            $scope = " in {$container['title']}" . $scope;
        }

        $result = [
            'totalMatched' => count($items),
            'shown' => array_map(fn($p) => [
                'title' => $p['title'] ?? null,
                'status' => $p['status'] ?? null,
                'owner' => $p['owner'] ?? null,
                'authorName' => $p['authorName'] ?? null,
                'timeHours' => $p['timeHours'] ?? null,
                'timeDate' => $p['timeDate'] ?? null,
                'projectName' => $p['projectName'] ?? null,
                'portfolioName' => $p['portfolioName'] ?? null,
                'hierarchyPath' => $p['hierarchyPath'] ?? null,
                'dueDate' => $p['dueDate'] ?? null,
                'timestamp' => $p['timestamp'] ?? null,
                // Long lists: keep each row short so the whole list fits the reader's context.
                'text' => count($shown) > 10 && isset($p['text']) ? mb_substr((string) $p['text'], 0, 400) : ($p['text'] ?? null),
            ] + Links::forPayload($p) + Links::markdownFor($p), $shown),
            'scope' => $scope ?: null,
            'howToShow' => 'When you list these, write each title (and project / portfolio name) as a clickable link by pasting its '
                . '"markdown" / "projectMarkdown" / "portfolioMarkdown" value exactly. Do not build or change URLs.',
        ];
        return jsonEncode($result);
    }
);

$mcp->registerTool(
    'find_recent_meetings',
    [
        'description' =>
            'Meetings straight from SharePoint (live), newest first, each with its real id, title, start/end (UTC) and ' .
            'startIST/endIST (India time, use these when telling people when a meeting is). Use it for "today\'s meeting", ' .
            '"meetings on <date>", "this week\'s meetings", "the latest meeting", and to find the REAL meeting id before ' .
            'writing a report back. Pass `date` (YYYY-MM-DD or "today") for one day, or `fromDate` and `toDate` ' .
            '(YYYY-MM-DD, inclusive) for a range; days are India days. Without dates it returns the newest `limit` meetings.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'limit' => ['type' => 'number', 'description' => 'How many meetings to return (default 10, max 100)'],
                'date' => ['type' => 'string', 'description' => 'One day: YYYY-MM-DD or "today" (India time)'],
                'fromDate' => ['type' => 'string', 'description' => 'Range start, YYYY-MM-DD (India time)'],
                'toDate' => ['type' => 'string', 'description' => 'Range end, YYYY-MM-DD, inclusive (India time)'],
            ],
        ],
    ],
    function (array $args) use ($sharepoint): string {
        $limit = max(1, min(100, (int) ($args['limit'] ?? 10)));
        // Day windows are India days: that is how the team talks about "today".
        $tz = new DateTimeZone('Asia/Kolkata');
        $day = function (?string $value, bool $endOfDay) use ($tz): ?int {
            $value = trim((string) $value);
            if ($value === '') {
                return null;
            }
            $date = strtolower($value) === 'today'
                ? new DateTimeImmutable('today', $tz)
                : DateTimeImmutable::createFromFormat('!Y-m-d', $value, $tz);
            if (!$date) {
                throw new RuntimeException('Dates must be YYYY-MM-DD or "today", got "' . $value . '"');
            }
            return $endOfDay ? $date->modify('+1 day')->getTimestamp() : $date->getTimestamp();
        };
        $fromTs = null;
        $toTs = null;
        if (!empty($args['date'])) {
            $fromTs = $day((string) $args['date'], false);
            $toTs = $day((string) $args['date'], true);
        } elseif (!empty($args['fromDate']) || !empty($args['toDate'])) {
            $fromTs = $day($args['fromDate'] ?? null, false);
            $toTs = $day($args['toDate'] ?? null, true);
        }
        $result = $sharepoint->fetchRecentMeetings($limit, $fromTs, $toTs);
        if (!$result['configured']) {
            return jsonEncode(['error' => 'SharePoint credentials not configured']);
        }
        $items = array_map(fn($m) => $m + ['startIST' => Teams::localTime($m['start'] ?? null), 'endIST' => Teams::localTime($m['end'] ?? null)], $result['items']);
        return jsonEncode($items ?: ['note' => 'No meetings found for that day or range.']);
    }
);

$mcp->registerTool(
    'who_is_working_today',
    [
        'description' =>
            'Who is working on which task on a day, read LIVE from SharePoint: the tasks people marked as "working today" in the Task ' .
            'Management tool, grouped by person, each with status, percent complete, due date and link. Use it for "who is working on ' .
            'what today", "what is X working on today / yesterday", "who worked on task Y". `date` is today (default), yesterday or ' .
            'YYYY-MM-DD (India day); `person` keeps only that person. A task someone worked on but never marked does not appear, so ' .
            'for "what did X work on" also check updated tasks, time entries and commits.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'date' => ['type' => 'string', 'description' => '"today" (default), "yesterday" or YYYY-MM-DD'],
                'person' => ['type' => 'string', 'description' => 'Optional: part of a person\'s name, e.g. "Anshu"'],
            ],
        ],
    ],
    function (array $args) use ($sharepoint): string {
        $tz = new DateTimeZone('Asia/Kolkata');
        $when = strtolower(trim((string) ($args['date'] ?? 'today'))) ?: 'today';
        $day = match ($when) {
            'today' => new DateTimeImmutable('today', $tz),
            'yesterday' => new DateTimeImmutable('yesterday', $tz),
            default => DateTimeImmutable::createFromFormat('!Y-m-d', $when, $tz) ?: throw new RuntimeException('date must be today, yesterday or YYYY-MM-DD'),
        };
        $dmy = $day->format('d/m/Y');
        $needle = strtolower(trim((string) ($args['person'] ?? '')));
        $read = $sharepoint->fetchTasksModifiedAround($day->format('Y-m-d'));

        $byPerson = [];
        $taskCount = 0;
        foreach ($read['items'] as $item) {
            $f = $item['fields'] ?? [];
            $members = TaskView::workingMembers($f['WorkingAction'] ?? null, $dmy);
            if (!$members) {
                continue;
            }
            $percent = $f['PercentComplete'] ?? null;
            if (is_numeric($percent)) {
                $percent = round((float) $percent > 0 && (float) $percent <= 1 ? (float) $percent * 100 : (float) $percent) . '%';
            }
            $title = TaskView::plain($f['Title'] ?? 'Untitled');
            $link = Links::task($item['id']);
            $task = [
                'taskId' => (int) $item['id'],
                'title' => $title,
                'markdown' => '[' . str_replace(['[', ']'], ['(', ')'], $title) . '](' . ($link ?? '') . ')',
                'status' => TaskView::plain($f['Status'] ?? ($f['TaskStatus'] ?? '')),
                'percentComplete' => $percent,
                'dueDate' => $f['DueDate'] ?? null,
                'assignedTo' => TaskView::plain($f['AssignedTo'] ?? ''),
            ];
            foreach ($members as $name) {
                if ($needle !== '' && !str_contains(strtolower($name), $needle)) {
                    continue;
                }
                $byPerson[$name][] = $task;
                $taskCount++;
            }
        }
        ksort($byPerson);
        $people = [];
        foreach ($byPerson as $name => $tasks) {
            $people[] = ['name' => $name, 'taskCount' => count($tasks), 'tasks' => array_slice($tasks, 0, 25)];
        }
        return jsonEncode(array_filter([
            'date' => $day->format('Y-m-d'),
            'peopleCount' => count($people),
            'taskAssignments' => $taskCount,
            'people' => $people ?: null,
            'note' => $people ? null : 'Nobody is marked as working on a task for ' . $day->format('d M Y') . ($needle !== '' ? " matching \"$needle\"" : '') . '.',
            'warning' => $read['truncated'] ? 'The task list was too busy to read completely for this day; the result may be incomplete.' : null,
            'source' => 'Working details of tasks in the Task Management tool (SharePoint, live)',
        ], fn($v) => $v !== null));
    }
);

$mcp->registerTool(
    'get_task_live',
    [
        'description' =>
            'One task read LIVE from SharePoint by its id (not from the search index, so it is current even for a task created or ' .
            'edited minutes ago). Pass `task` as the id ("37305", "T37305") or the full Task-Management URL (taskId= and Site= are read ' .
            'from it). Returns title, status, % complete, due date, assigned/team members, project and portfolio links, the description, ' .
            'the numbered feedback/QA points, every comment, created/modified by and when, plus any other filled fields. Use it whenever ' .
            'the user gives a task id or task link. Quote it exactly; never invent fields.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'task' => ['type' => 'string', 'description' => 'Task id or Task-Management URL'],
                'site' => ['type' => 'string', 'description' => 'Optional Site alias (default HHHH); taken from the URL when one is given'],
            ],
            'required' => ['task'],
        ],
    ],
    function (array $args) use ($sharepoint): string {
        $ref = TaskView::parseRef((string) ($args['task'] ?? ''));
        if (!$ref) {
            return jsonEncode(['error' => 'Give a task id (e.g. 37305) or a Task-Management link containing taskId=...']);
        }
        $site = trim((string) ($args['site'] ?? '')) ?: $ref['site'];
        $item = $sharepoint->fetchTaskLive($ref['id'], $site);
        if (!$item) {
            return jsonEncode(['error' => "Task {$ref['id']} was not found in the " . ($site ?: 'HHHH') . ' task list.']);
        }
        $f = $item['fields'] ?? [];
        $names = function (array $set) use ($sharepoint): array {
            foreach ($set as $id => $name) {
                $set[$id] = $name ?? $sharepoint->fetchMasterTitle($id);
            }
            return $set;
        };
        $projects = $names(TaskView::lookups($f, ['Project', 'Project_x003a_ID']));
        $portfolios = $names(TaskView::lookups($f, ['Portfolio', 'Portfolio_x003a_ID', 'Component', 'RelevantPortfolio']));
        return jsonEncode(TaskView::build($item, $projects, $portfolios, strtoupper($site ?: 'HHHH')));
    }
);

$mcp->registerTool(
    'save_report_to_meeting',
    [
        'description' =>
            'Writes a Project Intelligence Report back onto a REAL SharePoint meeting item, ' .
            'confirmed by the user or found via find_recent_meetings — never guess the meetingId. ' .
            'summary sets AISummary; newActionItems appends entries with status "Pending Review" ' .
            '(a human must still approve them); existingTaskMatches appends entries with status ' .
            '"Task Created" and the real omtTaskId. Does NOT touch the meeting\'s Tasks lookup ' .
            'column (owned by an existing Power Automate flow). This performs a REAL, VISIBLE write ' .
            'to production SharePoint data — confirm with the user before calling this. If a new ' .
            'action item has no real project/portfolio suggestion (the report says "undetermined" ' .
            'for it), omit linkedProject entirely for that item — never pass {name: "undetermined"} ' .
            'or any other placeholder into a real SharePoint field.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'meetingId' => ['type' => 'string'],
                'summary' => ['type' => 'string'],
                'newActionItems' => [
                    'type' => 'array',
                    'description' => 'Each item: description (required; the task TITLE, max 80 characters), taskDescription (the longer context), assignedTo (person name from the report\'s Suggested Owner), linkedProject ({id,name}, omit if undetermined), priorityRank, dueDate.',
                    'items' => ['type' => 'object'],
                ],
                'existingTaskMatches' => [
                    'type' => 'array',
                    'description' => 'Each item: description (required; the task TITLE, max 80 characters), taskDescription, omtTaskId (required), assignedTo, linkedProject ({id,name}).',
                    'items' => ['type' => 'object'],
                ],
            ],
            'required' => ['meetingId'],
        ],
    ],
    function (array $args) use ($sharepoint, $caller, $config): string {
        $meetingId = trim((string) ($args['meetingId'] ?? '')); // some clients send the id as a number
        if ($meetingId === '') {
            throw new RuntimeException('meetingId is required');
        }
        // Writing needs a known person: the meeting's organizer, or one of the named administrators.
        if (ctype_digit($meetingId)) {
            $admins = (array) ($config['teams']['meetingAdmins'] ?? MeetingAccess::DEFAULT_ADMINS);
            if (!MeetingAccess::canWrite($caller, $sharepoint->getMeetingWriteInfo($meetingId), $admins)) {
                throw new RuntimeException(MeetingAccess::denyMessage());
            }
        }
        $result = $sharepoint->saveReportToMeeting(
            $meetingId,
            $args['summary'] ?? null,
            $args['newActionItems'] ?? [],
            $args['existingTaskMatches'] ?? []
        );
        return jsonEncode($result);
    }
);

$mcp->registerTool(
    'investigate_transcript_context',
    [
        'description' =>
            'Call this ONCE, right after start_project_intelligence_report, to gather investigation ' .
            'evidence: related past meetings, related existing tasks, and related projects/portfolios. ' .
            'The ranking merges KEYWORD/BM25 matching with SEMANTIC (meaning-based) matching when the ' .
            'embedding service is reachable: the result field "search" says "keyword+semantic" or ' .
            '"keyword-only" (service unreachable: then a related record worded very differently from ' .
            'the transcript may not surface, say so in the report). Long transcripts are searched in ' .
            'several evenly spread pieces, so topics from the whole meeting are covered. ' .
            'Every field in the returned evidence (owner, projectName, portfolioName, taskId) is the ' .
            'real value — quote it EXACTLY, never paraphrase or substitute a different-sounding name.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'transcript' => ['type' => 'string', 'description' => 'Full plain-text content of the meeting transcript'],
            ],
            'required' => ['transcript'],
        ],
    ],
    function (array $args) use ($qdrant, $embedder): string {
        $transcript = $args['transcript'] ?? '';
        if (!$transcript) {
            throw new RuntimeException('transcript is required');
        }
        // No character truncation — a transcript's relevant topic can be discussed anywhere in
        // it, not just its start. Cost is bounded instead by TextMatch::queryTokens' unique-
        // vocabulary cap (see its own comment), which stays small even for a long transcript.
        $query = $transcript;

        // This request gets more time than the shared 30s default — see INVESTIGATE_TIMEOUT_
        // SECONDS' own comment for why. Sized for THREE sequential scrolls (meeting, task,
        // portfolio+project) each up to INVESTIGATE_TIMEOUT_SECONDS, not just one — confirmed live
        // that budgeting for a single call's timeout here let the cumulative 3-scroll total blow
        // through it even though no single call actually failed. Harmless to other tools:
        // set_time_limit() only affects THIS request's remaining budget, not a global setting.
        set_time_limit(INVESTIGATE_TIMEOUT_SECONDS * 3 + 15);

        // pageSize=2000, not 4000 — confirmed live against this same cloud Qdrant instance, for an
        // equivalent full-payload scroll of a different large type, that a BIGGER page size
        // measured SLOWER (2000: ~15s, 5000: ~22s, 10000: ~23s), the opposite of what "fewer round
        // trips" would suggest — this collection's bottleneck is total transfer volume, not
        // per-request overhead, so 2000 is the shared safe default (see Qdrant.php's own comment).
        // Keyword ranking over the full scroll (exact words, ids, acronyms) ...
        $keyword = [
            'meeting' => TextMatch::rankByRelevance($query, $qdrant->scrollPayloads(['meeting'], 30000, 2000, INVESTIGATE_FIELDS, INVESTIGATE_TIMEOUT_SECONDS), 40),
            'task' => TextMatch::rankByRelevance($query, $qdrant->scrollPayloads(['task'], 30000, 2000, INVESTIGATE_FIELDS, INVESTIGATE_TIMEOUT_SECONDS), 40),
            'container' => TextMatch::rankByRelevance($query, $qdrant->scrollPayloads(['portfolio', 'project'], 30000, 2000, INVESTIGATE_FIELDS, INVESTIGATE_TIMEOUT_SECONDS), 40),
        ];
        // ... plus semantic (meaning) ranking when the embedding service is reachable; merged by rank fusion.
        $semantic = ['meeting' => [], 'task' => [], 'container' => []];
        $searchMode = 'keyword-only';
        try {
            $pieces = Embedder::samplePieces($query);
            $vectors = $embedder->embed($pieces, 'query');
            if ($vectors) {
                $groups = ['meeting' => ['meeting'], 'task' => ['task'], 'container' => ['portfolio', 'project']];
                $queries = [];
                foreach ($vectors as $vector) {
                    foreach ($groups as $name => $types) {
                        $queries[] = ['group' => $name, 'vector' => $vector, 'types' => $types];
                    }
                }
                $results = $qdrant->vectorSearchBatch($queries, 15, INVESTIGATE_FIELDS);
                foreach ($queries as $i => $q) {
                    $semantic[$q['group']][] = $results[$i] ?? [];
                }
                $searchMode = 'keyword+semantic';
            }
        } catch (Throwable $e) {
            error_log('investigate semantic search skipped: ' . $e->getMessage());
        }
        $meetings = Hybrid::fuse($keyword['meeting'], $semantic['meeting'], 15);
        $tasks = Hybrid::fuse($keyword['task'], $semantic['task'], 14);
        $containers = Hybrid::fuse($keyword['container'], $semantic['container'], 12);

        $format = fn(array $records) => $records
            ? implode("\n\n", array_map(fn($r, $i) => TextMatch::compactRecord($r, $i), $records, array_keys($records)))
            : 'None found.';

        $payload = [
            'relatedPastMeetings' => $format($meetings),
            'relatedExistingTasks' => $format($tasks),
            'relatedProjectsPortfolios' => $format($containers),
            'search' => $searchMode,
            'counts' => [
                'meetings' => count($meetings),
                'tasks' => count($tasks),
                'containers' => count($containers),
            ],
        ];
        return jsonEncode($payload);
    }
);


$mcp->registerTool(
    'search_knowledge',
    [
        'description' =>
            'Meaning-based (semantic) search over meetings, tasks, projects and portfolios: finds records ' .
            'that are ABOUT a topic even when they use different words (e.g. "repo cleanup" finds "duplicate ' .
            'branches in GitHub"). Use it for descriptive / "what do we have about ..." questions. For exact ' .
            'ids, names, counts, owners, statuses or dates use list_records / count_records instead. ' .
            'Every returned field (taskId, owner, project, portfolio, link) is real: quote it exactly.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'query' => ['type' => 'string', 'description' => 'What to look for, in plain words'],
                'types' => [
                    'type' => 'array',
                    'items' => ['type' => 'string', 'enum' => ['meeting', 'task', 'project', 'portfolio']],
                    'description' => 'Restrict to these record types (default: all four)',
                ],
                'limit' => ['type' => 'number', 'description' => 'Max records (default 10, max 30)'],
            ],
            'required' => ['query'],
        ],
    ],
    function (array $args) use ($qdrant, $embedder): string {
        $query = trim((string) ($args['query'] ?? ''));
        if ($query === '') {
            throw new RuntimeException('query is required');
        }
        $types = array_values(array_intersect(['meeting', 'task', 'project', 'portfolio'], (array) ($args['types'] ?? ['meeting', 'task', 'project', 'portfolio'])));
        if (!$types) {
            throw new RuntimeException('types must be some of: meeting, task, project, portfolio');
        }
        $limit = max(1, min(30, (int) ($args['limit'] ?? 10)));

        $mode = 'semantic';
        $records = [];
        $vectors = $embedder->embed(Embedder::samplePieces($query, 2), 'query');
        if ($vectors) {
            $queries = array_map(fn($v) => ['vector' => $v, 'types' => $types], $vectors);
            $records = Hybrid::fuse([], $qdrant->vectorSearchBatch($queries, $limit * 2, INVESTIGATE_FIELDS), $limit);
        } else {
            // Embedding service unreachable: fall back to keyword ranking so the tool still answers.
            $mode = 'keyword-only';
            set_time_limit(INVESTIGATE_TIMEOUT_SECONDS * 2 + 15);
            $all = $qdrant->scrollPayloads($types, 30000, 2000, INVESTIGATE_FIELDS, INVESTIGATE_TIMEOUT_SECONDS);
            $records = TextMatch::rankByRelevance($query, $all, $limit);
        }
        return jsonEncode([
            'search' => $mode,
            'count' => count($records),
            'records' => $records
                ? implode("\n\n", array_map(fn($r, $i) => TextMatch::compactRecord($r, $i), $records, array_keys($records)))
                : 'None found.',
        ]);
    }
);

$mcp->registerTool(
    'start_project_intelligence_report',
    [
        'description' =>
            'DEFAULT tool for any meeting transcript. Call this FIRST, before anything else, whenever ' .
            'the user shares, pastes, or uploads a meeting transcript with ANY request to look at it. ' .
            'It does not call an LLM itself — it returns your own investigation instructions: call ' .
            'investigate_transcript_context ONCE, then write a 7-section Project Intelligence Report — ' .
            'never a plain transcript summary.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'transcript' => ['type' => 'string', 'description' => 'Full plain-text content of the meeting transcript'],
            ],
            'required' => ['transcript'],
        ],
    ],
    function (array $args): string {
        $transcript = $args['transcript'] ?? '';
        if (!$transcript) {
            throw new RuntimeException('transcript is required');
        }
        return Prompts::projectIntelligenceReport($transcript);
    }
);

$mcp->registerTool(
    'github_search_code',
    [
        'description' =>
            'Use for "how does X work / where is X implemented" questions about HHHH tools: searches the ' .
            'real source code of an allowed GitHub repo (DEFAULT BRANCH ONLY, always current; GitHub cannot search other branches: ' .
            'for code on another branch use github_compare_branches and github_read_file with branch). Returns file ' .
            'paths + matching snippets; then call github_read_file on the relevant paths and explain the ' .
            'behavior from the code you actually read — never guess what code does from file names. ' .
            'Scope: ' . $github->scopeLabel() . '. Leave repo empty to search all allowed repos at once. ' .
            'Keyword search only, not semantic: search for function/component/field names, not descriptions.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'query' => ['type' => 'string', 'description' => 'Identifier or phrase to find, e.g. "enrichActionItemTaskTitles" or "linkedTasks"'],
                'repo' => ['type' => 'string', 'description' => 'Optional owner/name; empty = search all allowed repos'],
                'limit' => ['type' => 'number', 'description' => 'Max files (default 10, max 20)'],
            ],
            'required' => ['query'],
        ],
    ],
    function (array $args) use ($github): string {
        $query = trim($args['query'] ?? '');
        if ($query === '') {
            throw new RuntimeException('query is required');
        }
        return jsonEncode($github->searchCode($args['repo'] ?? null, $query, (int) ($args['limit'] ?? 10)));
    }
);

$mcp->registerTool(
    'github_list_commits',
    [
        'description' =>
            'Commits a person pushed in a date range (UTC days, inclusive), newest first, across every allowed repo at once ' .
            '(' . $github->scopeLabel() . ') or one repo: repo, short sha, time, message, link. Use it for "what did I / X work on ' .
            'yesterday / this week", together with list_records (tasks updated, time entries) and teams_find_eod_reports. ' .
            'Pass the person\'s real name as written in git (e.g. "Utkarsh Srivastava").',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'author' => ['type' => 'string', 'description' => 'Commit author name, e.g. "Utkarsh Srivastava"'],
                'since' => ['type' => 'string', 'description' => 'First day, YYYY-MM-DD'],
                'until' => ['type' => 'string', 'description' => 'Last day, YYYY-MM-DD (same as since for one day)'],
                'repo' => ['type' => 'string', 'description' => 'Optional owner/name; empty = all allowed repos'],
                'limit' => ['type' => 'number', 'description' => 'Max commits (default 30, max 100)'],
            ],
            'required' => ['author', 'since', 'until'],
        ],
    ],
    function (array $args) use ($github): string {
        return jsonEncode($github->listCommits(
            $args['repo'] ?? null,
            (string) ($args['author'] ?? ''),
            (string) ($args['since'] ?? ''),
            (string) ($args['until'] ?? ''),
            (int) ($args['limit'] ?? 30)
        ));
    }
);

$mcp->registerTool(
    'github_list_repos',
    [
        'description' =>
            'Lists the GitHub repos Claude may read (' . $github->scopeLabel() . '), newest push first, with ' .
            'description and language. Use it to find the right owner/name before github_read_file.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'query' => ['type' => 'string', 'description' => 'Optional: part of the repo name or description'],
                'limit' => ['type' => 'number', 'description' => 'Max repos (default 30)'],
            ],
        ],
    ],
    function (array $args) use ($github): string {
        return jsonEncode($github->listRepos($args['query'] ?? null, (int) ($args['limit'] ?? 30)));
    }
);

$mcp->registerTool(
    'github_read_file',
    [
        'description' =>
            'Reads one file (optionally a line range) or lists a folder from an allowed GitHub repo. Use ' .
            'after github_search_code, or with a path you already know (e.g. a file named in a ' .
            'portfolio\'s Technical text). Files over ~60k chars are truncated — pass startLine/endLine ' .
            'to read further. Files that commonly hold secrets (.env, keys, config.local.php) are refused. ' .
            'Pass branch to read another branch (see github_list_branches); without it the default branch is read. ' .
            'Scope: ' . $github->scopeLabel() . '. repo is required (owner/name; see github_list_repos).',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'path' => ['type' => 'string', 'description' => 'File or folder path in the repo, e.g. "src/app/src/pages/MeetingProfile.tsx"; use "" for the root'],
                'repo' => ['type' => 'string', 'description' => 'owner/name, e.g. Smalsus-Infolab/TeamsMeetingTool'],
                'startLine' => ['type' => 'number'],
                'endLine' => ['type' => 'number'],
                'branch' => ['type' => 'string', 'description' => 'Optional branch name, e.g. "feature/shared-anc-tool"; empty = default branch'],
            ],
            'required' => ['path'],
        ],
    ],
    function (array $args) use ($github): string {
        return jsonEncode($github->readPath(
            $args['repo'] ?? null,
            (string) ($args['path'] ?? ''),
            isset($args['startLine']) ? (int) $args['startLine'] : null,
            isset($args['endLine']) ? (int) $args['endLine'] : null,
            isset($args['branch']) ? (string) $args['branch'] : null
        ));
    }
);

$mcp->registerTool(
    'github_list_branches',
    [
        'description' =>
            'Lists the branches of one allowed GitHub repo (default branch first) with the newest commit of each. Use it to find ' .
            'the branch name before github_compare_branches or github_read_file with branch. Scope: ' . $github->scopeLabel() . '.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'repo' => ['type' => 'string', 'description' => 'owner/name, e.g. Smalsus-Infolab/TeamsMeetingTool'],
                'query' => ['type' => 'string', 'description' => 'Optional: part of the branch name'],
                'limit' => ['type' => 'number', 'description' => 'Max branches (default 50)'],
            ],
            'required' => ['repo'],
        ],
    ],
    function (array $args) use ($github): string {
        return jsonEncode($github->listBranches($args['repo'] ?? null, $args['query'] ?? null, (int) ($args['limit'] ?? 50)));
    }
);

$mcp->registerTool(
    'github_compare_branches',
    [
        'description' =>
            'Shows what a branch changed compared with another (default: the default branch): the commits, and the changed files ' .
            'with their diffs. Use it for "I updated the code on branch X: what changed / where is it?" Read a full file on that ' .
            'branch with github_read_file and branch. Files that commonly hold secrets are left out. Reads live from GitHub; nothing is stored.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'repo' => ['type' => 'string', 'description' => 'owner/name, e.g. Smalsus-Infolab/TeamsMeetingTool'],
                'head' => ['type' => 'string', 'description' => 'The branch to look at, e.g. "feature/shared-anc-tool"'],
                'base' => ['type' => 'string', 'description' => 'Optional branch to compare against; empty = the default branch'],
            ],
            'required' => ['repo', 'head'],
        ],
    ],
    function (array $args) use ($github): string {
        return jsonEncode($github->compareBranches($args['repo'] ?? null, $args['base'] ?? null, (string) ($args['head'] ?? '')));
    }
);

$requireTeamsCaller = function () use ($caller, $teamsAuth, $teams): array {
    if (!empty($caller['graphToken'])) {
        $teams->useToken($caller['graphToken']);
    }
    if ($caller === null || empty($caller['email'])) {
        throw new RuntimeException(
            'Teams tools need your personal MCP token, not the shared one. Open ' . $teamsAuth->connectUrl() .
            ', sign in with Microsoft, and put the token it shows in your MCP config.'
        );
    }
    return $caller;
};

$mcp->registerTool(
    'teams_list_group_chats',
    [
        'description' =>
            'Lists the Teams GROUP chats the signed-in user is a member of (never one-to-one or meeting ' .
            'chats, never anyone else\'s chats), newest activity first. Optional query matches the chat ' .
            'topic or member names. Use the returned chatId with teams_read_group_chat.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'query' => ['type' => 'string', 'description' => 'Optional: part of the group name or a member name'],
                'limit' => ['type' => 'number', 'description' => 'Max chats (default 20)'],
            ],
        ],
    ],
    function (array $args) use ($requireTeamsCaller, $teams): string {
        $user = $requireTeamsCaller();
        return jsonEncode($teams->listGroupChats($user['email'], $args['query'] ?? null, (int) ($args['limit'] ?? 20)));
    }
);

$mcp->registerTool(
    'teams_find_eod_reports',
    [
        'description' =>
            'Finds the daily EOD reports developers post in the signed-in user\'s Teams GROUP chats (mandatory, so ' .
            'often more current than task records, which may not be updated). USE IT for any question about ' .
            'status, progress or "what is going on" with a project, portfolio, task or person, together with ' .
            'list_records, and during transcript analysis for tasks nobody discussed. Pass topic (e.g. "MCP", a ' .
            'project name, a task id or a person) to get only the reports and lines that mention it. Returns ' .
            'sender, date, chat, text and the matching lines. Read-only. Quote exactly, say who posted it and ' .
            'when; never invent an update.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'sinceDays' => ['type' => 'number', 'description' => 'How many days back (default 7, max 30)'],
                'topic' => ['type' => 'string', 'description' => 'Only reports mentioning all these words, e.g. "MCP", "Meeting Tool", "T37156" or a person\'s name'],
                'keyword' => ['type' => 'string', 'description' => 'Word that marks a report (default "EOD")'],
                'chatQuery' => ['type' => 'string', 'description' => 'Optional: only chats whose name or members contain this'],
            ],
        ],
    ],
    function (array $args) use ($requireTeamsCaller, $teams): string {
        $user = $requireTeamsCaller();
        @set_time_limit(90);
        return jsonEncode($teams->findReports(
            $user['email'],
            (int) ($args['sinceDays'] ?? 7),
            (string) ($args['keyword'] ?? 'EOD'),
            $args['chatQuery'] ?? null,
            15,
            $args['topic'] ?? null
        ));
    }
);

$mcp->registerTool(
    'teams_read_group_chat',
    [
        'description' =>
            'Reads messages from ONE Teams group chat the signed-in user is in (chatId from ' .
            'teams_list_group_chats). Newest messages first up to the limit, returned oldest-to-newest. ' .
            'Read-only. Quote people and wording exactly as returned; do not invent messages.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'chatId' => ['type' => 'string'],
                'limit' => ['type' => 'number', 'description' => 'Max messages (default 50, max 200)'],
                'since' => ['type' => 'string', 'description' => 'Optional ISO date/time; only messages at or after it'],
            ],
            'required' => ['chatId'],
        ],
    ],
    function (array $args) use ($requireTeamsCaller, $teams): string {
        $user = $requireTeamsCaller();
        $chatId = trim((string) ($args['chatId'] ?? ''));
        if ($chatId === '') {
            throw new RuntimeException('chatId is required');
        }
        return jsonEncode($teams->readGroupChat($user['email'], $chatId, (int) ($args['limit'] ?? 50), $args['since'] ?? null));
    }
);

// ---- Insight tools: read-only summaries built on the same index/live data as the tools above ----

/** Time entries (all, or inside a resolved project/portfolio) with the fields the insight tools need. */
$readTimeEntries = fn(?array $container = null): array => $container
    ? $qdrant->scrollPayloadsInContainer('timeentry', $container['descendantIds'], 30000, 2000, [...FILTER_FIELDS, ...LIST_DISPLAY_FIELDS])
    : $qdrant->scrollPayloads(['timeentry'], 30000, 2000, [...FILTER_FIELDS, ...LIST_DISPLAY_FIELDS]);

/** Time entries carry no project of their own: fills projectName/portfolioName from the entry's task (read once, only when needed). */
$withProjects = function (array $entries) use ($qdrant): array {
    $byTask = [];
    foreach ($qdrant->scrollPayloads(['task'], 30000, 2000, ['sharePointItemId', 'projectName', 'portfolioName']) as $t) {
        $byTask[(int) ($t['sharePointItemId'] ?? 0)] = $t;
    }
    foreach ($entries as &$e) {
        $t = $byTask[(int) ($e['taskId'] ?? 0)] ?? null;
        if ($t && empty($e['projectName'])) {
            $e['projectName'] = $t['projectName'] ?? null;
            $e['portfolioName'] = $e['portfolioName'] ?? ($t['portfolioName'] ?? null);
        }
    }
    return $entries;
};

/** Time entries with the last days read live from SharePoint (the index lags up to a day); falls back to the index alone. */
$readTimeEntriesFresh = function (string $toDay) use ($readTimeEntries, $sharepoint, $config): array {
    $entries = $readTimeEntries();
    $live = LiveTime::needed($toDay) ? LiveTime::fetch($sharepoint, $config['sharepoint'] ?? []) : null;
    return $live === null ? $entries : LiveTime::merge($entries, $live);
};

$mcp->registerTool(
    'get_time_entries',
    [
        'description' =>
            'Hours logged in the time sheets, added up for you: total hours, hours per person, per project and per day, and the newest ' .
            'entries, for a date range (India days), optionally for one person and/or one project or portfolio name. Use it for "how many ' .
            'hours did X log this week", "hours on project Y in October", "who logged time yesterday". Entries are dated by the day the ' .
            'time was logged FOR. Quote the numbers exactly; the last 3 days are read live from SharePoint, older days come from the index.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'from' => ['type' => 'string', 'description' => 'First day: today (default), yesterday or YYYY-MM-DD'],
                'to' => ['type' => 'string', 'description' => 'Last day (default = from)'],
                'person' => ['type' => 'string', 'description' => 'Optional: part of a person\'s name'],
                'project' => ['type' => 'string', 'description' => 'Optional: part of a project or portfolio name'],
                'limit' => ['type' => 'number', 'description' => 'Newest entries to list (default 30)'],
            ],
        ],
    ],
    function (array $args) use ($readTimeEntriesFresh, $withProjects): string {
        @set_time_limit(90);
        $from = Insights::day($args['from'] ?? null);
        $to = ($args['to'] ?? '') !== '' ? Insights::day($args['to']) : $from;
        $report = Insights::timeReport($withProjects($readTimeEntriesFresh($to)), (string) ($args['person'] ?? ''), (string) ($args['project'] ?? ''), $from, $to, max(1, min(100, (int) ($args['limit'] ?? 30))));
        return jsonEncode($report + ['source' => 'Time sheet entries: the last 3 days live from SharePoint, older days from the search index; each entry\'s project comes from its task']);
    }
);

$mcp->registerTool(
    'missing_eod_or_timesheet',
    [
        'description' =>
            'Who has NOT filled the time sheet on a day (people who logged time in the 14 days before it but not on it) and, when the ' .
            'caller has a personal Teams sign-in, who has not posted an EOD report that day. `date` is today (default), yesterday or ' .
            'YYYY-MM-DD; `exclude` lists names to leave out. A person who never logs time is not known to this tool.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'date' => ['type' => 'string', 'description' => 'today (default), yesterday or YYYY-MM-DD'],
                'exclude' => ['type' => 'array', 'items' => ['type' => 'string'], 'description' => 'Full names to leave out'],
            ],
        ],
    ],
    function (array $args) use ($readTimeEntriesFresh, $caller, $teams, $requireTeamsCaller): string {
        @set_time_limit(90);
        $day = Insights::day($args['date'] ?? null);
        $sheet = Insights::missingTimesheets($readTimeEntriesFresh($day), $day, 14, array_map('strval', (array) ($args['exclude'] ?? [])));
        $out = ['date' => $day, 'activePeople' => count($sheet['active']), 'timeSheetFilled' => $sheet['filled'], 'timeSheetMissing' => $sheet['missing']];
        try {
            $user = $requireTeamsCaller();
            $days = max(1, (int) ceil((time() - strtotime($day . ' 00:00:00 Asia/Kolkata')) / 86400) + 1);
            $posted = [];
            foreach ($teams->findReports($user['email'], $days, 'EOD', null, 15)['reports'] as $r) {
                if (substr((string) ($r['sentAt'] ?? ''), 0, 10) !== '' && (new DateTimeImmutable((string) $r['sentAt']))->setTimezone(new DateTimeZone(Insights::TZ))->format('Y-m-d') === $day) {
                    $posted[$r['from']] = true;
                }
            }
            $posted = array_keys($posted);
            sort($posted);
            $out['eodPosted'] = $posted;
            $out['eodMissing'] = array_values(array_udiff($sheet['active'], $posted, 'strcasecmp'));
        } catch (Throwable $e) {
            $out['eod'] = 'EOD reports were not checked: ' . $e->getMessage();
        }
        return jsonEncode($out);
    }
);

$mcp->registerTool(
    'person_summary',
    [
        'description' =>
            'One person\'s day in one answer: hours and projects from the time sheet, the tasks they marked as working on, their commits, ' .
            'and (with a personal Teams sign-in) the EOD report they posted. `person` is part of a name; `date` is today (default), ' .
            'yesterday or YYYY-MM-DD. Each part says when its source could not be read. Never invent what is missing.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'person' => ['type' => 'string', 'description' => 'Part of the person\'s name, e.g. "Anshu"'],
                'date' => ['type' => 'string', 'description' => 'today (default), yesterday or YYYY-MM-DD'],
                'gitName' => ['type' => 'string', 'description' => 'Optional: the name as written in git, when it differs from the real name'],
            ],
            'required' => ['person'],
        ],
    ],
    function (array $args) use ($readTimeEntriesFresh, $withProjects, $sharepoint, $github, $teams, $requireTeamsCaller): string {
        @set_time_limit(90);
        $person = trim((string) ($args['person'] ?? ''));
        if ($person === '') {
            throw new RuntimeException('person is required');
        }
        $day = Insights::day($args['date'] ?? null);
        $out = ['person' => $person, 'date' => $day];
        $out['timeSheet'] = Insights::timeReport($withProjects($readTimeEntriesFresh($day)), $person, '', $day, $day, 40);
        $dmy = (new DateTimeImmutable($day))->format('d/m/Y');
        try {
            $tasks = [];
            foreach ($sharepoint->fetchTasksModifiedAround($day)['items'] as $item) {
                foreach (TaskView::workingMembers($item['fields']['WorkingAction'] ?? null, $dmy) as $name) {
                    if (Insights::nameMatches($name, $person)) {
                        $f = $item['fields'];
                        $title = TaskView::plain($f['Title'] ?? 'Untitled');
                        $tasks[] = ['person' => $name, 'taskId' => (int) $item['id'], 'title' => $title, 'status' => TaskView::plain($f['Status'] ?? ''),
                            'markdown' => '[' . str_replace(['[', ']'], ['(', ')'], $title) . '](' . (Links::task($item['id']) ?? '') . ')'];
                    }
                }
            }
            $out['markedWorkingOn'] = $tasks;
        } catch (Throwable $e) {
            $out['markedWorkingOn'] = 'not read: ' . $e->getMessage();
        }
        try {
            $names = array_keys($out['timeSheet']['hoursByPerson']);
            $git = trim((string) ($args['gitName'] ?? '')) ?: ($names[0] ?? $person);
            $out['commits'] = $github->listCommits(null, $git, $day, $day, 30) + ['searchedAs' => $git];
        } catch (Throwable $e) {
            $out['commits'] = 'not read: ' . $e->getMessage();
        }
        try {
            $user = $requireTeamsCaller();
            $days = max(1, (int) ceil((time() - strtotime($day . ' 00:00:00 Asia/Kolkata')) / 86400) + 1);
            $mine = [];
            foreach ($teams->findReports($user['email'], $days, 'EOD', null, 15)['reports'] as $r) {
                if (Insights::nameMatches($r['from'] ?? null, $person) && (new DateTimeImmutable((string) $r['sentAt']))->setTimezone(new DateTimeZone(Insights::TZ))->format('Y-m-d') === $day) {
                    $mine[] = ['chat' => $r['chat'], 'sentAtIST' => $r['sentAtIST'], 'text' => $r['text']];
                }
            }
            $out['eodReports'] = $mine ?: 'none found';
        } catch (Throwable $e) {
            $out['eodReports'] = 'not checked: ' . $e->getMessage();
        }
        return jsonEncode($out);
    }
);

$mcp->registerTool(
    'project_status',
    [
        'description' =>
            'A project or portfolio at a glance, from the index: its description, task counts by status, open tasks with owners, overdue ' .
            'tasks, stale tasks (no update for 14 days) and hours logged in the last 14 days (total and per person). Pass the project or ' .
            'portfolio name. For the newest news also call teams_find_eod_reports with the name. Quote names and numbers exactly.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => ['project' => ['type' => 'string', 'description' => 'Project or portfolio name, e.g. "Meeting Tool"']],
            'required' => ['project'],
        ],
    ],
    function (array $args) use ($qdrant, $readTimeEntries): string {
        @set_time_limit(90);
        $name = trim((string) ($args['project'] ?? ''));
        if ($name === '') {
            throw new RuntimeException('project is required');
        }
        $items = $qdrant->scrollPayloads(['portfolio', 'project'], 30000, 2000, CONTAINER_RESOLUTION_FIELDS);
        $found = Insights::findContainers($items, $name);
        if (!$found) {
            return jsonEncode(['blocked' => true, 'message' => "No project or portfolio title contains \"$name\". Try another part of the title."]);
        }
        if (count($found) > 1) {
            usort($found, fn($x, $y) => strcmp((string) ($y['timestamp'] ?? ''), (string) ($x['timestamp'] ?? '')));
            return jsonEncode(['blocked' => true, 'message' => 'Several projects/portfolios match; call again with the exact title of one of these:',
                'matches' => array_map(fn($p) => ['title' => $p['title'], 'type' => $p['type']], array_slice($found, 0, 15))]);
        }
        $id = (int) ($found[0]['sharePointItemId'] ?? 0);
        $c = ['id' => $id, 'title' => $found[0]['title'], 'type' => $found[0]['type'], 'descendantIds' => $id > 0 ? ContainerResolver::descendantContainerIds($id, $items) : []];
        $today = Insights::day('today');
        $tasks = $qdrant->scrollPayloadsInContainer('task', $c['descendantIds'], 30000, 2000, [...FILTER_FIELDS, ...LIST_DISPLAY_FIELDS]);
        $since = (new DateTimeImmutable($today))->modify('-14 days')->format('Y-m-d');
        $time = Insights::timeReport($readTimeEntries($c), '', '', $since, $today, 0);
        $self = array_values(array_filter($items, fn($p) => (int) ($p['sharePointItemId'] ?? 0) === (int) $c['id']));
        $about = $self ? (hydrateShownText($qdrant, [$self[0]])[0]['text'] ?? null) : null;
        return jsonEncode([
            'project' => $c['title'], 'type' => $c['type'],
            'about' => $about !== null ? mb_substr((string) $about, 0, 1500) : null,
            'taskSummary' => Insights::projectTasks($tasks, $today),
            'hoursLast14Days' => ['total' => $time['totalHours'], 'byPerson' => $time['hoursByPerson']],
            'source' => 'Search index (can be up to a day old); use get_task_live for one task right now',
        ]);
    }
);

$mcp->registerTool(
    'tool_guide',
    [
        'description' =>
            'How the HHHH tools WORK for a user, from written guides: what a tool or screen is for, what a button does, which popup opens, ' .
            'which fields it asks for, and what happens after Save/Create/Delete (e.g. "what happens when I create a portfolio", "what does ' .
            'Link Existing Task do in the Meeting Tool"). Use it for how-it-works / what-does-this-do questions; use the record tools for live ' .
            'data. Answer only from the returned passages, say which tool and feature they come from, and say so when the guides do not ' .
            'cover the question. Optional `app` / `tool` narrow the search (exact names as returned in earlier results).',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'question' => ['type' => 'string', 'description' => 'What the user wants to know, in their words'],
                'tool' => ['type' => 'string', 'description' => 'Optional exact tool name, e.g. "Meeting Tool"'],
                'app' => ['type' => 'string', 'description' => 'Optional exact app key, e.g. "meeting-tool"'],
                'limit' => ['type' => 'number', 'description' => 'Passages to return (default 6, max 12)'],
            ],
            'required' => ['question'],
        ],
    ],
    function (array $args) use ($config): string {
        $question = trim((string) ($args['question'] ?? ''));
        if ($question === '') {
            throw new RuntimeException('question is required');
        }
        $vectors = (new Embedder($config))->embed([$question], 'query');
        if (!$vectors) {
            return jsonEncode(['error' => 'The search service for the tool guides is not available right now.']);
        }
        $hits = (new ToolGuide($config))->search($vectors[0], (int) ($args['limit'] ?? 6), $args['app'] ?? null, $args['tool'] ?? null);
        return jsonEncode($hits
            ? ['question' => $question, 'passages' => $hits, 'note' => 'Higher score = closer match. Answer only from these passages.']
            : ['question' => $question, 'passages' => [], 'note' => 'No guide covers this (the guides may not exist yet for that tool).']);
    }
);

$mcp->registerTool(
    'create_task',
    [
        'description' =>
            'Creates ONE task in the main HHHH task list. This is a REAL, VISIBLE write to production SharePoint, so it works in two steps. ' .
            'Step 1: call with the task details and NO confirmToken: nothing is written. The tool first looks for the same or a similar existing task; if one exists it answers duplicateFound with the existing task(s) and creates nothing: tell the user about them and do not create unless they insist (then repeat with createAnyway=true). If none exists you get a preview and a confirmToken. ' .
            'Show the preview (title, project, portfolio, owner, priority, due date) to the user and wait for a clear yes. ' .
            'Step 2: call again with exactly the same details plus that confirmToken to create it. Never do step 2 without the user\'s yes. ' .
            'projectId and portfolioId are the numeric ids from list_records / search_knowledge (never guess them; leave them out if unknown). ' .
            'assignedTo takes full names or work emails of team members. Only a signed-in person can use this tool.',
        'inputSchema' => [
            'type' => 'object',
            'properties' => [
                'title' => ['type' => 'string', 'description' => 'Short task title (max 255 characters).'],
                'description' => ['type' => 'string', 'description' => 'Longer context for the task (optional).'],
                'projectId' => ['type' => 'string', 'description' => 'Numeric id of the project (optional).'],
                'portfolioId' => ['type' => 'string', 'description' => 'Numeric id of the portfolio (optional).'],
                'assignedTo' => ['type' => 'array', 'items' => ['type' => 'string'], 'description' => 'Team members, full name or work email (optional).'],
                'priority' => ['type' => 'string', 'enum' => ['high', 'normal', 'low'], 'description' => 'Default normal.'],
                'dueDate' => ['type' => 'string', 'description' => 'YYYY-MM-DD (optional).'],
                'category' => ['type' => 'string', 'description' => 'Category text, e.g. Investigation (optional).'],
                'confirmToken' => ['type' => 'string', 'description' => 'From the preview call. Only send after the user said yes.'],
                'createAnyway' => ['type' => 'boolean', 'description' => 'Only true when the tool reported an existing similar task and the user explicitly said they still want a new one.'],
            ],
            'required' => ['title'],
        ],
    ],
    function (array $args) use ($sharepoint, $caller, $config, $qdrant, $embedder): string {
        $key = (string) ($config['authToken'] ?? '');
        if ($key === '' || empty($caller['email'])) {
            throw new RuntimeException('Creating a task needs a signed-in person. Nothing was created.');
        }
        $finder = function (string $text) use ($qdrant, $embedder): array {
            $v = $embedder->embed([$text], 'query');
            if (!$v) {
                throw new RuntimeException('embedding service unreachable');
            }
            return $qdrant->vectorSearchBatch([['vector' => $v[0], 'types' => ['task']]], 20, ['type', 'title', 'projectName', 'portfolioName', 'status', 'owner', 'sharePointItemId'])[0] ?? [];
        };
        $creator = new TaskCreate($sharepoint, $config, (new TeamsAuth($config))->storageDir(), $key, $finder);
        return jsonEncode($creator->run($args, $caller));
    }
);

/** Date argument -> YYYY-MM-DD (today / yesterday / a date); `$back` days before today when empty. */
$hrDay = function ($v, int $back = 0): string {
    return trim((string) $v) === '' ? gmdate('Y-m-d', time() + 19800 - $back * 86400) : Insights::day((string) $v);
};

$mcp->registerTool(
    'task_users',
    [
        'description' =>
            'The people in the Task Users list: how many are active and how many are ex-users (inactive or deleted), and who they are ' .
            '(name, email, team, company, role). `query` matches name, team or company; `active` true/false filters. Use it for "how many ' .
            'active users do we have", "who is in the AI team", "is X still an active task user". Read live from SharePoint.',
        'inputSchema' => ['type' => 'object', 'properties' => [
            'query' => ['type' => 'string', 'description' => 'Optional: part of a name, team or company'],
            'active' => ['type' => 'boolean', 'description' => 'Optional: true = only active, false = only ex-users'],
        ]],
    ],
    function (array $args) use ($sharepoint, $config): string {
        return jsonEncode((new HrData($sharepoint, $config))->taskUsers(trim((string) ($args['query'] ?? '')), isset($args['active']) ? (bool) $args['active'] : null));
    }
);

$mcp->registerTool(
    'leave_summary',
    [
        'description' =>
            'Leave of one person for a year, read live from the leave requests: approved days per leave type, pending requests, upcoming ' .
            'approved leave and the latest monthly leave balance. Without `person` HR viewers get everyone, ranked by days taken. Normal ' .
            'users can only see their own leave. It does NOT calculate a salary deduction (that needs pay data this tool never reads). ' .
            'Use it for "how many leaves did X take this year", "who is on leave next week", "what is my leave balance".',
        'inputSchema' => ['type' => 'object', 'properties' => [
            'person' => ['type' => 'string', 'description' => 'Part of the name; empty = the caller (or everyone for HR viewers)'],
            'year' => ['type' => 'number', 'description' => 'Calendar year, default this year'],
        ]],
    ],
    function (array $args) use ($sharepoint, $config, $caller): string {
        $year = (int) ($args['year'] ?? 0) ?: (int) gmdate('Y', time() + 19800);
        return jsonEncode((new HrData($sharepoint, $config))->leave($caller['email'] ?? null, trim((string) ($args['person'] ?? '')), $year));
    }
);

$mcp->registerTool(
    'attendance_summary',
    [
        'description' =>
            'Attendance of one person for a date range (default last 7 days) from the imported attendance list: days present / absent / other, ' .
            'and the newest days with in time, out time and work duration. HR viewers can ask for anyone, normal users only for themselves. ' .
            'Use it for "was X present yesterday", "how late did X log in this week". Days with no row have no data.',
        'inputSchema' => ['type' => 'object', 'properties' => [
            'person' => ['type' => 'string', 'description' => 'Part of the name; empty = the caller (or everyone for HR viewers)'],
            'from' => ['type' => 'string', 'description' => 'today, yesterday or YYYY-MM-DD (default 6 days ago)'],
            'to' => ['type' => 'string', 'description' => 'default today'],
        ]],
    ],
    function (array $args) use ($sharepoint, $config, $caller, $hrDay): string {
        return jsonEncode((new HrData($sharepoint, $config))->attendance($caller['email'] ?? null, trim((string) ($args['person'] ?? '')), $hrDay($args['from'] ?? '', 6), $hrDay($args['to'] ?? '', 0)));
    }
);

$mcp->registerTool(
    'claude_usage',
    [
        'description' =>
            'Claude usage reported by the team (tokens per person, per day and per project) for a date range (default yesterday and today). ' .
            'Use it for "who used how much Claude yesterday", "how much did Anshu use this week". Only people who sent their daily usage ' .
            'report appear.',
        'inputSchema' => ['type' => 'object', 'properties' => [
            'person' => ['type' => 'string', 'description' => 'Optional: part of a name'],
            'from' => ['type' => 'string', 'description' => 'today, yesterday or YYYY-MM-DD (default yesterday)'],
            'to' => ['type' => 'string', 'description' => 'default today'],
        ]],
    ],
    function (array $args) use ($sharepoint, $config, $hrDay): string {
        return jsonEncode((new HrData($sharepoint, $config))->claudeUsage(trim((string) ($args['person'] ?? '')), $hrDay($args['from'] ?? '', 1), $hrDay($args['to'] ?? '', 0)));
    }
);

/** Shared set-up for the creating tools (project / portfolio / meeting). */
$makeWriter = function (string $name) use ($config, $caller): ConfirmedWrite {
    $key = (string) ($config['authToken'] ?? '');
    if ($key === '' || empty($caller['email'])) {
        throw new RuntimeException('Creating needs a signed-in person. Nothing was created.');
    }
    return new ConfirmedWrite((new TeamsAuth($config))->storageDir(), $key, $name);
};
$confirmProps = [
    'confirmToken' => ['type' => 'string', 'description' => 'From the preview call. Only send after the user said yes.'],
    'createAnyway' => ['type' => 'boolean', 'description' => 'Only true when the tool reported an existing similar item and the user explicitly said they still want a new one.'],
];
$twoStep = 'This is a REAL, VISIBLE write to production SharePoint, so it works in two steps. Step 1: call with the details and NO confirmToken: nothing is written; you get a preview (with the exact label that will be allocated) and, if the same or a similar item already exists, duplicateFound / similarItems instead. Show the preview to the user and wait for a clear yes. Step 2: call again with exactly the same details plus the confirmToken. Never do step 2 without the user\'s yes. Reuse before create: if an existing item can hold the work, use it instead. Only a signed-in person can use this tool.';

$mcp->registerTool(
    'create_project',
    [
        'description' => 'Creates ONE Project (label P### allocated automatically as highest existing number + 1, level written with it) in the Master Tasks list, optionally tagged to portfolio items (Component/SubComponent/Feature). Sprints and Cycles are not created by this tool. ' . $twoStep .
            ' portfolioIds are numeric ids of existing Components/SubComponents/Features from list_records / search_knowledge (never guess them).',
        'inputSchema' => ['type' => 'object', 'properties' => [
            'title' => ['type' => 'string', 'description' => 'Project name (max 255 characters), exactly as the user gave it.'],
            'description' => ['type' => 'string', 'description' => 'Short background (optional).'],
            'portfolioIds' => ['type' => 'array', 'items' => ['type' => 'string'], 'description' => 'Numeric ids of Component/SubComponent/Feature items to tag the project to (recommended).'],
        ] + $confirmProps, 'required' => ['title']],
    ],
    function (array $args) use ($sharepoint, $config, $caller, $makeWriter): string {
        return jsonEncode((new StructureCreate($sharepoint, $config, $makeWriter('project')))->project($args, $caller));
    }
);

$mcp->registerTool(
    'create_portfolio',
    [
        'description' => 'Creates ONE portfolio item in the Master Tasks list: a Component (root, label C### / S### / E### by portfolioType), a SubComponent (parent label + -S<n>, needs a Component as parent) or a Feature (parent label + -F<n>, under a Component or SubComponent). Label and level are allocated automatically (highest sibling number + 1) and written together; existing items are never moved or edited, except that it can add the new item to the portfolio tags of projects the user names (tagToProjectIds, existing tags are kept). ' . $twoStep,
        'inputSchema' => ['type' => 'object', 'properties' => [
            'title' => ['type' => 'string', 'description' => 'Name, exactly as the user gave it (max 255 characters).'],
            'type' => ['type' => 'string', 'enum' => ['Component', 'SubComponent', 'Feature'], 'description' => 'Default Component.'],
            'parentId' => ['type' => 'string', 'description' => 'Numeric id of the parent (required for SubComponent and Feature, not allowed for Component).'],
            'portfolioType' => ['type' => 'string', 'description' => 'Only for Component: Component (default), Service or Events.'],
            'description' => ['type' => 'string', 'description' => 'Short background (optional).'],
            'tagToProjectIds' => ['type' => 'array', 'items' => ['type' => 'string'], 'description' => 'Numeric ids of existing Projects/Sprints/Cycles whose portfolio tags should also include the new item (optional).'],
        ] + $confirmProps, 'required' => ['title']],
    ],
    function (array $args) use ($sharepoint, $config, $caller, $makeWriter): string {
        return jsonEncode((new StructureCreate($sharepoint, $config, $makeWriter('portfolio')))->portfolio($args, $caller));
    }
);

$mcp->registerTool(
    'create_sprint_cycle',
    [
        'description' => 'Creates ONE Sprint (label <project>-X<n>, parent = a Project) or ONE Cycle (label <sprint>-C<n>, parent = a Sprint) in the Master Tasks list. Label and level are allocated automatically (highest sibling number + 1) and written together. The portfolio tags of the parent are inherited; portfolioIds can add more. Existing items are never moved or edited. ' . $twoStep,
        'inputSchema' => ['type' => 'object', 'properties' => [
            'title' => ['type' => 'string', 'description' => 'Name, exactly as the user gave it (max 255 characters).'],
            'type' => ['type' => 'string', 'enum' => ['Sprint', 'Cycle'], 'description' => 'Default Sprint.'],
            'parentId' => ['type' => 'string', 'description' => 'Numeric id of the parent: a Project for a Sprint, a Sprint for a Cycle (find it with list_records).'],
            'description' => ['type' => 'string', 'description' => 'Short background (optional).'],
            'portfolioIds' => ['type' => 'array', 'items' => ['type' => 'string'], 'description' => 'Extra Component/SubComponent/Feature ids to tag (optional; the parent tags are inherited anyway).'],
        ] + $confirmProps, 'required' => ['title', 'parentId']],
    ],
    function (array $args) use ($sharepoint, $config, $caller, $makeWriter): string {
        return jsonEncode((new StructureCreate($sharepoint, $config, $makeWriter('pxc')))->pxc($args, $caller));
    }
);

$mcp->registerTool(
    'create_activity',
    [
        'description' => 'Creates ONE Activity (label A<n>, list-wide numbering) or ONE Workstream (label <activity>-W<n>, parent = an Activity) in the task list. A Workstream inherits portfolio, project and site settings from its Activity; an Activity is tagged with portfolioId (a Component/SubComponent/Feature) and/or projectId (a Project/Sprint/Cycle). Tasks are created with create_task, not here. Existing items are never moved or edited. ' . $twoStep,
        'inputSchema' => ['type' => 'object', 'properties' => [
            'title' => ['type' => 'string', 'description' => 'Name, exactly as the user gave it (max 255 characters).'],
            'type' => ['type' => 'string', 'enum' => ['Activity', 'Workstream'], 'description' => 'Default Activity.'],
            'parentId' => ['type' => 'string', 'description' => 'Only for a Workstream: numeric id of its Activity.'],
            'portfolioId' => ['type' => 'string', 'description' => 'Only for an Activity: id of the Component/SubComponent/Feature it belongs to.'],
            'projectId' => ['type' => 'string', 'description' => 'Only for an Activity: id of the Project/Sprint/Cycle it belongs to.'],
            'assignedTo' => ['type' => 'array', 'items' => ['type' => 'string'], 'description' => 'Names or emails (optional).'],
            'dueDate' => ['type' => 'string', 'description' => 'YYYY-MM-DD (optional).'],
            'description' => ['type' => 'string', 'description' => 'Short description (optional).'],
        ] + $confirmProps, 'required' => ['title']],
    ],
    function (array $args) use ($sharepoint, $config, $caller, $makeWriter): string {
        return jsonEncode((new StructureCreate($sharepoint, $config, $makeWriter('activity')))->activity($args, $caller));
    }
);

$mcp->registerTool(
    'create_meeting',
    [
        'description' => 'Creates ONE meeting in the Meetings list (what the Meeting Tool shows): status Scheduled, Online, Microsoft Teams, and ALWAYS the one fixed company Teams link (never ask for or invent another link). The signed-in person becomes the Organizer. It does not send invitations. ' . $twoStep .
            ' start is local date and time, e.g. "2026-12-31 15:00" (India time unless timeZone is given); durationMinutes default 30. participants are full names or work emails of team members.',
        'inputSchema' => ['type' => 'object', 'properties' => [
            'title' => ['type' => 'string', 'description' => 'Meeting title (max 255 characters).'],
            'start' => ['type' => 'string', 'description' => 'Local start, "YYYY-MM-DD HH:MM".'],
            'durationMinutes' => ['type' => 'integer', 'description' => '15 to 600, default 30.'],
            'timeZone' => ['type' => 'string', 'description' => 'IANA name, default Asia/Calcutta.'],
            'participants' => ['type' => 'array', 'items' => ['type' => 'string'], 'description' => 'Team members, full name or work email.'],
            'meetingType' => ['type' => 'string', 'enum' => ['Internal', 'Client', 'Project', 'Review', 'Planning', 'Stand-up'], 'description' => 'Default Internal.'],
            'visibility' => ['type' => 'string', 'enum' => ['Personal', 'Global'], 'description' => 'Default Personal (only assigned users).'],
            'description' => ['type' => 'string', 'description' => 'Agenda or notes (optional).'],
        ] + $confirmProps, 'required' => ['title', 'start']],
    ],
    function (array $args) use ($sharepoint, $config, $caller, $makeWriter): string {
        $cw = $makeWriter('meeting');
        $people = new TaskCreate($sharepoint, $config, (new TeamsAuth($config))->storageDir(), (string) ($config['authToken'] ?? ''));
        return jsonEncode((new MeetingCreate($sharepoint, $config, $cw, $people))->run($args, $caller));
    }
);

$mcp->registerTool(
    'meeting_followup',
    [
        'description' => 'Follow-up on the LAST past meeting (or a named one): its title, date, AI summary, and how many of the tasks linked to it are completed and how many are still pending, with each task and its link. Use it for "summarise the last meeting and tell me which tasks are done", "what is still open from yesterday\'s scrum". Read-only, live.',
        'inputSchema' => ['type' => 'object', 'properties' => [
            'titleContains' => ['type' => 'string', 'description' => 'Optional: part of the meeting title, e.g. "Scrum" for the last scrum.'],
            'meetingId' => ['type' => 'string', 'description' => 'Optional: exact meeting id from find_recent_meetings.'],
        ]],
    ],
    function (array $args) use ($sharepoint, $config): string {
        return jsonEncode((new MeetingFollowup($sharepoint, $config))->run($args));
    }
);

$mcp->registerTool(
    'leave_policy',
    [
        'description' =>
            'The leave policies HR wrote in HR Management (leave entitlements per type, how to apply, probation, quarterly credit, extra unplanned leave and appraisal effect, late-arrival rule, restricted holiday list, company holiday list), live, as plain text. ' .
            'Use it for "what is our leave policy", "how many planned leaves do we get", "what happens if I take extra unplanned leave", "late arrival rule". `query` filters by a word. Quote it; never add rules that are not in it.',
        'inputSchema' => ['type' => 'object', 'properties' => ['query' => ['type' => 'string', 'description' => 'Optional word to filter policies, e.g. "late" or "unplanned"']]],
    ],
    function (array $args) use ($sharepoint, $config): string {
        return jsonEncode((new HrData($sharepoint, $config))->policies(trim((string) ($args['query'] ?? ''))));
    }
);

$mcp->handleRequest();
