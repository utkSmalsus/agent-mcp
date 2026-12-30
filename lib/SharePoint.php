<?php
declare(strict_types=1);

require_once __DIR__ . '/Http.php';
require_once __DIR__ . '/MeetingAccess.php';

/**
 * Ported from HHHHAgent's src/services/sharepoint.js (fetchRecentMeetings, saveReportToMeeting) —
 * same Graph endpoints, same field shapes, same "Tasks lookup is Power-Automate-owned, never
 * write it" and "new items are Pending Review, not Approved" rules confirmed against real data.
 * No in-memory token cache — each PHP request is its own process on typical shared hosting, so a
 * cache would never survive between requests anyway. One fresh client-credentials token per
 * request is a few hundred ms; fine for this tool's traffic. Add a filesystem/APCu token cache
 * later only if that overhead is ever actually a measured problem.
 */
/** The meeting changed between reading and writing it (another save got there first). */
final class MeetingChangedException extends RuntimeException
{
}

final class SharePoint
{
    private array $config;

    public function __construct(array $config)
    {
        $this->config = $config['sharepoint'];
    }

    private ?string $token = null;
    private int $tokenUntil = 0;

    public function getAccessToken(): ?string
    {
        // One token per request (several Graph calls share it); refetched only if it is about to expire.
        if ($this->token && time() < $this->tokenUntil) {
            return $this->token;
        }
        $tenantId = $this->config['tenantId'];
        $clientId = $this->config['clientId'];
        $clientSecret = $this->config['clientSecret'];
        if (!$tenantId || !$clientId || !$clientSecret) {
            return null;
        }

        $url = "https://login.microsoftonline.com/$tenantId/oauth2/v2.0/token";
        $res = Http::postForm($url, [], [
            'client_id' => $clientId,
            'client_secret' => $clientSecret,
            'scope' => 'https://graph.microsoft.com/.default',
            'grant_type' => 'client_credentials',
        ]);
        if ($res['status'] !== 200) {
            throw new RuntimeException("SharePoint auth failed: {$res['status']}");
        }
        $this->tokenUntil = time() + max(60, (int) ($res['body']['expires_in'] ?? 3600) - 120);
        return $this->token = $res['body']['access_token'];
    }

    /** @return array{items: array<int, array>, configured: bool} */
    public function fetchRecentMeetings(int $limit = 10, ?int $fromTs = null, ?int $toTs = null): array
    {
        $token = $this->getAccessToken();
        if (!$token) {
            return ['items' => [], 'configured' => false];
        }

        $siteId = $this->config['siteId'];
        $listId = $this->config['meetingsListId'];
        $url = "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$listId/items?"
            . http_build_query(['$expand' => 'fields', '$top' => '200']);

        // Graph returns the list in pages (oldest first); reading only the first page hid every meeting
        // past item 200, i.e. the newest ones. Follow the next links until the list ends.
        $rows = [];
        for ($page = 0; $url && $page < 20; $page++) {
            $res = Http::getJson($url, [
                'Authorization' => "Bearer $token",
                'Prefer' => 'HonorNonIndexedQueriesWarningMayFailRandomly',
            ]);
            if ($res['status'] !== 200) {
                throw new RuntimeException("Graph meetings list failed: {$res['status']} " . substr($res['raw'], 0, 200));
            }
            array_push($rows, ...($res['body']['value'] ?? []));
            $url = $res['body']['@odata.nextLink'] ?? null;
        }

        $oneYearOut = time() + 365 * 24 * 60 * 60;
        $items = [];
        foreach ($rows as $item) {
            $fields = $item['fields'] ?? [];
            $status = $fields['Status'] ?? null;
            $start = $fields['Start'] ?? null;
            // Unscheduled "Follow-up: ..." placeholder stubs carry a sentinel far-future Start
            // (2099-12-31) — same real-data quirk confirmed against the live Meetings list.
            $isPlaceholder = ($status && stripos($status, 'unscheduled') !== false)
                || ($start && strtotime($start) > $oneYearOut);
            if ($isPlaceholder) {
                continue;
            }
            // Optional day window (start time, as timestamps): meetings outside it are not returned.
            if ($fromTs !== null || $toTs !== null) {
                $startTs = $start ? strtotime($start) : false;
                if ($startTs === false || ($fromTs !== null && $startTs < $fromTs) || ($toTs !== null && $startTs >= $toTs)) {
                    continue;
                }
            }
            $items[] = [
                'id' => $item['id'],
                'title' => $fields['Title'] ?? 'Untitled',
                'start' => $start,
                'end' => $fields['End'] ?? null,
                'status' => $status,
                'meetingType' => $fields['MeetingType'] ?? null,
                // The list has no organizer column (the Meeting Tool keeps it inside JSON); the creator is the closest real value.
                'createdBy' => $item['createdBy']['user']['displayName'] ?? null,
            ];
        }
        usort($items, fn($a, $b) => strtotime($b['start'] ?? '1970-01-01') - strtotime($a['start'] ?? '1970-01-01'));
        return ['items' => array_slice($items, 0, $limit), 'configured' => true];
    }

    /**
     * One task straight from its SharePoint list (live, no index). $site is the Site= alias of a task URL:
     * empty/HHHH/DEFAULT use the main Tasks list, any other alias needs config['taskLists'][ALIAS] = [siteId, listId].
     * @return array|null the Graph item with expanded fields, or null when that id does not exist
     */
    public function fetchTaskLive(int $taskId, ?string $site = null): ?array
    {
        $token = $this->getAccessToken();
        if (!$token) {
            throw new RuntimeException('SharePoint credentials not configured');
        }
        $alias = strtoupper(trim((string) $site));
        $extra = array_change_key_case($this->config['taskLists'] ?? [], CASE_UPPER);
        if (isset($extra[$alias])) {
            [$siteId, $listId] = [$extra[$alias]['siteId'] ?? $this->config['siteId'], $extra[$alias]['listId']];
        } elseif (in_array($alias, ['', 'HHHH', 'DEFAULT'], true)) {
            [$siteId, $listId] = [$this->config['siteId'], $this->config['tasksListId']];
        } else {
            throw new RuntimeException("Site \"$site\" has no task list configured on the MCP server (add it under sharepoint.taskLists in config.local.php)");
        }
        if (!$siteId || !$listId) {
            throw new RuntimeException('Tasks list is not configured on the MCP server');
        }
        $res = Http::getJson("https://graph.microsoft.com/v1.0/sites/$siteId/lists/$listId/items/$taskId?" . http_build_query(['$expand' => 'fields']), ['Authorization' => "Bearer $token"]);
        if ($res['status'] === 404) {
            return null;
        }
        if ($res['status'] !== 200) {
            throw new RuntimeException("Graph task lookup failed: {$res['status']} " . substr($res['raw'], 0, 300));
        }
        return $res['body'];
    }

    /**
     * Task-list items modified since the start of the day before $isoDay (UTC), straight from SharePoint. Someone who marks a
     * task as "working today" changes the item, so every task worked on that day is inside this window; the caller then keeps
     * the ones whose Working details name the day. Follows next links up to $maxPages pages of 200.
     * @return array{items: array, truncated: bool}
     */
    public function fetchTasksModifiedAround(string $isoDay, int $maxPages = 10): array
    {
        $token = $this->getAccessToken();
        $siteId = $this->config['siteId'] ?? null;
        $listId = $this->config['tasksListId'] ?? null;
        if (!$token || !$siteId || !$listId) {
            throw new RuntimeException('SharePoint tasks list is not configured on the MCP server');
        }
        $since = gmdate('Y-m-d\TH:i:s\Z', strtotime($isoDay . ' 00:00:00 UTC -1 day'));
        $url = "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$listId/items?"
            . http_build_query(['$expand' => 'fields', '$filter' => "fields/Modified ge '$since'", '$top' => '200']);
        $items = [];
        for ($page = 0; $url && $page < $maxPages; $page++) {
            $res = Http::getJson($url, ['Authorization' => "Bearer $token", 'Prefer' => 'HonorNonIndexedQueriesWarningMayFailRandomly']);
            if ($res['status'] !== 200) {
                throw new RuntimeException("Graph task list failed: {$res['status']} " . substr($res['raw'], 0, 300));
            }
            array_push($items, ...($res['body']['value'] ?? []));
            $url = $res['body']['@odata.nextLink'] ?? null;
        }
        return ['items' => $items, 'truncated' => $url !== null];
    }

    /** Title of one Master Tasks item (project or portfolio) by id; null when no master list is configured or it is not found. */
    public function fetchMasterTitle(int $id): ?string
    {
        $listId = $this->config['masterListId'] ?? null;
        $token = $listId ? $this->getAccessToken() : null;
        if (!$token) {
            return null;
        }
        $res = Http::getJson("https://graph.microsoft.com/v1.0/sites/{$this->config['siteId']}/lists/$listId/items/$id/fields?" . http_build_query(['$select' => 'Title']), ['Authorization' => "Bearer $token"]);
        return $res['status'] === 200 ? ($res['body']['Title'] ?? null) : null;
    }

    private function getMeetingItemFields(string $meetingId, array $selectFields): array
    {
        $token = $this->getAccessToken();
        if (!$token) {
            throw new RuntimeException('SharePoint credentials not configured');
        }
        $siteId = $this->config['siteId'];
        $listId = $this->config['meetingsListId'];
        $select = $selectFields ? '?' . http_build_query(['$select' => implode(',', $selectFields)]) : '';
        $url = "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$listId/items/$meetingId/fields$select";
        $res = Http::getJson($url, ['Authorization' => "Bearer $token"]);
        if ($res['status'] !== 200) {
            throw new RuntimeException("Graph get meeting fields failed: {$res['status']} " . substr($res['raw'], 0, 300));
        }
        return $res['body'];
    }

    /** With $etag, SharePoint refuses the update (412) when the meeting was changed after it was read. */
    private function patchMeetingItemFields(string $meetingId, array $fields, ?string $etag = null): array
    {
        $token = $this->getAccessToken();
        if (!$token) {
            throw new RuntimeException('SharePoint credentials not configured');
        }
        $siteId = $this->config['siteId'];
        $listId = $this->config['meetingsListId'];
        $url = "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$listId/items/$meetingId/fields";
        $headers = ['Authorization' => "Bearer $token"];
        if ($etag !== null && $etag !== '') {
            $headers['If-Match'] = $etag;
        }
        $res = Http::patchJson($url, $headers, $fields);
        if ($res['status'] === 412) {
            throw new MeetingChangedException("Meeting $meetingId was changed by someone else while this save was being prepared.");
        }
        if ($res['status'] >= 300) {
            throw new RuntimeException("Graph update meeting failed: {$res['status']} " . substr($res['raw'], 0, 300));
        }
        return $res['body'];
    }

    /** The data MeetingAccess needs to decide who may write to this meeting. */
    public function getMeetingWriteInfo(string $meetingId): array
    {
        $token = $this->getAccessToken();
        if (!$token) {
            throw new RuntimeException('SharePoint credentials not configured');
        }
        $siteId = $this->config['siteId'];
        $listId = $this->config['meetingsListId'];
        $res = Http::getJson(
            "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$listId/items/$meetingId?\$select=createdBy&\$expand=fields(\$select=ProjectJSON,ParticipantRoles)",
            ['Authorization' => "Bearer $token"]
        );
        if ($res['status'] >= 300) {
            throw new RuntimeException("Could not read meeting $meetingId to check who may save to it: {$res['status']}");
        }
        $fields = $res['body']['fields'] ?? [];
        $emails = MeetingAccess::organizerId($fields) !== null ? $this->taskUserEmails() : [];
        return MeetingAccess::info($fields, $res['body']['createdBy']['user']['email'] ?? null, $emails);
    }

    /** SharePoint user id => email of every team member, from the Task Users list (AssingedToUser + Email). */
    private function taskUserEmails(): array
    {
        $token = (string) $this->getAccessToken();
        $siteId = $this->config['siteId'];
        $listId = $this->config['taskUsersListId'] ?? 'b318ba84-e21d-4876-8851-88b94b9dc300';
        $url = "https://graph.microsoft.com/v1.0/sites/$siteId/lists/$listId/items?\$expand=fields(\$select=AssingedToUserLookupId,Email)&\$top=999";
        $map = [];
        for ($page = 0; $url && $page < 10; $page++) {
            $res = Http::getJson($url, ['Authorization' => "Bearer $token"]);
            if ($res['status'] !== 200) {
                throw new RuntimeException("Could not read the Task Users list to identify the meeting organizer: {$res['status']}");
            }
            foreach ($res['body']['value'] ?? [] as $row) {
                $id = (string) ($row['fields']['AssingedToUserLookupId'] ?? '');
                $email = trim((string) ($row['fields']['Email'] ?? ''));
                if ($id !== '' && $email !== '') {
                    $map[$id] = $email;
                }
            }
            $url = $res['body']['@odata.nextLink'] ?? null;
        }
        return $map;
    }

    /**
     * Deliberately does NOT touch the `Tasks` lookup column — that's owned by an existing Power
     * Automate flow that auto-links a "meeting task" on creation; overwriting it was confirmed
     * live (against the Node version) to destroy that flow's own linkage. "Already exists" is
     * represented as an ActionItemJSON entry with status "Task Created" + real omtTaskId instead,
     * same mechanism the sibling Meeting Tool app already uses for "From action item" rows.
     */
    public function saveReportToMeeting(string $meetingId, ?string $summary, array $newActionItems, array $existingTaskMatches): array
    {
        // A real meeting id is the SharePoint item number: refuse placeholders such as "unknown" or "<meeting id>".
        if (!ctype_digit(trim($meetingId))) {
            throw new RuntimeException('meetingId must be the numeric id of a real meeting (use find_recent_meetings); got "' . $meetingId . '".');
        }
        $results = [];

        // Fail loudly on a malformed item instead of silently writing blank data to a real
        // SharePoint record. Confirmed live (meeting 211): a caller's tool call omitted/misnamed
        // these fields, and the old code's `?? ''` fallbacks let it "succeed" with 17 real
        // ActionItemJSON entries that all had empty description/assignedTo/omtTaskId — a much
        // worse outcome than a clear rejection the caller could immediately fix and retry.
        $requireField = function (array $item, string $field, int $index, string $listLabel) {
            if (empty($item[$field])) {
                // Deliberately concatenated, not "$listLabel[$index]" — that syntax means STRING
                // OFFSET ACCESS in a double-quoted PHP string (returns one character of
                // $listLabel), not "label" + "[index]"; confirmed live, it silently produced
                // "n is missing..." instead of "newActionItems[0] is missing...".
                throw new RuntimeException(
                    $listLabel . '[' . $index . '] is missing required field "' . $field . '" — ' .
                    'refusing to save a blank action item. Re-check the exact argument shape against the tool schema.'
                );
            }
        };
        foreach ($newActionItems as $i => $item) {
            $requireField($item, 'description', $i, 'newActionItems');
        }
        foreach ($existingTaskMatches as $i => $item) {
            $requireField($item, 'description', $i, 'existingTaskMatches');
            $requireField($item, 'omtTaskId', $i, 'existingTaskMatches');
        }

        // A model can literally write "undetermined" (or similar) as the suggested project/
        // portfolio NAME when no real match was found — confirmed live in a real generated report.
        // Correct as report TEXT, but must never land in a real SharePoint field as if it were an
        // actual project reference — strip it back to null rather than trust the caller followed
        // the "omit it instead" instruction in the tool description.
        $placeholderProjectNames = ['undetermined', 'unknown', 'unclear', 'n/a', 'na', 'none', 'tbd', 'not determined', 'not applicable', 'not found'];
        $sanitizeLinkedProject = function (?array $linkedProject) use ($placeholderProjectNames): ?array {
            if (!$linkedProject) {
                return null;
            }
            $name = strtolower(trim((string) ($linkedProject['name'] ?? '')));
            if ($name === '' || in_array($name, $placeholderProjectNames, true) || str_starts_with($name, 'undetermined')) {
                return null;
            }
            return $linkedProject;
        };

        // The description is used as the task title, which overflows the Edit Task popup past 80
        // characters: cut at a word boundary and keep the full wording as taskDescription.
        $fitTitle = function (string $text): string {
            $text = trim(preg_replace('/\s+/', ' ', $text) ?? $text);
            if (mb_strlen($text) <= 80) {
                return $text;
            }
            $cut = preg_replace('/\s+\S*$/u', '', mb_substr($text, 0, 81)) ?? '';
            $cut = preg_replace('/[\s,;:\-–—(]+$/u', '', $cut) ?? $cut;
            return trim(preg_replace('/\s+(and|or|to|for|with|from|the|a|an|of|in|on)$/iu', '', $cut) ?? $cut);
        };

        $buildEntry = function (array $item, string $status, string $omtTaskId) use ($meetingId, $sanitizeLinkedProject, $fitTitle) {
            $fullText = trim((string) ($item['description'] ?? ''));
            $title = $fitTitle($fullText);
            return [
                'meetingId' => (string) $meetingId,
                'description' => $title,
                'taskDescription' => ($item['taskDescription'] ?? '') !== '' ? $item['taskDescription'] : ($title !== $fullText ? $fullText : ''),
                'sectionId' => '',
                'sectionTopic' => $item['sectionTopic'] ?? '',
                'sectionSummary' => '',
                'owningTool' => $item['owningTool'] ?? '',
                'mentionedTools' => [],
                'discussionIntent' => '',
                'discussionContext' => $item['discussionContext'] ?? '',
                'projectHints' => $item['projectHints'] ?? [],
                'assignedTo' => $item['assignedTo'] ?? null,
                'linkedProject' => $sanitizeLinkedProject($item['linkedProject'] ?? null),
                'siteType' => 'HHHH',
                'taskType' => $item['taskType'] ?? 'Implementation',
                'priorityRank' => (string) ($item['priorityRank'] ?? '5'),
                'source' => 'AI-Extracted',
                'status' => $status,
                'id' => 'mcp-' . (int) (microtime(true) * 1000) . '-' . substr(bin2hex(random_bytes(4)), 0, 6),
                'dueDate' => $item['dueDate'] ?? '',
                'omtTaskId' => $omtTaskId,
            ];
        };

        // Everything is validated above and built here BEFORE anything is written, and the summary and the action items
        // go out in ONE update: a rejected item can no longer leave a half-saved meeting, and a retry cannot add the
        // same entries twice (an entry whose description + owner, or task id, is already on the meeting is skipped).
        // The action list is read with its version and written back only if nobody changed it in between; if someone
        // did, it is read again and merged once more (their entries are kept), then given up with a clear message.
        for ($attempt = 1; ; $attempt++) {
            $results = [];
            $etag = null;
            $fields = [];
            if ($summary) {
                $fields['AISummary'] = $summary;
            }
            if ($newActionItems || $existingTaskMatches) {
                $current = $this->getMeetingItemFields($meetingId, ['ActionItemJSON']);
                $etag = isset($current['@odata.etag']) ? (string) $current['@odata.etag'] : null;
                $rawStored = trim((string) ($current['ActionItemJSON'] ?? ''));
                $existing = $rawStored === '' ? [] : json_decode($rawStored, true);
                if (!is_array($existing)) {
                    // Never "repair" a meeting by overwriting stored data we cannot read: the old entries would be lost.
                    throw new RuntimeException('The stored ActionItemJSON of meeting ' . $meetingId . ' is not valid JSON, so nothing was saved. Fix or clear it in SharePoint first.');
                }

                $norm = fn($v) => mb_strtolower(trim(preg_replace('/\s+/', ' ', (string) $v) ?? (string) $v));
                // The owner arrives as a plain name (the tool schema) or as {name: ...} (stored entries): compare the same way.
                $owner = fn($v) => $norm(is_array($v) ? ($v['name'] ?? '') : (string) $v);
                $seenItems = [];
                $seenTasks = [];
                foreach ($existing as $entry) {
                    $seenItems[$norm($entry['description'] ?? '') . '|' . $owner($entry['assignedTo'] ?? null)] = true;
                    if (!empty($entry['omtTaskId'])) {
                        $seenTasks[$norm($entry['omtTaskId'])] = true;
                    }
                }

                // "Pending Review" (not "Approved") is the real app's own default for a fresh entry —
                // an AI suggestion isn't the same as a human approving it; this must not silently skip
                // that review gate.
                $builtNew = [];
                $skipped = 0;
                foreach ($newActionItems as $item) {
                    $entry = $buildEntry($item, 'Pending Review', '');
                    $key = $norm($entry['description']) . '|' . $owner($entry['assignedTo'] ?? null);
                    if (isset($seenItems[$key])) {
                        $skipped++;
                        continue;
                    }
                    $seenItems[$key] = true;
                    $builtNew[] = $entry;
                }
                $builtExisting = [];
                foreach ($existingTaskMatches as $item) {
                    $taskKey = $norm($item['omtTaskId']);
                    if (isset($seenTasks[$taskKey])) {
                        $skipped++;
                        continue;
                    }
                    $seenTasks[$taskKey] = true;
                    $builtExisting[] = $buildEntry($item, 'Task Created', (string) $item['omtTaskId']);
                }

                if ($builtNew || $builtExisting) {
                    $fields['ActionItemJSON'] = json_encode(array_merge($existing, $builtNew, $builtExisting));
                }
                $results['newActionItems'] = count($builtNew);
                $results['linkedExistingTasks'] = count($builtExisting);
                if ($skipped) {
                    $results['skippedAlreadyOnMeeting'] = $skipped;
                }
            }

            if (!$fields) {
                return $results;
            }
            try {
                $this->patchMeetingItemFields($meetingId, $fields, $etag);
            } catch (MeetingChangedException $e) {
                if ($attempt < 2) {
                    continue;
                }
                throw new RuntimeException($e->getMessage() . ' Nothing was saved; run the save again.');
            }
            if (isset($fields['AISummary'])) {
                $results['summary'] = 'updated';
            }
            return $results;
        }
    }
}
