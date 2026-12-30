<?php
/**
 * Read-only views of the HR and team lists straight from SharePoint (live): task users, leave, attendance, Claude usage.
 * Never reads salary, bank or ID columns: the employee list is read with a fixed short $select.
 * Leave and attendance of OTHER people are only for config hrViewers (default: Deepak); everybody else sees their own.
 */
final class HrData
{
    private const LISTS = [
        'leave' => 'b6c07e65-1fc1-456b-8103-f3aafd315bf6',
        'leaveMonthly' => 'd8fae69a-48db-49fb-a49b-51c6ad29085e',
        'attendance' => 'cf8d2915-3d37-4aa5-aa36-921a3c27606e',
        'employees' => 'be49f30c-200b-47e1-b95f-927cdf15560e',
        'claudeUsage' => 'a555cce1-e743-4fc3-b7ae-05628230dc35',
        'taskUsers' => 'b318ba84-e21d-4876-8851-88b94b9dc300',
    ];
    private const DEFAULT_VIEWERS = ['deepak@hochhuth-consulting.de'];

    private array $cache = [];

    public function __construct(private SharePoint $sp, private array $config)
    {
    }

    /** UTC "2026-02-25T18:30:00Z" -> India day "2026-02-26". */
    public static function ist(?string $iso): ?string
    {
        if (!$iso) {
            return null;
        }
        $t = strtotime($iso);
        return $t === false ? null : gmdate('Y-m-d', $t + 19800);
    }

    private function items(string $key, string $select = ''): array
    {
        if (isset($this->cache[$key])) {
            return $this->cache[$key];
        }
        $token = $this->sp->getAccessToken();
        $site = $this->config['sharepoint']['siteId'] ?? null;
        if (!$token || !$site) {
            throw new RuntimeException('SharePoint is not configured on the MCP server');
        }
        $exp = $select !== '' ? "fields(\$select=$select)" : 'fields';
        $url = "https://graph.microsoft.com/v1.0/sites/$site/lists/" . ($this->config['hrLists'][$key] ?? self::LISTS[$key]) . '/items?' . http_build_query(['$expand' => $exp, '$top' => '500']);
        $out = [];
        for ($p = 0; $url && $p < 30; $p++) {
            $r = Http::getJson($url, ['Authorization' => "Bearer $token", 'Prefer' => 'HonorNonIndexedQueriesWarningMayFailRandomly']);
            if ($r['status'] !== 200) {
                throw new RuntimeException("Could not read the $key list ({$r['status']})");
            }
            foreach ($r['body']['value'] ?? [] as $i) {
                $f = $i['fields'] ?? [];
                $f['_id'] = (int) $i['id'];
                $out[] = $f;
            }
            $url = $r['body']['@odata.nextLink'] ?? null;
        }
        return $this->cache[$key] = $out;
    }

    /** id => [id, name, email, department, active] (only safe columns are requested). */
    private function employees(): array
    {
        $map = [];
        foreach ($this->items('employees', 'Title,Email,Department,EmployeeStatus,LeaveIsActive') as $f) {
            $map[$f['_id']] = ['id' => $f['_id'], 'name' => trim((string) ($f['Title'] ?? '')), 'email' => strtolower(trim((string) ($f['Email'] ?? ''))),
                'department' => (string) ($f['Department'] ?? ''), 'active' => stripos((string) ($f['EmployeeStatus'] ?? ''), 'active') === 0 && stripos((string) ($f['EmployeeStatus'] ?? ''), 'inactive') !== 0];
        }
        return $map;
    }

    private static function has(?string $name, string $needle): bool
    {
        $n = mb_strtolower(preg_replace('/\s+/u', ' ', (string) $name));
        foreach (preg_split('/\s+/u', mb_strtolower(trim($needle))) as $part) {
            if ($part !== '' && !str_contains($n, $part)) {
                return false;
            }
        }
        return true;
    }

    private function isViewer(?string $email): bool
    {
        $v = array_map('strtolower', (array) ($this->config['hrViewers'] ?? self::DEFAULT_VIEWERS));
        return $email !== null && in_array(strtolower($email), $v, true);
    }

    /**
     * Who the caller may look at. Viewers: any (or all when no name given). Others: only themselves.
     * @return array[] employee rows
     */
    private function allowedEmployees(?string $callerEmail, string $person): array
    {
        if (!$callerEmail) {
            throw new RuntimeException('This needs a signed-in person.');
        }
        $all = $this->employees();
        if ($this->isViewer($callerEmail)) {
            $rows = array_values(array_filter($all, fn($e) => $e['active'] && ($person === '' || self::has($e['name'], $person))));
            if (!$rows && $person !== '') {
                $rows = array_values(array_filter($all, fn($e) => self::has($e['name'], $person)));
            }
            return $rows;
        }
        $me = array_values(array_filter($all, fn($e) => $e['email'] === strtolower($callerEmail)));
        if (!$me) {
            throw new RuntimeException('Your work email was not found in the employee list, so no personal data can be shown.');
        }
        if ($person !== '' && !self::has($me[0]['name'], $person)) {
            throw new RuntimeException('You can only see your own leave and attendance. Ask HR for other people.');
        }
        return $me;
    }

    public function taskUsers(string $q = '', ?bool $active = null): array
    {
        $rows = [];
        $cnt = ['total' => 0, 'active' => 0, 'inactive' => 0];
        foreach ($this->items('taskUsers') as $f) {
            $name = trim((string) ($f['Title'] ?? ''));
            if ($name === '') {
                continue;
            }
            $isActive = !empty($f['IsActive']) && empty($f['isDeleted']);
            $cnt['total']++;
            $cnt[$isActive ? 'active' : 'inactive']++;
            if (($q !== '' && !self::has($name . ' ' . ($f['Team'] ?? '') . ' ' . ($f['Company'] ?? ''), $q)) || ($active !== null && $active !== $isActive)) {
                continue;
            }
            $role = $f['Role'] ?? '';
            $rows[] = ['name' => $name, 'email' => (string) ($f['Email'] ?? ''), 'team' => (string) ($f['Team'] ?? ''), 'company' => (string) ($f['Company'] ?? ''),
                'role' => is_array($role) ? implode(', ', array_filter(array_map('strval', $role))) : (string) $role, 'active' => $isActive, 'taskUserId' => $f['_id']];
        }
        usort($rows, fn($a, $b) => [$b['active'], $a['name']] <=> [$a['active'], $b['name']]);
        return ['counts' => $cnt, 'matches' => count($rows), 'users' => array_slice($rows, 0, 150)];
    }


    private const SMART = '01a34938-8c7e-4ea6-a003-cee649e8c67a';

    /** @return array[] SmartMetadata rows (the HR Smart Metadata) of one TaxType, e.g. "Unofficial Leaves" (quotas) or "LeavePolicy" (HR-written policies). */
    private function smart(string $taxType, string $select): array
    {
        $token = $this->sp->getAccessToken();
        $site = $this->config['sharepoint']['siteId'] ?? null;
        $url = "https://graph.microsoft.com/v1.0/sites/$site/lists/" . ($this->config['hrLists']['smart'] ?? self::SMART) . '/items?'
            . http_build_query(['$expand' => "fields(\$select=$select)", '$filter' => "fields/TaxType eq '$taxType'", '$top' => '100']);
        $r = Http::getJson($url, ['Authorization' => "Bearer $token", 'Prefer' => 'HonorNonIndexedQueriesWarningMayFailRandomly']);
        if ($r['status'] !== 200) {
            throw new RuntimeException("Could not read the HR policy list ({$r['status']})");
        }
        return array_map(fn($i) => $i['fields'] ?? [], $r['body']['value'] ?? []);
    }

    /** Yearly quota per leave type, as HR set it on the Official Leaves tab. @return array<string,float> */
    private function quotas(): array
    {
        $q = [];
        foreach ($this->smart('Unofficial Leaves', 'Title,Leaves,isDeleted') as $f) {
            if (!($f['isDeleted'] ?? false) && ($f['Title'] ?? '') !== '') {
                $q[trim((string) $f['Title'])] = (float) ($f['Leaves'] ?? 0);
            }
        }
        return $q;
    }

    /** The leave policies HR wrote (Leave Policy tab), as plain text. Everyone may read them (employees see them in the portal). */
    public function policies(string $query = ''): array
    {
        $out = [];
        foreach ($this->smart('LeavePolicy', 'Title,Configurations,isDeleted') as $f) {
            if ($f['isDeleted'] ?? false) {
                continue;
            }
            $j = json_decode((string) ($f['Configurations'] ?? ''), true);
            $html = is_array($j) ? (string) ($j[0]['Title'] ?? '') : '';
            $text = trim(preg_replace('/[ \t]+/', ' ', preg_replace('/\s*\n\s*/', "\n", html_entity_decode(strip_tags(str_replace(['</p>', '</li>', '<br>', '</tr>', '</td>'], ["\n", "\n", "\n", "\n", ' | '], $html))))));
            $title = trim((string) ($f['Title'] ?? ''));
            if ($query === '' || stripos($title . ' ' . $text, $query) !== false) {
                $out[] = ['title' => $title, 'text' => mb_substr($text, 0, 6000)];
            }
        }
        return ['policies' => $out, 'note' => 'HR-written policy texts, quoted as stored. The portal also enforces: a yearly paid pool of 21 days (RH + Planned + Unplanned + Extra Unplanned, approved or pending) and a quota per leave type.'];
    }

    public function leave(?string $callerEmail, string $person, int $year): array
    {
        $emps = $this->allowedEmployees($callerEmail, $person);
        if (!$emps) {
            return ['error' => 'No employee found for "' . $person . '".'];
        }
        $today = gmdate('Y-m-d', time() + 19800);
        $req = $this->items('leave');
        $monthly = $this->items('leaveMonthly');
        try {
            $att = $this->items('attendance');
        } catch (Throwable $ex) {
            $att = [];
        }
        try {
            $quota = $this->quotas();
        } catch (Throwable $e) {
            $quota = [];
        }
        // Newer requests carry only the Contacts id (HHHHContactLookupId); older ones carry both, so learn contact id -> employee id from those.
        $contactEmp = [];
        foreach ($req as $r) {
            $ce = (int) ($r['HHHHContactLookupId'] ?? 0);
            $ee = (int) ($r['EmployeeLookupLookupId'] ?? 0);
            if ($ce && $ee) {
                $contactEmp[$ce] = $ee;
            }
        }
        $out = [];
        foreach ($emps as $e) {
            $taken = $pending = $upcoming = $covered = [];
            $days = 0.0;
            $wfh = 0.0;
            foreach ($req as $r) {
                $owner = (int) ($r['EmployeeLookupLookupId'] ?? 0) ?: ($contactEmp[(int) ($r['HHHHContactLookupId'] ?? 0)] ?? 0);
                if ($owner !== $e['id']) {
                    continue;
                }
                $start = self::ist($r['Startdate'] ?? null);
                $end = self::ist($r['Enddate'] ?? null) ?? $start;
                if (!$start || (int) substr($start, 0, 4) !== $year) {
                    continue;
                }
                $type = (string) ($r['LeaveType'] ?? 'Leave');
                $n = (float) ($r['Days'] ?? 0);
                $status = (string) ($r['Status'] ?? '');
                $row = ['type' => $type, 'from' => $start, 'to' => $end, 'days' => $n, 'status' => $status];
                if (stripos($status, 'reject') === false && stripos($status, 'cancel') === false) {
                    for ($t = strtotime($start . " UTC"); $t <= strtotime($end . " UTC"); $t += 86400) {
                        $covered[gmdate('Y-m-d', $t)] = 1;
                    }
                }
                if (stripos($status, 'approv') !== false && preg_match('/work from home|wfh/i', $type)) {
                    $wfh += $n; // working, not on leave
                } elseif (stripos($status, 'approv') !== false) {
                    $taken[$type] = ($taken[$type] ?? 0) + $n;
                    $days += $n;
                    if ($end >= $today) {
                        $upcoming[] = $row;
                    }
                } elseif (stripos($status, 'pend') !== false) {
                    $pending[] = $row;
                }
            }
            // Absent weekdays with no leave request: the portal books them as unplanned, then extra unplanned once the 6 are used.
            $parts = preg_split('/\s+/u', trim($e['name']));
            $needle = $parts[0] . ' ' . end($parts);
            $unrec = [];
            foreach ($att as $a) {
                $d = self::ist($a['Date'] ?? null);
                if (!$d || (int) substr($d, 0, 4) !== $year || $d >= $today || stripos((string) ($a['Status'] ?? ''), 'absent') === false
                    || !self::has((string) ($a['Title'] ?? ''), $needle) || isset($covered[$d]) || (int) gmdate("N", strtotime($d . " UTC")) > 5) {
                    continue;
                }
                $unrec[] = $d;
            }
            sort($unrec);
            $bal = null;
            foreach ($monthly as $m) {
                if ((int) ($m['EmployeeLookupId'] ?? 0) === $e['id'] && (!$bal || ($m['PeriodMonth'] ?? '') > ($bal['PeriodMonth'] ?? ''))) {
                    $bal = $m;
                }
            }
            $out[] = ['person' => $e['name'], 'department' => $e['department'], 'year' => $year, 'approvedDaysByType' => $taken, 'approvedDaysTotal' => $days, 'workFromHomeDays' => $wfh,
                'pendingRequests' => $pending, 'upcomingApproved' => $upcoming, 'allowance' => $this->allowance($quota, $taken, $pending, count($unrec)), 'absentWithoutRequest' => $unrec,
                'latestMonthlyBalance' => $bal ? ['month' => substr((string) self::ist($bal['PeriodMonth'] ?? null), 0, 7), 'opening' => $bal['Opening'] ?? null, 'accrued' => $bal['Accrued'] ?? null,
                    'used' => $bal['Used'] ?? null, 'adjusted' => $bal['Adjusted'] ?? null, 'closing' => $bal['Closing'] ?? null, 'carryForward' => $bal['CarryForward'] ?? null] : 'no monthly balance row'];
        }
        usort($out, fn($a, $b) => $b['approvedDaysTotal'] <=> $a['approvedDaysTotal']);
        return ['people' => count($out), 'results' => array_slice($out, 0, 60),
            'note' => 'Days come from approved leave requests dated in that year. A salary deduction is NOT calculated here: it depends on HR rules and pay, which this tool never reads.'];
    }

    /** Quota, used (approved + pending, as the portal counts) and left per type, plus the 21-day paid pool. */
    private function allowance(array $quota, array $taken, array $pending, int $unrecorded = 0): ?array
    {
        if (!$quota) {
            return null;
        }
        $used = $taken;
        foreach ($pending as $r) {
            $used[$r['type']] = ($used[$r['type']] ?? 0) + $r['days'];
        }
        $extra = 0;
        if ($unrecorded > 0) {
            $fill = max(0, ($quota['UnPlanned Leaves'] ?? 0) - (float) ($used['UnPlanned Leaves'] ?? 0));
            $toUn = min($unrecorded, $fill);
            $extra = $unrecorded - $toUn;
            $used['UnPlanned Leaves'] = ($used['UnPlanned Leaves'] ?? 0) + $toUn;
            $used['Extra Unplanned leave'] = ($used['Extra Unplanned leave'] ?? 0) + $extra;
        }
        $byType = [];
        foreach ($quota as $type => $q) {
            $u = (float) ($used[$type] ?? 0);
            $byType[$type] = ['quota' => $q, 'used' => $u, 'left' => max(0, $q - $u)];
        }
        $paid = array_filter(array_keys($quota), fn($t) => preg_match('/^(RH|Planned Leaves|UnPlanned Leaves)$/i', $t));
        $poolQuota = array_sum(array_map(fn($t) => $quota[$t], $paid));
        $poolUsed = 0.0;
        foreach ($used as $t => $n) {
            if (preg_match('/^(RH|Planned Leaves|UnPlanned Leaves|Extra Unplanned.*)$/i', (string) $t)) {
                $poolUsed += $n;
            }
        }
        if ($extra > 0 || isset($used['Extra Unplanned leave'])) {
            $byType['Extra Unplanned leave'] = ['quota' => 'none (taken from the paid pool)', 'used' => (float) ($used['Extra Unplanned leave'] ?? 0)];
        }
        return ['unrecordedAbsencesCounted' => $unrecorded, 'byType' => $byType, 'paidPool' => ['quota' => $poolQuota, 'used' => $poolUsed, 'left' => max(0, $poolQuota - $poolUsed), 'covers' => 'RH + Planned + Unplanned (+ Extra Unplanned, which has no quota of its own)'],
            'source' => 'Yearly quotas from the HR Official Leaves settings; used = approved + pending days of this year, as the HR portal counts them.'];
    }

    public function attendance(?string $callerEmail, string $person, string $from, string $to): array
    {
        $emps = $this->allowedEmployees($callerEmail, $person);
        if (!$emps) {
            return ['error' => 'No employee found for "' . $person . '".'];
        }
        $rows = $this->items('attendance');
        $out = [];
        foreach ($emps as $e) {
            $parts = preg_split('/\s+/u', trim($e['name']));
            $needle = $parts[0] . ' ' . end($parts); // attendance titles are written without middle names
            $by = [];
            $list = [];
            foreach ($rows as $r) {
                $d = self::ist($r['Date'] ?? null);
                if (!$d || $d < $from || $d > $to || !self::has((string) ($r['Title'] ?? ''), $needle)) {
                    continue;
                }
                $st = (string) ($r['Status'] ?? 'Unknown');
                $by[$st] = ($by[$st] ?? 0) + 1;
                $list[] = ['date' => $d, 'in' => (string) ($r['InTime'] ?? ''), 'out' => (string) ($r['OutTime'] ?? ''), 'duration' => (string) ($r['WorkDuration'] ?? ''), 'status' => $st];
            }
            usort($list, fn($a, $b) => strcmp($b['date'], $a['date']));
            $out[] = ['person' => $e['name'], 'from' => $from, 'to' => $to, 'daysByStatus' => $by, 'daysRecorded' => count($list), 'latest' => array_slice($list, 0, 31)];
        }
        return ['people' => count($out), 'results' => array_slice($out, 0, 40), 'note' => 'From the AttendanceList (imported attendance). Days without a row have no data here.'];
    }

    public function claudeUsage(string $person, string $from, string $to): array
    {
        $byPerson = $byDay = $byProject = [];
        $total = 0;
        foreach ($this->items('claudeUsage') as $f) {
            $d = self::ist($f['ReportDate'] ?? null);
            $u = trim((string) ($f['UserName'] ?? ''));
            if (!$d || $d < $from || $d > $to || !self::has($u, $person)) {
                continue;
            }
            $t = (int) ($f['TotalTokens'] ?? 0);
            $total += $t;
            $byPerson[$u] = ($byPerson[$u] ?? 0) + $t;
            $byDay["$d | $u"] = ($byDay["$d | $u"] ?? 0) + $t;
            $p = (string) ($f['Project'] ?? '') ?: 'No project';
            $byProject[$p] = ($byProject[$p] ?? 0) + $t;
        }
        arsort($byPerson);
        arsort($byProject);
        krsort($byDay);
        return ['from' => $from, 'to' => $to, 'totalTokens' => $total, 'tokensByPerson' => $byPerson, 'tokensByProject' => array_slice($byProject, 0, 15, true),
            'tokensByDayAndPerson' => array_slice($byDay, 0, 60, true), 'note' => 'Tokens from the daily Claude usage reports (Claude Code sessions). A person with no row that day did not send a report.'];
    }
}
