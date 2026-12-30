<?php
declare(strict_types=1);

require_once __DIR__ . '/Http.php';

/**
 * Read-only GitHub access for "how does this feature work" questions: search a repo's code (default branch only,
 * GitHub's own index), read files/folders on any branch, list branches and compare two branches. Everything is read
 * live through GitHub's API: no copy of any repo is ever downloaded or stored. Only repos listed in
 * config['github']['repos'] are reachable, whatever the caller passes.
 */
final class GitHub
{
    private const MAX_CHARS = 60000;
    // Never hand out files that commonly hold committed secrets.
    private const BLOCKED_PATH = '~(^|/)(\.env[^/]*|[^/]*\.(pem|key|pfx|p12)|secrets?\.[a-z]+|config\.local\.php)$~i';

    private array $config;

    public function __construct(array $config)
    {
        $this->config = $config['github'] ?? [];
    }

    /** @return string[] exact "owner/name" entries and/or "owner/*" wildcards */
    public function repos(): array
    {
        return $this->config['repos'] ?? ['Smalsus-Infolab/TeamsMeetingTool'];
    }

    /** Human-readable scope for tool descriptions. */
    public function scopeLabel(): string
    {
        return implode(', ', array_map(fn($r) => str_ends_with($r, '/*') ? 'any repo in ' . substr($r, 0, -2) : $r, $this->repos()));
    }

    private function isAllowed(string $repo): bool
    {
        foreach ($this->repos() as $entry) {
            if (strcasecmp($entry, $repo) === 0) {
                return true;
            }
            if (str_ends_with($entry, '/*') && stripos($repo, substr($entry, 0, -1)) === 0 && substr_count($repo, '/') === 1) {
                return true;
            }
        }
        return false;
    }

    private function wildcardOwner(): ?string
    {
        foreach ($this->repos() as $entry) {
            if (str_ends_with($entry, '/*')) {
                return substr($entry, 0, -2);
            }
        }
        return null;
    }

    private function api(string $path): array
    {
        $token = $this->config['token'] ?? null;
        if (!$token) {
            throw new RuntimeException('GitHub token not configured (config.local.php → github.token)');
        }
        $res = Http::request('GET', 'https://api.github.com' . $path, [
            'Authorization' => "Bearer $token",
            'Accept' => 'application/vnd.github.text-match+json',
            'User-Agent' => 'hhhh-mcp',
            'X-GitHub-Api-Version' => '2022-11-28',
        ]);
        if ($res['status'] >= 400) {
            throw new RuntimeException('GitHub ' . $res['status'] . ': ' . ($res['body']['message'] ?? substr($res['raw'], 0, 200)));
        }
        return $res['body'] ?? [];
    }

    private function resolveRepo(?string $repo): string
    {
        $repo = trim((string) ($repo ?: ($this->config['defaultRepo'] ?? '')));
        if ($repo === '') {
            $exact = array_values(array_filter($this->repos(), fn($r) => !str_ends_with($r, '/*')));
            $repo = $exact[0] ?? '';
        }
        if ($repo === '') {
            throw new RuntimeException('repo is required (owner/name). Use github_list_repos to see the names.');
        }
        if (!$this->isAllowed($repo)) {
            throw new RuntimeException('Repo not allowed. Allowed: ' . $this->scopeLabel());
        }
        return $repo;
    }

    /** Repos the token can see that are inside the allowed scope, newest push first. */
    public function listRepos(?string $query, int $limit): array
    {
        $rows = [];
        for ($page = 1; $page <= 5; $page++) {
            $data = $this->api('/user/repos?per_page=100&sort=pushed&page=' . $page);
            foreach ($data as $repo) {
                if ($this->isAllowed($repo['full_name'])) {
                    $rows[] = [
                        'repo' => $repo['full_name'],
                        'description' => $repo['description'] ?? '',
                        'language' => $repo['language'] ?? '',
                        'lastPush' => substr((string) ($repo['pushed_at'] ?? ''), 0, 10),
                        'archived' => (bool) ($repo['archived'] ?? false),
                    ];
                }
            }
            if (count($data) < 100) {
                break;
            }
        }
        if ($query !== null && trim($query) !== '') {
            $needle = strtolower(trim($query));
            $rows = array_values(array_filter($rows, fn($r) => str_contains(strtolower($r['repo'] . ' ' . $r['description']), $needle)));
        }
        return array_slice($rows, 0, max(1, $limit));
    }

    public function searchCode(?string $repo, string $query, int $limit = 10): array
    {
        $this->purgeLegacyZips();
        // No repo given and a whole-org scope configured: search every repo in that org at once.
        $owner = $this->wildcardOwner();
        $scope = ($repo === null || trim($repo) === '') && $owner !== null
            ? 'org:' . $owner
            : 'repo:' . ($repo = $this->resolveRepo($repo));
        $data = $this->api('/search/code?per_page=' . max(1, min(20, $limit)) . '&q=' . rawurlencode($query . ' ' . $scope));
        $hits = [];
        foreach ($data['items'] ?? [] as $item) {
            if (preg_match(self::BLOCKED_PATH, $item['path'])) {
                continue;
            }
            $hits[] = [
                'repo' => $item['repository']['full_name'] ?? $repo,
                'path' => $item['path'],
                'snippets' => array_map(fn($m) => $m['fragment'] ?? '', $item['text_matches'] ?? []),
            ];
        }
        if (!$hits) {
            return ['scope' => $scope, 'totalMatches' => 0, 'hits' => [], 'note' => 'GitHub search found nothing. It covers the default branch only and its index can miss words in private repos: try another spelling, or read the file directly with github_read_file (use github_compare_branches to find files changed on another branch).'];
        }
        return ['scope' => $scope, 'totalMatches' => $data['total_count'] ?? 0, 'hits' => $hits];
    }

    /**
     * Commits of one person in a date range (UTC days, both inclusive), newest first, across the whole allowed org or one repo.
     * Matches on the commit author's NAME, so pass the person's real name as written in git.
     */
    public function listCommits(?string $repo, string $author, string $since, string $until, int $limit = 30): array
    {
        foreach ([$since, $until] as $day) {
            if (!preg_match('/^\d{4}-\d{2}-\d{2}$/', $day)) {
                throw new RuntimeException('since and until must be YYYY-MM-DD');
            }
        }
        $owner = $this->wildcardOwner();
        $repo = trim((string) $repo);
        $scope = $repo === '' && $owner !== null ? 'org:' . $owner : 'repo:' . ($repo = $this->resolveRepo($repo));
        $author = trim(str_replace('"', '', $author));
        $q = ($author !== '' ? 'author-name:"' . $author . '" ' : '') . "author-date:$since..$until $scope";
        $data = $this->api('/search/commits?per_page=' . max(1, min(100, $limit)) . '&sort=author-date&order=desc&q=' . rawurlencode($q));
        $commits = array_map(fn($c) => [
            'repo' => $c['repository']['full_name'] ?? $repo,
            'sha' => substr((string) ($c['sha'] ?? ''), 0, 7),
            'date' => $c['commit']['author']['date'] ?? null,
            'author' => $c['commit']['author']['name'] ?? null,
            'message' => trim(strtok((string) ($c['commit']['message'] ?? ''), "\n")),
            'url' => $c['html_url'] ?? null,
        ], $data['items'] ?? []);
        return ['scope' => $scope, 'totalMatches' => $data['total_count'] ?? count($commits), 'commits' => $commits];
    }


    /** A git branch name that is safe to put in a URL (letters, digits and . _ - /); anything else is refused. */
    private function branchName(?string $branch): ?string
    {
        $branch = trim((string) $branch);
        if ($branch === '') {
            return null;
        }
        if (!preg_match('~^[A-Za-z0-9._/-]{1,200}$~', $branch) || str_contains($branch, '..') || str_starts_with($branch, '/') || str_ends_with($branch, '/')) {
            throw new RuntimeException('Invalid branch name.');
        }
        return $branch;
    }

    private function encodePath(string $path): string
    {
        return implode('/', array_map('rawurlencode', explode('/', $path)));
    }

    /** Branches of one repo with the default one first; each with its newest commit (short sha). */
    public function listBranches(?string $repo, ?string $query = null, int $limit = 50): array
    {
        $repo = $this->resolveRepo($repo);
        $default = (string) ($this->api("/repos/$repo")['default_branch'] ?? '');
        $rows = [];
        for ($page = 1; $page <= 5; $page++) {
            $data = $this->api("/repos/$repo/branches?per_page=100&page=$page");
            foreach ($data as $b) {
                $rows[] = ['branch' => $b['name'], 'default' => $b['name'] === $default, 'protected' => (bool) ($b['protected'] ?? false), 'lastCommit' => substr((string) ($b['commit']['sha'] ?? ''), 0, 7)];
            }
            if (count($data) < 100) {
                break;
            }
        }
        if ($query !== null && trim($query) !== '') {
            $needle = strtolower(trim($query));
            $rows = array_values(array_filter($rows, fn($r) => str_contains(strtolower($r['branch']), $needle)));
        }
        usort($rows, fn($a, $b) => [$b['default'], $a['branch']] <=> [$a['default'], $b['branch']]);
        return ['repo' => $repo, 'defaultBranch' => $default, 'totalBranches' => count($rows), 'branches' => array_slice($rows, 0, max(1, $limit))];
    }

    private const COMPARE_MAX_FILES = 60;
    private const COMPARE_PATCH_CHARS = 3000;
    private const COMPARE_TOTAL_CHARS = 45000;

    /**
     * What `head` has that `base` does not: commits, and the changed files with their diffs. Files that commonly hold
     * secrets are left out. `base` defaults to the repo's default branch.
     */
    public function compareBranches(?string $repo, ?string $base, string $head): array
    {
        $repo = $this->resolveRepo($repo);
        $head = $this->branchName($head);
        if ($head === null) {
            throw new RuntimeException('head (the branch to look at) is required.');
        }
        $base = $this->branchName($base) ?? (string) ($this->api("/repos/$repo")['default_branch'] ?? 'main');
        $data = $this->api("/repos/$repo/compare/" . $this->encodePath($base) . '...' . $this->encodePath($head));
        $files = [];
        $budget = self::COMPARE_TOTAL_CHARS;
        $omitted = 0;
        foreach (($data['files'] ?? []) as $f) {
            if (preg_match(self::BLOCKED_PATH, (string) $f['filename'])) {
                $omitted++;
                continue;
            }
            if (count($files) >= self::COMPARE_MAX_FILES) {
                $omitted++;
                continue;
            }
            $patch = (string) ($f['patch'] ?? '');
            $take = min(strlen($patch), self::COMPARE_PATCH_CHARS, max(0, $budget));
            $budget -= $take;
            $files[] = array_filter([
                'path' => $f['filename'],
                'status' => $f['status'] ?? null,
                'additions' => $f['additions'] ?? 0,
                'deletions' => $f['deletions'] ?? 0,
                'patch' => $take > 0 ? substr($patch, 0, $take) . ($take < strlen($patch) ? "\n… (diff cut; read the file with branch=$head for the rest)" : '') : null,
            ], fn($v) => $v !== null);
        }
        return [
            'repo' => $repo, 'base' => $base, 'head' => $head,
            'aheadBy' => $data['ahead_by'] ?? null, 'behindBy' => $data['behind_by'] ?? null,
            'commits' => array_map(fn($c) => [
                'sha' => substr((string) ($c['sha'] ?? ''), 0, 7),
                'author' => $c['commit']['author']['name'] ?? null,
                'date' => $c['commit']['author']['date'] ?? null,
                'message' => trim(strtok((string) ($c['commit']['message'] ?? ''), "\n")),
            ], array_slice($data['commits'] ?? [], -30)),
            'changedFiles' => count($data['files'] ?? []),
            'files' => $files,
            'omittedFiles' => $omitted,
        ];
    }

    /** One-time tidy-up: an older version of this class kept downloaded repo zips here. Nothing writes them any more. */
    private function purgeLegacyZips(): void
    {
        foreach (glob(dirname(__DIR__) . '/storage/gh_*.zip*') ?: [] as $old) {
            @unlink($old);
        }
    }

    public function readPath(?string $repo, string $path, ?int $startLine = null, ?int $endLine = null, ?string $branch = null): array
    {
        $repo = $this->resolveRepo($repo);
        $path = trim($path, '/');
        if (str_contains($path, '..') || preg_match(self::BLOCKED_PATH, $path)) {
            throw new RuntimeException('Path not allowed');
        }
        $branch = $this->branchName($branch);
        $data = $this->api("/repos/$repo/contents/" . $this->encodePath($path) . ($branch !== null ? '?ref=' . rawurlencode($branch) : ''));

        if (array_is_list($data)) {
            return ['repo' => $repo, 'branch' => $branch ?? 'default', 'path' => $path, 'type' => 'dir', 'entries' => array_map(
                fn($e) => ($e['type'] === 'dir' ? $e['path'] . '/' : $e['path']) . ($e['type'] === 'file' ? ' (' . $e['size'] . ' bytes)' : ''),
                $data
            )];
        }
        if (($data['encoding'] ?? '') !== 'base64') {
            throw new RuntimeException('File too large or not readable via contents API (over 1MB?)');
        }
        $lines = explode("\n", (string) base64_decode($data['content']));
        $total = count($lines);
        $from = max(1, $startLine ?? 1);
        $to = min($total, $endLine ?? $total);
        $text = implode("\n", array_slice($lines, $from - 1, $to - $from + 1));
        $truncated = strlen($text) > self::MAX_CHARS;
        return [
            'repo' => $repo, 'branch' => $branch ?? 'default', 'path' => $path, 'type' => 'file', 'totalLines' => $total,
            'returnedLines' => "$from-$to", 'truncated' => $truncated,
            'content' => $truncated ? substr($text, 0, self::MAX_CHARS) : $text,
        ];
    }
}
