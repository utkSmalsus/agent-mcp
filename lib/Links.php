<?php
declare(strict_types=1);

/** SPA page addresses for tasks, projects and portfolios, so answers can name them as clickable links. */
final class Links
{
    private static string $base = 'https://hhhhteams.sharepoint.com/sites/HHHH/SP';

    public static function setBase(?string $base): void
    {
        if ($base) {
            self::$base = rtrim($base, '/');
        }
    }

    private static function page(string $query, string $route): string
    {
        return self::$base . '/SitePages/Task-Management.aspx?' . $query . '#/' . $route;
    }

    private static function numeric($id): ?string
    {
        $id = trim((string) $id);
        return preg_match('/^\d+$/', $id) ? $id : null;
    }

    public static function task($id): ?string
    {
        $id = self::numeric($id);
        return $id ? self::page("taskId=$id&Site=HHHH", 'task-profile') : null;
    }

    public static function project($id): ?string
    {
        $id = self::numeric($id);
        return $id ? self::page("ProjectId=$id", 'pxc-profile') : null;
    }

    public static function portfolio($id): ?string
    {
        $id = self::numeric($id);
        return $id ? self::page("taskId=$id", 'portfolio-profile') : null;
    }

    /** Ready-to-paste Markdown names, e.g. "markdown" => "[HR Admin](https://...)". Only for links that exist. */
    public static function markdownFor(array $p): array
    {
        $md = static fn(?string $text, ?string $url) => ($text !== null && $text !== '' && $url)
            ? '[' . str_replace(['[', ']'], ['(', ')'], $text) . '](' . $url . ')'
            : null;
        $links = self::forPayload($p);
        return array_filter([
            'markdown' => $md($p['title'] ?? null, $links['link'] ?? null),
            'projectMarkdown' => $md($p['projectName'] ?? null, $links['projectLink'] ?? null),
            'portfolioMarkdown' => $md($p['portfolioName'] ?? null, $links['portfolioLink'] ?? null),
        ]);
    }

    /** @return array<string,string> only the links that can be built: link, projectLink, portfolioLink */
    public static function forPayload(array $p): array
    {
        $type = $p['type'] ?? '';
        $own = match ($type) {
            'task' => self::task($p['taskId'] ?? null),
            'project' => self::project($p['sharePointItemId'] ?? null),
            'portfolio' => self::portfolio($p['sharePointItemId'] ?? null),
            default => null,
        };
        return array_filter([
            'link' => $own,
            'projectLink' => $type === 'task' ? self::project($p['projectId'] ?? null) : null,
            'portfolioLink' => $type === 'task' ? self::portfolio($p['portfolioId'] ?? null) : null,
        ]);
    }
}
