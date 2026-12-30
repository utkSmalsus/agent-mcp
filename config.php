<?php
declare(strict_types=1);

// config.local.php (gitignored, never committed) carries the real secrets for wherever this is
// actually deployed — the safe pattern for shared hosting that may not expose real environment
// variables to PHP at all. Falls back to reading real env vars (e.g. the local .env, for running
// this next to the Node app) only if no local override file is present.
$localConfigPath = __DIR__ . '/config.local.php';
if (is_file($localConfigPath)) {
    return require $localConfigPath;
}

require_once __DIR__ . '/lib/Env.php';
load_env(__DIR__ . '/../.env');

return [
    // Shared-secret bearer token every request must present (see index.php's checkAuth()) — null
    // means auth is OFF (fails closed to "reject everything" instead, not "allow everything"; see
    // checkAuth()'s own comment for why a misconfigured deploy must never silently stay open).
    'authToken' => getenv('MCP_AUTH_TOKEN') ?: null,
    'sharepoint' => [
        'tenantId' => getenv('TENANT_ID') ?: null,
        'clientId' => getenv('CLIENT_ID') ?: null,
        'clientSecret' => getenv('CLIENT_SECRET') ?: null,
        'siteId' => getenv('SHAREPOINT_SITE_ID') ?: null,
        'meetingsListId' => getenv('SP_MEETINGS') ?: null,
        'tasksListId' => getenv('SP_TASKS') ?: null,
        // Optional: Master Tasks list (portfolios + projects), only used to show their names on a live task.
        'masterListId' => getenv('SP_MASTER_TASK') ?: null,
    ],
    'github' => [
        // Fine-grained read-only token (Contents + Metadata read) limited to the repos below.
        'token' => getenv('GITHUB_TOKEN') ?: null,
        'repos' => ['Smalsus-Infolab/TeamsMeetingTool'],
    ],
    // Where the Task-Management SPA lives; task, project and portfolio links in answers point here.
    'spa' => ['baseUrl' => getenv('SPA_BASE_URL') ?: 'https://hhhhteams.sharepoint.com/sites/HHHH/SP'],
    // Read-only token for the Claude AI Service (dogado VPS): data + GitHub tools only, no saving, no Teams.
    'serviceToken' => getenv('MCP_SERVICE_TOKEN') ?: null,
    'teams' => [
        // Delegated Teams sign-in (connect.php) runs on its own Entra app ("MCP Server"). It needs the
        // redirect URI below added as a "Web" redirect and the delegated permission Chat.Read.
        'tenantId' => getenv('TENANT_ID') ?: null,
        'clientId' => getenv('TEAMS_CLIENT_ID') ?: null,
        'clientSecret' => getenv('TEAMS_CLIENT_SECRET') ?: null,
        'redirectUri' => getenv('TEAMS_REDIRECT_URI') ?: null,
        // base64 of 32 random bytes: php -r 'echo base64_encode(random_bytes(32));'
        'encryptionKey' => getenv('TEAMS_ENC_KEY') ?: null,
        // Only these emails can connect (a personal token also opens the knowledge tools).
        'allowedEmails' => array_filter(array_map('trim', explode(',', getenv('TEAMS_ALLOWED_EMAILS') ?: ''))),
    ],
    // Semantic search: the Claude AI Service's /api/embed (Qwen3-Embedding on our dogado VPS). Without these two,
    // search stays keyword-only. The collection below must have been filled with the SAME embedding model.
    'embed' => [
        'url' => getenv('EMBED_URL') ?: null,
        'key' => getenv('EMBED_KEY') ?: null,
    ],
    'qdrant' => [
        'url' => rtrim(getenv('QDRANT_URL') ?: 'http://localhost:6333', '/'),
        'apiKey' => getenv('QDRANT_API_KEY') ?: null,
        'collection' => getenv('QDRANT_COLLECTION') ?: 'enterprise_knowledge',
    ],
];
