<?php
declare(strict_types=1);

// Browser page (not an MCP endpoint): sign in with Microsoft once, get a personal MCP token.
require_once __DIR__ . '/lib/Http.php';
require_once __DIR__ . '/lib/TeamsAuth.php';
require_once __DIR__ . '/lib/McpOAuth.php';

$config = require __DIR__ . '/config.php';
$auth = new TeamsAuth($config);

header('Content-Type: text/html; charset=utf-8');
header('Cache-Control: no-store');

function page(string $title, string $body): void
{
    echo '<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
        . '<title>' . htmlspecialchars($title) . '</title>'
        . '<body style="font:16px/1.5 system-ui,sans-serif;max-width:680px;margin:48px auto;padding:0 16px">'
        . '<h1>' . htmlspecialchars($title) . '</h1>' . $body;
}

if (!$auth->isConfigured()) {
    http_response_code(503);
    page('Teams connection is not configured', '<p>An admin still has to finish the server setup.</p>');
    exit;
}

if (isset($_GET['code']) || isset($_GET['error'])) {
    try {
        $r = $auth->handleCallback($_GET);
    } catch (Throwable $e) {
        http_response_code(400);
        page('Could not connect', '<p>' . htmlspecialchars($e->getMessage()) . '</p><p><a href="' . htmlspecialchars($auth->connectUrl()) . '">Try again</a></p>');
        exit;
    }
    if ($r['pendingId'] !== null) {
        try {
            header('Location: ' . (new McpOAuth($auth))->completeAuthorization($r['pendingId'], $r['email'], $r['name']));
        } catch (Throwable $e) {
            http_response_code(400);
            page('Could not connect', '<p>' . htmlspecialchars($e->getMessage()) . '</p>');
        }
        exit;
    }
    $snippet = json_encode([
        'hhhh-remote-php' => [
            'type' => 'http',
            'url' => $auth->mcpUrl(),
            'headers' => ['Authorization' => 'Bearer ' . $r['token']],
        ],
    ], JSON_PRETTY_PRINT | JSON_UNESCAPED_SLASHES);
    page('Connected as ' . $r['name'], '<p>Your personal MCP token is shown <b>once</b>. Put this in your Claude MCP config, replacing the old <code>hhhh-remote-php</code> entry. '
        . 'It lets Claude read only the Teams <b>group</b> chats you are in.</p>'
        . '<pre style="background:#f4f4f4;padding:12px;overflow:auto;white-space:pre-wrap">' . htmlspecialchars($snippet) . '</pre>'
        . '<p>Lost it? Open this page again to get a new token (the old one stops working).</p>');
    exit;
}

header('Location: ' . $auth->authorizeUrl());
