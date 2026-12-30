<?php
declare(strict_types=1);

// OAuth endpoints so MCP apps can add this server with just its URL and a Microsoft sign-in.
// Routes (after oauth.php): /.well-known/{oauth-protected-resource,oauth-authorization-server,openid-configuration},
// /register, /authorize, /token
require_once __DIR__ . '/lib/Http.php';
require_once __DIR__ . '/lib/TeamsAuth.php';
require_once __DIR__ . '/lib/McpOAuth.php';

$config = require __DIR__ . '/config.php';
$auth = new TeamsAuth($config);

header('Access-Control-Allow-Origin: *');
header('Access-Control-Allow-Methods: GET, POST, OPTIONS');
header('Access-Control-Allow-Headers: Authorization, Content-Type, MCP-Protocol-Version');
header('Cache-Control: no-store');

function oauthJson(array $body, int $status = 200): void
{
    http_response_code($status);
    header('Content-Type: application/json');
    echo json_encode($body, JSON_UNESCAPED_SLASHES);
    exit;
}

function oauthPage(string $title, string $body, int $status = 200): void
{
    http_response_code($status);
    header('Content-Type: text/html; charset=utf-8');
    echo '<!doctype html><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">'
        . '<title>' . htmlspecialchars($title) . '</title>'
        . '<body style="font:16px/1.5 system-ui,sans-serif;max-width:560px;margin:48px auto;padding:0 16px">'
        . '<h1>' . htmlspecialchars($title) . '</h1>' . $body;
    exit;
}

if ($_SERVER['REQUEST_METHOD'] === 'OPTIONS') {
    http_response_code(204);
    exit;
}
if (!$auth->isConfigured()) {
    oauthJson(['error' => 'server_error', 'error_description' => 'Sign-in is not configured on this server.'], 503);
}

$oauth = new McpOAuth($auth);
$path = $_SERVER['PATH_INFO'] ?? '';
if ($path === '') {
    $uriPath = (string) parse_url((string) ($_SERVER['REQUEST_URI'] ?? ''), PHP_URL_PATH);
    $pos = strpos($uriPath, 'oauth.php');
    $path = $pos === false ? '' : (string) substr($uriPath, $pos + strlen('oauth.php'));
}
$path = '/' . trim($path, '/');
$method = $_SERVER['REQUEST_METHOD'];

try {
    switch (true) {
        case $path === '/.well-known/oauth-protected-resource':
            oauthJson($oauth->protectedResourceDoc());

        case in_array($path, ['/.well-known/oauth-authorization-server', '/.well-known/openid-configuration'], true):
            oauthJson($oauth->serverMetadata());

        case $path === '/register' && $method === 'POST':
            $meta = json_decode((string) file_get_contents('php://input'), true);
            oauthJson($oauth->registerClient(is_array($meta) ? $meta : []), 201);

        case $path === '/token' && $method === 'POST':
            oauthJson($oauth->token($_POST));

        case $path === '/authorize' && $method === 'GET':
            $req = $oauth->startAuthorization($_GET);
            $action = htmlspecialchars($oauth->issuer() . '/authorize');
            oauthPage('Connect "' . $req['clientName'] . '" to the HHHH MCP',
                '<p><b>' . htmlspecialchars($req['clientName']) . '</b> (returns to <code>' . htmlspecialchars($req['redirectHost']) . '</code>) '
                . 'wants to use the HHHH MCP as you. After you sign in with Microsoft it can:</p>'
                . '<ul><li>read your Teams <b>group</b> chats (read-only)</li><li>read company code on GitHub (read-only)</li>'
                . '<li>read tasks, meetings and projects</li></ul>'
                . '<p>Only continue if you started this from your own app.</p>'
                . '<form method="post" action="' . $action . '">'
                . '<input type="hidden" name="pending" value="' . htmlspecialchars($req['id']) . '">'
                . '<input type="hidden" name="csrf" value="' . htmlspecialchars($req['csrf']) . '">'
                . '<button name="decision" value="allow" style="font-size:16px;padding:8px 18px">Continue with Microsoft</button> '
                . '<button name="decision" value="deny" style="font-size:16px;padding:8px 18px">Cancel</button></form>');

        case $path === '/authorize' && $method === 'POST':
            $id = (string) ($_POST['pending'] ?? '');
            if (!$oauth->checkConsent($id, (string) ($_POST['csrf'] ?? ''))) {
                oauthPage('Sign-in expired', '<p>Start again from your app.</p>', 400);
            }
            if (($_POST['decision'] ?? '') !== 'allow') {
                $to = $oauth->denyRedirect($id);
                header('Location: ' . ($to ?? $oauth->issuer()));
                exit;
            }
            header('Location: ' . $auth->authorizeUrl($id));
            exit;

        default:
            oauthJson(['error' => 'not_found'], 404);
    }
} catch (OAuthError $e) {
    if ($path === '/authorize') {
        oauthPage('Cannot connect', '<p>' . htmlspecialchars($e->getMessage()) . '</p>', $e->status);
    }
    oauthJson(['error' => $e->oauthCode, 'error_description' => $e->getMessage()], $e->status);
}
