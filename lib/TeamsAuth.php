<?php
declare(strict_types=1);

require_once __DIR__ . '/Http.php';

/**
 * Per-user Microsoft sign-in for the Teams chat tools. Each person signs in once at connect.php
 * (authorization-code flow, delegated Chat.Read, its own Entra app); the server keeps
 * their refresh token encrypted and hands back a personal MCP token. Every Teams call then runs
 * AS that user, so Graph itself only returns chats that person is in.
 */
final class TeamsAuth
{
    public const SCOPES = 'offline_access Chat.Read User.Read';
    private const STATE_COOKIE = 'hhhh_mcp_state';

    private array $app;
    private array $cfg;

    public function __construct(array $config)
    {
        $this->cfg = $config['teams'] ?? [];
        // Prefer a dedicated Entra app for the Teams sign-in; fall back to the SharePoint app.
        $this->app = [
            'tenantId' => $this->cfg['tenantId'] ?? $config['sharepoint']['tenantId'] ?? null,
            'clientId' => $this->cfg['clientId'] ?? $config['sharepoint']['clientId'] ?? null,
            'clientSecret' => $this->cfg['clientSecret'] ?? $config['sharepoint']['clientSecret'] ?? null,
        ];
    }

    public function isConfigured(): bool
    {
        return !empty($this->app['tenantId']) && !empty($this->app['clientId']) && !empty($this->app['clientSecret'])
            && !empty($this->cfg['redirectUri']) && strlen($this->key()) === 32
            && !empty($this->allowedEmails());
    }

    /** @return string[] lowercase; connecting is refused unless the email is listed. */
    private function allowedEmails(): array
    {
        return array_values(array_filter(array_map(
            fn($e) => strtolower(trim((string) $e)),
            (array) ($this->cfg['allowedEmails'] ?? [])
        )));
    }

    private function key(): string
    {
        return (string) base64_decode((string) ($this->cfg['encryptionKey'] ?? ''), true);
    }

    /** Folder that holds all server-side sign-in state (web access is blocked there). */
    public function storageDir(): string
    {
        $dir = (string) ($this->cfg['storageDir'] ?? (dirname(__DIR__) . '/storage'));
        $this->storageFile(); // creates the folder and its .htaccess
        return $dir;
    }

    public function hmac(string $data): string
    {
        return hash_hmac('sha256', $data, $this->key());
    }

    public function isEmailAllowed(string $email): bool
    {
        return in_array(strtolower(trim($email)), $this->allowedEmails(), true);
    }

    public function connectUrl(): string
    {
        return (string) ($this->cfg['redirectUri'] ?? '');
    }

    public function mcpUrl(): string
    {
        return str_replace('connect.php', 'index.php', $this->connectUrl());
    }

    private function tokenEndpoint(): string
    {
        return 'https://login.microsoftonline.com/' . rawurlencode((string) $this->app['tenantId']) . '/oauth2/v2.0/token';
    }

    // ---- encryption / storage -------------------------------------------------------------

    private function encrypt(string $plain): string
    {
        $iv = random_bytes(12);
        $tag = '';
        $cipher = openssl_encrypt($plain, 'aes-256-gcm', $this->key(), OPENSSL_RAW_DATA, $iv, $tag);
        return base64_encode($iv . $tag . $cipher);
    }

    private function decrypt(string $blob): string
    {
        $raw = (string) base64_decode($blob, true);
        $plain = openssl_decrypt(substr($raw, 28), 'aes-256-gcm', $this->key(), OPENSSL_RAW_DATA, substr($raw, 0, 12), substr($raw, 12, 16));
        if ($plain === false) {
            throw new RuntimeException('Stored Microsoft sign-in could not be decrypted — reconnect at ' . $this->connectUrl());
        }
        return $plain;
    }

    private function storageFile(): string
    {
        $dir = (string) ($this->cfg['storageDir'] ?? (dirname(__DIR__) . '/storage'));
        if (!is_dir($dir)) {
            mkdir($dir, 0700, true);
        }
        $htaccess = $dir . '/.htaccess';
        if (!is_file($htaccess)) {
            file_put_contents($htaccess, "Require all denied\nDeny from all\n");
        }
        return $dir . '/teams_users.json';
    }

    /** Runs $fn(array &$users) under an exclusive lock and saves whatever it leaves behind. */
    private function mutate(callable $fn)
    {
        $fh = fopen($this->storageFile(), 'c+');
        flock($fh, LOCK_EX);
        $users = json_decode((string) stream_get_contents($fh), true) ?: [];
        $result = $fn($users);
        ftruncate($fh, 0);
        rewind($fh);
        fwrite($fh, json_encode($users, JSON_PRETTY_PRINT));
        fflush($fh);
        flock($fh, LOCK_UN);
        fclose($fh);
        return $result;
    }

    private function readUsers(): array
    {
        return $this->mutate(fn(array &$users) => $users);
    }

    // ---- sign-in ---------------------------------------------------------------------------

    private function sign(string $nonce): string
    {
        return hash_hmac('sha256', $nonce, $this->key());
    }

    /** Sets the CSRF cookie and returns the Microsoft sign-in URL. $pendingId links an app's OAuth request. */
    public function authorizeUrl(string $pendingId = ''): string
    {
        $nonce = bin2hex(random_bytes(16));
        setcookie(self::STATE_COOKIE, $nonce, [
            'expires' => time() + 600, 'path' => '/', 'secure' => true, 'httponly' => true, 'samesite' => 'Lax',
        ]);
        return 'https://login.microsoftonline.com/' . rawurlencode((string) $this->app['tenantId']) . '/oauth2/v2.0/authorize?' . http_build_query([
            'client_id' => $this->app['clientId'],
            'response_type' => 'code',
            'redirect_uri' => $this->cfg['redirectUri'],
            'response_mode' => 'query',
            'scope' => self::SCOPES,
            'state' => $nonce . '.' . $this->sign($nonce . '|' . $pendingId) . '.' . $pendingId,
            'prompt' => 'select_account',
        ]);
    }

    /** @return array{email:string,name:string,token:?string,pendingId:?string} */
    public function handleCallback(array $query): array
    {
        if (!empty($query['error'])) {
            throw new RuntimeException('Microsoft sign-in failed: ' . ($query['error_description'] ?? $query['error']));
        }
        [$nonce, $mac, $pendingId] = array_pad(explode('.', (string) ($query['state'] ?? ''), 3), 3, '');
        $cookie = (string) ($_COOKIE[self::STATE_COOKIE] ?? '');
        if ($nonce === '' || !hash_equals($this->sign($nonce . '|' . $pendingId), $mac) || !hash_equals($nonce, $cookie)) {
            throw new RuntimeException('Sign-in session expired or invalid. Start again from the connect link.');
        }
        setcookie(self::STATE_COOKIE, '', ['expires' => 1, 'path' => '/', 'secure' => true, 'httponly' => true, 'samesite' => 'Lax']);

        $tokens = $this->tokenRequest([
            'grant_type' => 'authorization_code',
            'code' => (string) ($query['code'] ?? ''),
            'redirect_uri' => $this->cfg['redirectUri'],
        ]);
        $me = Http::request('GET', 'https://graph.microsoft.com/v1.0/me?$select=displayName,mail,userPrincipalName', [
            'Authorization' => 'Bearer ' . $tokens['access_token'],
        ]);
        $email = strtolower(trim((string) ($me['body']['mail'] ?? $me['body']['userPrincipalName'] ?? '')));
        if ($email === '') {
            throw new RuntimeException('Could not read your Microsoft account email.');
        }
        if (!in_array($email, $this->allowedEmails(), true)) {
            throw new RuntimeException("$email is not on the allowed list for this MCP. Ask an admin to add it.");
        }

        // Connected through an app's sign-in (OAuth): keep the Microsoft login, no personal token.
        $token = $pendingId === '' ? 'hhhh_' . bin2hex(random_bytes(24)) : null;
        $name = (string) ($me['body']['displayName'] ?? $email);
        $this->mutate(function (array &$users) use ($email, $name, $token, $tokens) {
            $record = ($users[$email] ?? []) + ['tokenHash' => ''];
            $record['email'] = $email;
            $record['name'] = $name;
            $record['refreshToken'] = $this->encrypt((string) $tokens['refresh_token']);
            $record['connectedAt'] = gmdate('c');
            if ($token !== null) {
                $record['tokenHash'] = hash('sha256', $token);
            }
            $users[$email] = $record;
        });
        return ['email' => $email, 'name' => $name, 'token' => $token, 'pendingId' => $pendingId !== '' ? $pendingId : null];
    }

    private function tokenRequest(array $fields): array
    {
        $res = Http::postForm($this->tokenEndpoint(), [], $fields + [
            'client_id' => $this->app['clientId'],
            'client_secret' => $this->app['clientSecret'],
            'scope' => self::SCOPES,
        ]);
        if ($res['status'] >= 400 || empty($res['body']['access_token'])) {
            throw new RuntimeException('Microsoft token request failed: ' . ($res['body']['error_description'] ?? $res['body']['error'] ?? 'HTTP ' . $res['status']));
        }
        return $res['body'];
    }

    // ---- per request -----------------------------------------------------------------------

    /** @return array{email:string,name:string}|null the user a personal MCP token belongs to */
    public function findByMcpToken(string $provided): ?array
    {
        if (!str_starts_with($provided, 'hhhh_') || !$this->isConfigured()) {
            return null;
        }
        $hash = hash('sha256', $provided);
        foreach ($this->readUsers() as $user) {
            if (($user['tokenHash'] ?? '') !== '' && hash_equals((string) $user['tokenHash'], $hash)) {
                // A person removed from the allowed list loses their personal token too.
                if (!$this->isEmailAllowed((string) ($user['email'] ?? ''))) {
                    return null;
                }
                return ['email' => $user['email'], 'name' => $user['name'] ?? $user['email']];
            }
        }
        return null;
    }

    /** Fresh delegated access token for this user (refresh tokens rotate, so the new one is saved). */
    public function accessTokenFor(string $email): string
    {
        $user = $this->readUsers()[$email] ?? null;
        if (!$user) {
            throw new RuntimeException('No Microsoft sign-in stored for you. Connect at ' . $this->connectUrl());
        }
        try {
            $tokens = $this->tokenRequest([
                'grant_type' => 'refresh_token',
                'refresh_token' => $this->decrypt((string) $user['refreshToken']),
            ]);
        } catch (RuntimeException $e) {
            throw new RuntimeException('Your Microsoft sign-in expired or was revoked. Reconnect at ' . $this->connectUrl() . ' (' . $e->getMessage() . ')');
        }
        if (!empty($tokens['refresh_token'])) {
            $this->mutate(function (array &$users) use ($email, $tokens) {
                if (isset($users[$email])) {
                    $users[$email]['refreshToken'] = $this->encrypt((string) $tokens['refresh_token']);
                }
            });
        }
        return (string) $tokens['access_token'];
    }
}
