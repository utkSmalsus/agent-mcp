<?php
declare(strict_types=1);

require_once __DIR__ . '/JsonStore.php';

final class OAuthError extends RuntimeException
{
    public function __construct(public string $oauthCode, string $description, public int $status = 400)
    {
        parent::__construct($description);
    }
}

/**
 * Minimal OAuth 2.1 authorization server for MCP apps (Claude, Codex, ChatGPT "add custom MCP"):
 * dynamic client registration, authorization code + PKCE (S256), rotating refresh tokens. The user
 * proves who they are with the existing Microsoft sign-in (TeamsAuth); apps never see Microsoft tokens.
 * Clients and tokens are public/opaque: only hashes are stored.
 */
final class McpOAuth
{
    public const ACCESS_TTL = 3600;
    public const REFRESH_TTL = 90 * 86400;
    private const CODE_TTL = 300;
    private const PENDING_TTL = 600;

    private JsonStore $store;

    public function __construct(private TeamsAuth $auth)
    {
        $this->store = new JsonStore($auth->storageDir() . '/oauth.json');
    }

    // ---- addresses -------------------------------------------------------------------------

    /** Folder URL with a lowercase scheme and host: apps normalise the host that way and reject an issuer that differs. */
    private function base(): string
    {
        $parts = parse_url(rtrim(dirname($this->auth->connectUrl()), '/'));
        return strtolower((string) $parts['scheme']) . '://' . strtolower((string) $parts['host'])
            . (isset($parts['port']) ? ':' . $parts['port'] : '') . ($parts['path'] ?? '');
    }

    public function issuer(): string
    {
        return $this->base() . '/oauth.php';
    }

    public function mcpUrl(): string
    {
        return $this->base() . '/index.php';
    }

    public function protectedResourceUrl(): string
    {
        return $this->issuer() . '/.well-known/oauth-protected-resource';
    }

    public function protectedResourceDoc(): array
    {
        return ['resource' => $this->mcpUrl(), 'authorization_servers' => [$this->issuer()], 'bearer_methods_supported' => ['header']];
    }

    public function serverMetadata(): array
    {
        return [
            'issuer' => $this->issuer(),
            'authorization_endpoint' => $this->issuer() . '/authorize',
            'token_endpoint' => $this->issuer() . '/token',
            'registration_endpoint' => $this->issuer() . '/register',
            'response_types_supported' => ['code'],
            'grant_types_supported' => ['authorization_code', 'refresh_token'],
            'code_challenge_methods_supported' => ['S256'],
            'token_endpoint_auth_methods_supported' => ['none'],
            'scopes_supported' => ['mcp'],
        ];
    }

    // ---- helpers ---------------------------------------------------------------------------

    private static function b64(string $raw): string
    {
        return rtrim(strtr(base64_encode($raw), '+/', '-_'), '=');
    }

    private static function unb64(string $s): string
    {
        return (string) base64_decode(strtr($s, '-_', '+/'), true);
    }

    private static function rand(): string
    {
        return self::b64(random_bytes(32));
    }

    private static function hashOf(string $secret): string
    {
        return hash('sha256', $secret);
    }

    private function prune(array &$data): void
    {
        $now = time();
        foreach (['pending', 'codes'] as $bucket) {
            foreach ($data[$bucket] ?? [] as $key => $row) {
                if (($row['exp'] ?? 0) < $now) {
                    unset($data[$bucket][$key]);
                }
            }
        }
        foreach ($data['sessions'] ?? [] as $key => $row) {
            if (($row['refreshExp'] ?? 0) < $now) {
                unset($data['sessions'][$key]);
            }
        }
    }

    // ---- clients (stateless: the client id carries its own signed redirect list) -----------

    public function registerClient(array $meta): array
    {
        $uris = array_values(array_filter((array) ($meta['redirect_uris'] ?? []), 'is_string'));
        if (!$uris || count($uris) > 8) {
            throw new OAuthError('invalid_redirect_uri', 'redirect_uris is required (1-8 entries)');
        }
        foreach ($uris as $uri) {
            $parts = parse_url($uri);
            $scheme = strtolower((string) ($parts['scheme'] ?? ''));
            $host = strtolower((string) ($parts['host'] ?? ''));
            $loopback = in_array($host, ['localhost', '127.0.0.1', '[::1]', '::1'], true);
            $ok = $scheme === 'https' || ($scheme === 'http' && $loopback)
                || (!in_array($scheme, ['', 'http', 'javascript', 'data', 'file', 'vbscript'], true));
            if (!$ok || isset($parts['fragment'])) {
                throw new OAuthError('invalid_redirect_uri', 'Unsupported redirect URI: ' . $uri);
            }
        }
        $name = mb_substr(trim((string) ($meta['client_name'] ?? 'MCP app')), 0, 80) ?: 'MCP app';
        $blob = self::b64(json_encode(['u' => $uris, 'n' => $name, 't' => time()]));
        return [
            'client_id' => $blob . '.' . $this->auth->hmac('client|' . $blob),
            'client_id_issued_at' => time(),
            'client_name' => $name,
            'redirect_uris' => $uris,
            'token_endpoint_auth_method' => 'none',
            'grant_types' => ['authorization_code', 'refresh_token'],
            'response_types' => ['code'],
        ];
    }

    /** @return array{u:string[],n:string}|null */
    public function client(string $clientId): ?array
    {
        [$blob, $mac] = array_pad(explode('.', $clientId, 2), 2, '');
        if ($blob === '' || !hash_equals($this->auth->hmac('client|' . $blob), $mac)) {
            return null;
        }
        $data = json_decode(self::unb64($blob), true);
        return is_array($data) && !empty($data['u']) ? $data : null;
    }

    // ---- authorization request -------------------------------------------------------------

    /** Validates an /authorize request and stores it until the user consents. @return array{id:string,csrf:string,clientName:string,redirectHost:string} */
    public function startAuthorization(array $q): array
    {
        $client = $this->client((string) ($q['client_id'] ?? ''));
        $redirect = (string) ($q['redirect_uri'] ?? '');
        if ($client === null || !in_array($redirect, $client['u'], true)) {
            throw new OAuthError('invalid_request', 'Unknown app or redirect address. Add the MCP server again in your app.');
        }
        if (($q['response_type'] ?? '') !== 'code') {
            throw new OAuthError('unsupported_response_type', 'Only response_type=code is supported.');
        }
        if (($q['code_challenge_method'] ?? '') !== 'S256' || ($q['code_challenge'] ?? '') === '') {
            throw new OAuthError('invalid_request', 'PKCE (code_challenge with S256) is required.');
        }
        $id = self::rand();
        $csrf = self::rand();
        $this->store->mutate(function (array &$data) use ($id, $csrf, $q, $redirect) {
            $this->prune($data);
            $data['pending'][$id] = [
                'clientId' => $q['client_id'], 'redirectUri' => $redirect, 'state' => (string) ($q['state'] ?? ''),
                'challenge' => (string) $q['code_challenge'], 'csrf' => $csrf, 'exp' => time() + self::PENDING_TTL,
            ];
        });
        return ['id' => $id, 'csrf' => $csrf, 'clientName' => $client['n'], 'redirectHost' => (string) (parse_url($redirect, PHP_URL_HOST) ?: $redirect)];
    }

    /** @return array{clientName:string,redirectHost:string,csrf:string}|null */
    public function pendingInfo(string $id): ?array
    {
        $row = $this->store->mutate(fn(array &$d) => $d['pending'][$id] ?? null);
        if (!$row || $row['exp'] < time()) {
            return null;
        }
        $client = $this->client($row['clientId']);
        return ['clientName' => $client['n'] ?? 'MCP app', 'redirectHost' => (string) (parse_url($row['redirectUri'], PHP_URL_HOST) ?: $row['redirectUri']), 'csrf' => $row['csrf']];
    }

    public function checkConsent(string $id, string $csrf): bool
    {
        $info = $this->pendingInfo($id);
        return $info !== null && hash_equals($info['csrf'], $csrf);
    }

    /** Where to send the browser when the user says no. */
    public function denyRedirect(string $id): ?string
    {
        $row = $this->store->mutate(function (array &$d) use ($id) {
            $r = $d['pending'][$id] ?? null;
            unset($d['pending'][$id]);
            return $r;
        });
        return $row ? $this->redirectWith($row['redirectUri'], ['error' => 'access_denied', 'state' => $row['state']]) : null;
    }

    private function redirectWith(string $uri, array $params): string
    {
        $params = array_filter($params, fn($v) => $v !== '' && $v !== null);
        return $uri . (str_contains($uri, '?') ? '&' : '?') . http_build_query($params);
    }

    /** After Microsoft sign-in: issue a one-time code and return the app's redirect address. */
    public function completeAuthorization(string $pendingId, string $email, string $name): string
    {
        if (!$this->auth->isEmailAllowed($email)) {
            throw new RuntimeException("$email is not on the allowed list for this MCP. Ask an admin to add it.");
        }
        $code = self::rand();
        $row = $this->store->mutate(function (array &$d) use ($pendingId, $code, $email, $name) {
            $this->prune($d);
            $r = $d['pending'][$pendingId] ?? null;
            if (!$r) {
                return null;
            }
            unset($d['pending'][$pendingId]);
            $d['codes'][self::hashOf($code)] = $r + ['email' => $email, 'name' => $name];
            $d['codes'][self::hashOf($code)]['exp'] = time() + self::CODE_TTL;
            return $r;
        });
        if (!$row) {
            throw new RuntimeException('This sign-in request expired. Start again from your app.');
        }
        return $this->redirectWith($row['redirectUri'], ['code' => $code, 'state' => $row['state']]);
    }

    // ---- token endpoint --------------------------------------------------------------------

    public function token(array $p): array
    {
        return match ($p['grant_type'] ?? '') {
            'authorization_code' => $this->exchangeCode($p),
            'refresh_token' => $this->refresh($p),
            default => throw new OAuthError('unsupported_grant_type', 'Use authorization_code or refresh_token.'),
        };
    }

    private function exchangeCode(array $p): array
    {
        $codeHash = self::hashOf((string) ($p['code'] ?? ''));
        $row = $this->store->mutate(function (array &$d) use ($codeHash) {
            $this->prune($d);
            $r = $d['codes'][$codeHash] ?? null;
            unset($d['codes'][$codeHash]); // one use only
            return $r;
        });
        if (!$row) {
            throw new OAuthError('invalid_grant', 'Code is invalid, expired or already used.');
        }
        $challenge = self::b64(hash('sha256', (string) ($p['code_verifier'] ?? ''), true));
        if (($p['client_id'] ?? '') !== $row['clientId'] || ($p['redirect_uri'] ?? $row['redirectUri']) !== $row['redirectUri']
            || !hash_equals((string) $row['challenge'], $challenge)) {
            throw new OAuthError('invalid_grant', 'Client, redirect address or PKCE verifier does not match.');
        }
        return $this->newSession($row['email'], $row['name'], $row['clientId']);
    }

    private function refresh(array $p): array
    {
        $hash = self::hashOf((string) ($p['refresh_token'] ?? ''));
        $session = $this->store->mutate(function (array &$d) use ($hash) {
            $this->prune($d);
            foreach ($d['sessions'] ?? [] as $id => $s) {
                if (hash_equals($s['refreshHash'], $hash)) {
                    unset($d['sessions'][$id]); // rotated: the old pair stops working
                    return $s;
                }
            }
            return null;
        });
        if (!$session || ($p['client_id'] ?? $session['clientId']) !== $session['clientId'] || !$this->auth->isEmailAllowed($session['email'])) {
            throw new OAuthError('invalid_grant', 'Refresh token is invalid or expired. Sign in again.');
        }
        return $this->newSession($session['email'], $session['name'], $session['clientId']);
    }

    private function newSession(string $email, string $name, string $clientId): array
    {
        $access = 'mcpa_' . self::rand();
        $refresh = 'mcpr_' . self::rand();
        $this->store->mutate(function (array &$d) use ($access, $refresh, $email, $name, $clientId) {
            $d['sessions'][self::rand()] = [
                'email' => $email, 'name' => $name, 'clientId' => $clientId,
                'accessHash' => self::hashOf($access), 'accessExp' => time() + self::ACCESS_TTL,
                'refreshHash' => self::hashOf($refresh), 'refreshExp' => time() + self::REFRESH_TTL,
            ];
        });
        return ['access_token' => $access, 'token_type' => 'Bearer', 'expires_in' => self::ACCESS_TTL, 'refresh_token' => $refresh, 'scope' => 'mcp'];
    }

    // ---- per request -----------------------------------------------------------------------

    /** @return array{email:string,name:string}|null */
    public function findByAccessToken(string $token): ?array
    {
        if (!str_starts_with($token, 'mcpa_')) {
            return null;
        }
        $hash = self::hashOf($token);
        $found = $this->store->mutate(function (array &$d) use ($hash) {
            foreach ($d['sessions'] ?? [] as $s) {
                if (hash_equals($s['accessHash'], $hash)) {
                    return $s;
                }
            }
            return null;
        });
        if (!$found || $found['accessExp'] < time() || !$this->auth->isEmailAllowed($found['email'])) {
            return null;
        }
        return ['email' => $found['email'], 'name' => $found['name']];
    }
}
