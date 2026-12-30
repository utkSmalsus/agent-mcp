<?php
declare(strict_types=1);

require_once __DIR__ . '/JsonStore.php';

/**
 * The preview -> confirm mechanism shared by the creating tools: a confirm token is the HMAC of the exact details + the person + an
 * expiry (15 minutes); it works once. Nothing here writes to SharePoint.
 */
final class ConfirmedWrite
{
    public const SECONDS = 900;

    public function __construct(private string $storeDir, private string $hmacKey, private string $name)
    {
    }

    private function sign(array $signed, string $email, int $exp): string
    {
        return hash_hmac('sha256', $this->name . '|' . json_encode($signed, JSON_UNESCAPED_UNICODE) . '|' . $email . '|' . $exp, $this->hmacKey);
    }

    public function token(array $signed, string $email): string
    {
        $exp = time() + self::SECONDS;
        return $exp . '.' . $this->sign($signed, $email, $exp);
    }

    /** @return string the signature (used as the one-use key) */
    public function verify(string $token, array $signed, string $email): string
    {
        if (!preg_match('/^(\d+)\.([a-f0-9]{64})$/', $token, $m)) {
            throw new RuntimeException('confirmToken is not valid. Call the tool without it first to get a preview.');
        }
        if ((int) $m[1] < time()) {
            throw new RuntimeException('confirmToken expired (15 minutes). Call the tool again without it to get a new preview. Nothing was created.');
        }
        if (!hash_equals($this->sign($signed, $email, (int) $m[1]), $m[2])) {
            throw new RuntimeException('The details differ from the preview that was confirmed (or something changed in SharePoint meanwhile). Call the tool again without confirmToken. Nothing was created.');
        }
        return $m[2];
    }

    /** Runs $write once per token; a used token is refused. */
    public function once(string $sig, callable $write)
    {
        $store = new JsonStore($this->storeDir . '/created-' . $this->name . '.json');
        $already = $store->mutate(function (array &$d) use ($sig) {
            if (isset($d[$sig])) {
                return $d[$sig];
            }
            $d[$sig] = 'pending';
            return null;
        });
        if ($already !== null) {
            throw new RuntimeException($already === 'pending' ? 'This confirmation was already used. Nothing new was created.' : "This confirmation was already used (item $already). Nothing new was created.");
        }
        try {
            $res = $write();
        } catch (Throwable $e) {
            $store->mutate(function (array &$d) use ($sig) { unset($d[$sig]); });
            throw $e;
        }
        $store->mutate(function (array &$d) use ($sig, $res) { $d[$sig] = (string) ($res['id'] ?? 'done'); });
        return $res;
    }

    public function log(string $line): void
    {
        @file_put_contents($this->storeDir . '/create_' . $this->name . '.log', gmdate('c') . ' ' . $line . "\n", FILE_APPEND | LOCK_EX);
    }
}
