<?php
declare(strict_types=1);

require_once __DIR__ . '/Http.php';

/**
 * Turns text into vectors for semantic search by calling the embedding service's /api/embed on our own
 * server (Qwen3-Embedding). Every failure returns null so callers fall back to keyword search: an
 * outage of that service must never break the tools.
 */
final class Embedder
{
    private ?string $url;
    private ?string $key;
    private int $timeout;

    public function __construct(array $config, int $timeoutSeconds = 45)
    {
        $this->url = isset($config['embed']['url']) && $config['embed']['url'] ? rtrim((string) $config['embed']['url'], '/') : null;
        $this->key = $config['embed']['key'] ?? null;
        $this->timeout = $timeoutSeconds;
    }

    public function isConfigured(): bool
    {
        return $this->url !== null && !empty($this->key);
    }

    /**
     * @param string[] $texts
     * @param string $type 'query' for a search question (the model adds its search instruction), 'document' for stored text
     * @return ?array<int, float[]> one vector per text, same order; null when unavailable
     */
    public function embed(array $texts, string $type = 'document'): ?array
    {
        $texts = array_values(array_filter(array_map(fn($t) => trim((string) $t), $texts), fn($t) => $t !== ''));
        if (!$texts || !$this->isConfigured()) {
            return null;
        }
        try {
            $res = Http::postJson("{$this->url}/api/embed", ['x-embed-key' => (string) $this->key], ['texts' => $texts, 'type' => $type], $this->timeout);
        } catch (Throwable $e) {
            error_log('Embedder: ' . $e->getMessage());
            return null;
        }
        $vectors = $res['body']['vectors'] ?? null;
        if ($res['status'] !== 200 || !is_array($vectors) || count($vectors) !== count($texts)) {
            error_log('Embedder: unexpected response ' . $res['status'] . ' ' . substr($res['raw'], 0, 200));
            return null;
        }
        return $vectors;
    }

    /**
     * A transcript is long and covers several topics, so it is cut into up to $parts evenly spread pieces
     * (each at most $chars long); every piece is searched on its own and the results are merged.
     *
     * @return string[]
     */
    public static function samplePieces(string $text, int $parts = 3, int $chars = 1500): array
    {
        $text = trim(preg_replace('/\s+/', ' ', $text) ?? $text);
        $length = mb_strlen($text);
        if ($length <= $chars) {
            return $text === '' ? [] : [$text];
        }
        $pieceCount = min($parts, (int) ceil($length / $chars));
        $step = (int) floor($length / $pieceCount);
        $pieces = [];
        for ($i = 0; $i < $pieceCount; $i++) {
            $pieces[] = mb_substr($text, $i * $step, $chars);
        }
        return $pieces;
    }
}
