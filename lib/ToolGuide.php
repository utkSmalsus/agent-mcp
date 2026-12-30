<?php
/** Read-only search over the tool_knowledge collection (how each HHHH tool works). Same embedding model as the main collection. */
final class ToolGuide
{
    private string $url;
    private ?string $apiKey;
    private string $collection;

    public function __construct(array $config)
    {
        $this->url = $config['qdrant']['url'];
        $this->apiKey = $config['qdrant']['apiKey'];
        $this->collection = $config['toolKnowledge']['collection'] ?? 'tool_knowledge';
    }

    private function headers(): array
    {
        return $this->apiKey ? ['api-key' => $this->apiKey] : [];
    }

    /** Builds the Qdrant filter for an optional app / tool name (exact keyword match). */
    public static function filter(?string $app, ?string $tool): ?array
    {
        $must = [];
        foreach (['app' => $app, 'tool' => $tool] as $key => $value) {
            if (trim((string) $value) !== '') {
                $must[] = ['key' => $key, 'match' => ['value' => trim((string) $value)]];
            }
        }
        return $must ? ['must' => $must] : null;
    }

    /** @return array[] best chunks: tool, feature, section, text, file, score */
    public function search(array $vector, int $limit, ?string $app = null, ?string $tool = null): array
    {
        $body = ['vector' => $vector, 'limit' => max(1, min(12, $limit)), 'with_payload' => true, 'with_vector' => false];
        if ($f = self::filter($app, $tool)) {
            $body['filter'] = $f;
        }
        $res = Http::postJson("{$this->url}/collections/{$this->collection}/points/search", $this->headers(), $body, 30);
        if ($res['status'] === 404) {
            return [];
        }
        if ($res['status'] !== 200) {
            throw new RuntimeException("Tool knowledge search failed: {$res['status']} " . substr($res['raw'], 0, 200));
        }
        return array_map(fn($h) => [
            'app' => $h['payload']['app'] ?? null, 'tool' => $h['payload']['tool'] ?? null, 'feature' => $h['payload']['feature'] ?? null,
            'section' => $h['payload']['section'] ?? null, 'text' => $h['payload']['text'] ?? '', 'file' => $h['payload']['file'] ?? null,
            'score' => round((float) ($h['score'] ?? 0), 3),
        ], $res['body']['result'] ?? []);
    }
}
