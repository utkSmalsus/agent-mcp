<?php
declare(strict_types=1);

/**
 * Hybrid search helpers: merges the keyword ranking with one or more semantic (vector) rankings using
 * reciprocal-rank fusion, so exact words/ids still win and records worded differently but meaning the
 * same also surface.
 */
final class Hybrid
{
    private const RRF_K = 60;

    /** One record can be several chunk points; this is the identity they share. */
    public static function recordKey(array $payload): string
    {
        $id = $payload['sharePointItemId'] ?? $payload['taskId'] ?? $payload['meetingId'] ?? $payload['taskCode'] ?? $payload['title'] ?? $payload['projectName'] ?? ($payload['_qid'] ?? '');
        return ($payload['type'] ?? '') . '|' . $id;
    }

    /**
     * @param array<int, array> $keywordRanked payloads, best first (may be empty)
     * @param array<int, array<int, array>> $vectorLists one ranked payload list per semantic query
     * @return array<int, array> top $limit payloads, best first
     */
    public static function fuse(array $keywordRanked, array $vectorLists, int $limit, float $keywordWeight = 1.0, float $vectorWeight = 1.0): array
    {
        $scores = [];
        $payloads = [];
        $add = function (array $list, float $weight) use (&$scores, &$payloads) {
            $seen = [];
            $rank = 0;
            foreach ($list as $payload) {
                $key = self::recordKey($payload);
                if (isset($seen[$key])) {
                    continue; // a second chunk of a record already ranked
                }
                $seen[$key] = true;
                $rank++;
                $scores[$key] = ($scores[$key] ?? 0.0) + $weight / (self::RRF_K + $rank);
                $payloads[$key] ??= $payload; // keep the first (best) copy
            }
        };
        $add($keywordRanked, $keywordWeight);
        foreach ($vectorLists as $list) {
            $add($list, $vectorWeight);
        }
        arsort($scores);
        $out = [];
        foreach (array_slice(array_keys($scores), 0, $limit) as $key) {
            $out[] = $payloads[$key];
        }
        return $out;
    }
}
