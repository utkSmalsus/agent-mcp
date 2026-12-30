<?php
declare(strict_types=1);

/**
 * Ported from HHHHAgent's src/utils/textMatch.js (queryTokens/scoreRecordMatch/bm25Score) —
 * keyword/BM25-only, no vector search. This is the whole point of this file: dogado (shared PHP
 * hosting) cannot reach Ollama to embed a query, so there is no semantic-similarity path available
 * here at all — every match below is plain text/keyword matching against the transcript. A related
 * meeting or task worded very differently from the transcript can be missed; a true semantic match
 * only exists in the Node MCP server (knowledgeServer.js), which has real Ollama access.
 */
final class TextMatch
{
    private static array $stopWords = [
        'the', 'and', 'for', 'with', 'from', 'this', 'that', 'what', 'when', 'where',
        'give', 'show', 'tell', 'latest', 'update', 'how', 'many', 'much', 'does',
        'have', 'has', 'are', 'was', 'were', 'about', 'please', 'summary', 'related',
        'over', 'under', 'into', 'using', 'been', 'made', 'our', 'your',
    ];

    private static array $typeWords = [
        'portfolio' => 'portfolio', 'portfolios' => 'portfolio',
        'project' => 'project', 'projects' => 'project',
        'task' => 'task', 'tasks' => 'task',
        'timeentry' => 'timeentry', 'timeentries' => 'timeentry',
        'timesheet' => 'timeentry', 'timesheets' => 'timeentry',
        'meeting' => 'meeting', 'meetings' => 'meeting',
    ];

    // Words that describe the KIND of work in an action item, not WHICH tool/project it belongs to.
    // They are rare in container titles ("Jour Fix") so IDF alone would reward them — confirmed
    // live: "Fix OMT bugs ..." ranked "Jour Fix - Smart Administration" above the OMT portfolio.
    private const GENERIC_WORK_WORDS = [
        'fix', 'fixes', 'fixing', 'bug', 'bugs', 'issue', 'issues', 'raised', 'improvement', 'improvements',
        'compare', 'comparison', 'gap', 'quality', 'speed', 'test', 'testing', 'add', 'update', 'create',
        'check', 'review', 'deploy', 'deployment', 'implement', 'prepare', 'complete', 'resolve', 'make',
        'need', 'needs', 'starting', 'ensure', 'verify', 'validate', 'regression',
    ];

    public static function normalizeText(?string $value): string
    {
        $value = strtolower((string) $value);
        $value = preg_replace('/&[#a-z0-9]+;/i', ' ', $value) ?? $value;
        $value = preg_replace('/[^a-z0-9]+/i', ' ', $value) ?? $value;
        $value = preg_replace('/\s+/', ' ', $value) ?? $value;
        return trim($value);
    }

    /**
     * @return string[] unique tokens, in first-seen order, scanned across the WHOLE text (not just
     *   its start) — a transcript's important topic can be discussed anywhere in it, not only in
     *   its first N characters. $maxTokens caps the UNIQUE vocabulary size (a safety net for a
     *   pathologically long/diverse document), not a position cutoff — natural language redundancy
     *   already keeps real transcripts' unique-word count far below this for any realistic length.
     */
    public static function queryTokens(string $question, int $maxTokens = 300): array
    {
        $words = explode(' ', self::normalizeText($question));
        $seen = [];
        foreach ($words as $word) {
            if (strlen($word) > 2 && !in_array($word, self::$stopWords, true)) {
                $seen[$word] = true;
            }
        }
        // A real VTT transcript is full of timestamp fragments (e.g. "00:00:04.449" → "449" once
        // punctuation is stripped) — confirmed live, this crashes rankByRelevance() on any real
        // transcript: PHP silently casts a purely-numeric string array key (like "449") to an int,
        // so array_keys() below hands back int(449) instead of "449", which bm25Score() then feeds
        // to preg_quote() — a TypeError in PHP 8+, since preg_quote() requires a string. strval()
        // restores the string type these callers actually need.
        return array_map('strval', array_slice(array_keys($seen), 0, $maxTokens));
    }

    /** @return string[] */
    public static function extractKeywords(string $question, int $maxTokens = 300): array
    {
        $acronyms = array_values(array_unique(array_map(
            'strtolower',
            array_filter(
                preg_match_all('/\b[A-Z0-9]{2,}\b/', $question, $m) ? $m[0] : [],
                fn($w) => !in_array(strtolower($w), self::$stopWords, true)
            )
        )));
        $tokens = array_filter(self::queryTokens($question, $maxTokens), fn($t) => !isset(self::$typeWords[$t]));
        return array_values(array_unique([...$acronyms, ...$tokens]));
    }

    public static function recordSearchText(array $payload): string
    {
        return self::normalizeText(implode(' ', array_filter([
            $payload['title'] ?? null,
            $payload['projectName'] ?? null,
            $payload['portfolioName'] ?? null,
            $payload['hierarchyPath'] ?? null,
            $payload['itemType'] ?? null,
            $payload['taskId'] ?? null,
            $payload['taskCode'] ?? null,
            $payload['authorName'] ?? null,
            $payload['type'] ?? null,
            $payload['text'] ?? null,
            $payload['sharePointItemId'] ?? null,
        ], fn($v) => $v !== null && $v !== '')));
    }

    /**
     * Title words as a set (plus a trailing-"s"-stripped form, so "bugs"/"bug" and "timesheets"/
     * "timesheet" still meet). WHOLE-word, not substring: "fix" must not hit "Fixing"/"Fixes" and
     * "smart" must not hit "Smartsearch" — those incidental hits let generic words outrank the one
     * distinctive tool name (confirmed live: a query about "OMT" bugs never returned the OMT
     * portfolio; "Gruene ... Bug fixing" and "Design Fixes" outranked it).
     * @return array<string,true>
     */
    public static function titleWordSet(string $normalizedTitle): array
    {
        $set = [];
        foreach (explode(' ', $normalizedTitle) as $w) {
            if ($w === '') {
                continue;
            }
            $set[$w] = true;
            if (strlen($w) > 3 && str_ends_with($w, 's')) {
                $set[substr($w, 0, -1)] = true;
            }
        }
        return $set;
    }

    private static function titleHasWord(array $titleSet, string $keyword): bool
    {
        return isset($titleSet[$keyword])
            || (strlen($keyword) > 3 && str_ends_with($keyword, 's') && isset($titleSet[substr($keyword, 0, -1)]));
    }

    /**
     * @param string[] $keywords precomputed via extractKeywords($query) ONCE by the caller.
     * @param array<string,true> $titleSet titleWordSet() of this record's title/projectName
     * @param array<string,float> $idf keyword => rarity weight across ALL ranked titles (see
     *   rankByRelevance), so a rare, distinctive keyword ("omt") outweighs several common ones
     *   ("fix", "bugs", "search"). Previously every keyword counted the same.
     * @param float $denom sum of the query's top-5 idf weights — the scale a "strong" title match
     *   is measured against, independent of how many keywords the query has (a whole transcript
     *   has hundreds).
     * @return array{score: float, matchReason: string}
     */
    public static function scoreRecordMatch(array $keywords, array $payload, array $titleSet, array $idf, float $denom): array
    {
        if (!$keywords || $denom <= 0) {
            return ['score' => 0.1, 'matchReason' => 'broad_query'];
        }

        $text = self::recordSearchText($payload);
        $description = self::normalizeText($payload['text'] ?? '');

        $titleW = 0.0;
        $textW = 0.0;
        foreach ($keywords as $k) {
            $w = $idf[$k] ?? 1.0;
            if (self::titleHasWord($titleSet, $k)) {
                $titleW += $w;
            }
            if (str_contains($description, $k) || str_contains($text, $k)) {
                $textW += $w;
            }
        }

        $score = 0.0;
        $reasons = [];
        if ($titleW > 0) {
            // 0.3 floor keeps any real title hit above rankByRelevance's cutoff; the rest scales
            // with how rare the matched words are.
            $score += 0.3 + 1.2 * min(1.0, $titleW / $denom);
            $reasons[] = 'title_weighted';
        }
        if ($textW > 0) {
            $score += 0.3 * min(1.0, $textW / $denom);
            $reasons[] = 'text_weighted';
        }

        return ['score' => $score, 'matchReason' => $reasons ? implode(',', $reasons) : 'weak'];
    }

    /**
     * Simple BM25-style score over a document string, same formula as bm25Score() in textMatch.js.
     * @param string[] $qTerms precomputed via queryTokens($query) ONCE by the caller — see
     *   scoreRecordMatch()'s own comment for why this must not be re-derived per record.
     */
    public static function bm25Score(array $qTerms, string $document, float $avgLen = 200, float $k1 = 1.2, float $b = 0.75): float
    {
        if (!$qTerms) {
            return 0.0;
        }

        $doc = self::normalizeText($document);
        $docLen = max(1, count(array_filter(explode(' ', $doc))));
        $score = 0.0;

        foreach ($qTerms as $term) {
            $pattern = '/\b' . preg_quote($term, '/') . '\b/';
            $tf = preg_match_all($pattern, $doc);
            if (!$tf) {
                continue;
            }
            $idf = log(1 + 1 / (0.5 + $tf));
            $denom = $tf + $k1 * (1 - $b + ($b * $docLen) / $avgLen);
            $score += $idf * (($tf * ($k1 + 1)) / $denom);
        }

        return $score;
    }

    /**
     * Ranks $payloads against $query by combined keyword+BM25 score, descending, top $limit.
     * Tokenizes $query exactly ONCE here, then reuses the result for every record — see
     * scoreRecordMatch()'s comment for why this matters at transcript length.
     */
    public static function rankByRelevance(string $query, array $payloads, int $limit): array
    {
        $keywords = self::extractKeywords($query);
        $qTerms = self::queryTokens($query);

        // Title word sets once per record, then document frequency per keyword over all of them.
        $titleSets = [];
        $df = array_fill_keys($keywords, 0);
        foreach ($payloads as $i => $payload) {
            $set = self::titleWordSet(self::normalizeText($payload['projectName'] ?? $payload['title'] ?? ''));
            $titleSets[$i] = $set;
            foreach ($keywords as $k) {
                if (self::titleHasWord($set, $k)) {
                    $df[$k]++;
                }
            }
        }
        $n = max(1, count($payloads));
        $idf = [];
        foreach ($keywords as $k) {
            $idf[$k] = log(1 + $n / (1 + $df[$k]));
        }
        // Tool names written as acronyms in the query (OMT, MCP) are the strongest signal of which
        // product an item belongs to; generic work verbs are the weakest.
        preg_match_all('/\b(?=[A-Z0-9]*[A-Z])[A-Z0-9]{2,}\b/', $query, $acr);
        $acronyms = array_map('strtolower', $acr[0]);
        foreach ($idf as $k => $w) {
            if (in_array($k, $acronyms, true)) {
                $idf[$k] = $w * 3;
            } elseif (in_array($k, self::GENERIC_WORK_WORDS, true)) {
                $idf[$k] = $w * 0.2;
            }
        }
        $top = $idf;
        rsort($top);
        $denom = array_sum(array_slice($top, 0, 5));

        $scored = [];
        foreach ($payloads as $i => $payload) {
            $match = self::scoreRecordMatch($keywords, $payload, $titleSets[$i], $idf, $denom);
            $bm25 = self::bm25Score($qTerms, self::recordSearchText($payload));
            $combined = $match['score'] + $bm25 * 0.2;
            if ($combined <= 0.15) {
                continue;
            }
            $scored[] = ['payload' => $payload, 'combinedScore' => $combined];
        }
        usort($scored, fn($a, $b) => $b['combinedScore'] <=> $a['combinedScore']);
        return array_slice(array_map(fn($s) => $s['payload'], $scored), 0, $limit);
    }

    /** One compact evidence line per record, mirroring compactRecord() in uploadedMeetingAnalysis.js */
    public static function compactRecord(array $payload, int $index): string
    {
        $id = $payload['taskId'] ?? $payload['taskCode'] ?? $payload['meetingId'] ?? $payload['sharePointItemId'] ?? '';
        $idLabel = ($payload['type'] ?? '') === 'task' ? 'taskId' : 'id';
        $label = implode(' | ', array_filter([
            sprintf('[%d] %s: %s', $index + 1, $payload['type'] ?? 'record', $payload['title'] ?? $payload['projectName'] ?? 'Untitled'),
            $id !== '' ? "$idLabel=$id" : '',
            isset($payload['projectName']) ? "project={$payload['projectName']}" : '',
            isset($payload['portfolioName']) ? "portfolio={$payload['portfolioName']}" : '',
            isset($payload['hierarchyPath']) ? "path={$payload['hierarchyPath']}" : '',
            isset($payload['status']) ? "status={$payload['status']}" : '',
            !empty($payload['owner']) ? "owner={$payload['owner']}" : '',
            !empty($payload['dueDate']) ? 'due=' . substr((string) $payload['dueDate'], 0, 10) : '',
            isset($payload['timestamp']) ? 'updated=' . substr((string) $payload['timestamp'], 0, 10) : '',
            self::staleLabel($payload),
        ], fn($v) => $v !== ''));
        foreach (Links::forPayload($payload) as $name => $url) {
            $label .= " | $name=$url";
        }
        $text = substr(preg_replace('/\s+/', ' ', (string) ($payload['text'] ?? '')) ?? '', 0, 900);
        return "$label\n$text";
    }

    /** Tasks not touched for this many days are marked stale so reports do not treat them as current work. */
    private const STALE_AFTER_DAYS = 60;

    /** "ageDays=N | stale=yes" for an old task (not completed work: only open tasks can be stale). */
    private static function staleLabel(array $payload): string
    {
        if (($payload['type'] ?? '') !== 'task' || empty($payload['timestamp'])) {
            return '';
        }
        $time = strtotime((string) $payload['timestamp']);
        if ($time === false) {
            return '';
        }
        $days = (int) floor((time() - $time) / 86400);
        return $days > self::STALE_AFTER_DAYS ? "ageDays=$days | stale=yes" : '';
    }
}
