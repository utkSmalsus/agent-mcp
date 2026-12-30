<?php
declare(strict_types=1);

/** A JSON file read and rewritten under an exclusive lock (shared hosting has no database here). */
final class JsonStore
{
    public function __construct(private string $file)
    {
        $dir = dirname($file);
        if (!is_dir($dir)) {
            mkdir($dir, 0700, true);
        }
    }

    /** Runs $fn(array &$data) under the lock, saves what it leaves behind, returns its result. */
    public function mutate(callable $fn)
    {
        $fh = fopen($this->file, 'c+');
        flock($fh, LOCK_EX);
        $data = json_decode((string) stream_get_contents($fh), true) ?: [];
        $result = $fn($data);
        ftruncate($fh, 0);
        rewind($fh);
        fwrite($fh, json_encode($data, JSON_PRETTY_PRINT));
        fflush($fh);
        flock($fh, LOCK_UN);
        fclose($fh);
        return $result;
    }
}
