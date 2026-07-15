<?php
/**
 * Loads the compiled schema.json (see schema/build_schema.py). Mirrors
 * backend/schema_loader.py.
 */

final class SchemaLoader
{
    private const DEFAULT_PATH = __DIR__ . '/../../schema/schema.json';

    /** @return array<int, array<string, mixed>> */
    public static function load(?string $path = null): array
    {
        $path = $path ?? self::DEFAULT_PATH;
        $raw = file_get_contents($path);
        if ($raw === false) {
            throw new RuntimeException("Could not read schema file: $path");
        }
        $data = json_decode($raw, true, 512, JSON_THROW_ON_ERROR);
        return $data['questions'] ?? [];
    }

    /**
     * @param array<int, array<string, mixed>> $questions
     * @return array<string, array<string, mixed>> keyed by question id
     */
    public static function byId(array $questions): array
    {
        $byId = [];
        foreach ($questions as $q) {
            $byId[$q['id']] = $q;
        }
        return $byId;
    }

    /**
     * Groups questions by their `chapter` field, preserving the schema's
     * own order (schema.json is already sorted by chapter/order).
     *
     * @param array<int, array<string, mixed>> $questions
     * @return array<string, array<int, array<string, mixed>>>
     */
    public static function groupByChapter(array $questions): array
    {
        $groups = [];
        foreach ($questions as $q) {
            $groups[$q['chapter']][] = $q;
        }
        return $groups;
    }
}
