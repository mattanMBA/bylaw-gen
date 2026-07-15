<?php
/**
 * Groups the schema's chapters into a small number of wizard stages
 * (steps) so the form is presented one stage at a time with a table of
 * contents. Purely presentational, like ChapterTitles -- the stage
 * grouping has no legal/generation meaning.
 *
 * Chapter keys listed here that don't exist in the schema are skipped;
 * chapters that appear in the schema but aren't listed here fall into
 * the last stage, so schema additions never disappear from the UI.
 */

final class Stages
{
    private const STAGES = [
        ['title' => 'פרטי החברה ומטרותיה', 'chapters' => ['cover', '2', '3']],
        ['title' => 'הון המניות', 'chapters' => ['4', '5', '6', '7', '8']],
        ['title' => 'מניות ובעלי מניות', 'chapters' => ['9', '10', '11', '12', '13']],
        ['title' => 'האסיפה הכללית', 'chapters' => ['14', '15', '16', '17', '18', '19', '20', '21', '22', '23']],
        ['title' => 'הדירקטוריון', 'chapters' => ['24', '25', '26', '27', '28', '29', '30', '31', '32']],
        ['title' => 'הנהלה, ביקורת ושיפוי', 'chapters' => ['33', '34', '35']],
        ['title' => 'הוראות נוספות וסיום', 'chapters' => ['36', '37', '38', '39', '40', '41', '42', '43', '44']],
    ];

    /**
     * @param array<string, array<int, array<string, mixed>>> $chapterGroups
     *        output of SchemaLoader::groupByChapter()
     * @return array<int, array{title: string, chapters: array<string, array<int, array<string, mixed>>>}>
     */
    public static function build(array $chapterGroups): array
    {
        $stages = [];
        $assigned = [];
        foreach (self::STAGES as $def) {
            $stage = ['title' => $def['title'], 'chapters' => []];
            foreach ($def['chapters'] as $ch) {
                if (isset($chapterGroups[$ch])) {
                    $stage['chapters'][$ch] = $chapterGroups[$ch];
                    $assigned[$ch] = true;
                }
            }
            if ($stage['chapters'] !== []) {
                $stages[] = $stage;
            }
        }

        foreach ($chapterGroups as $ch => $questions) {
            if (!isset($assigned[$ch])) {
                $stages[count($stages) - 1]['chapters'][(string) $ch] = $questions;
            }
        }

        return $stages;
    }
}
