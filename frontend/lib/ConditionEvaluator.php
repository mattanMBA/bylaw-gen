<?php
/**
 * Mirrors backend/conditions.py's depends_on grammar exactly (see that
 * file's docstring for the authoritative spec). This PHP copy is used for
 * server-side re-validation in submit.php as a defense-in-depth pass --
 * the Python service always re-validates independently and is the true
 * source of authority (per docs/architecture.md section 5).
 *
 * Grammar: a question's depends_on is a list of condition objects, ANDed
 * together:
 *   {"field": "<other question id>", "op": "<op>", "value": <value>}
 * Ops: eq, neq, in, not_in, contains, not_contains.
 */

final class ConditionEvaluator
{
    private const VALID_OPS = ['eq', 'neq', 'in', 'not_in', 'contains', 'not_contains'];

    /**
     * @param array<string, mixed> $condition
     * @param array<string, mixed> $answers
     */
    public static function evaluateCondition(array $condition, array $answers): bool
    {
        $field = $condition['field'];
        $op = $condition['op'];
        $value = $condition['value'];

        if (!in_array($op, self::VALID_OPS, true)) {
            throw new InvalidArgumentException("unknown depends_on op '$op'");
        }
        if (!array_key_exists($field, $answers)) {
            throw new InvalidArgumentException("depends_on references field '$field' with no answer provided");
        }
        $actual = $answers[$field];

        switch ($op) {
            case 'eq':
                return $actual === $value;
            case 'neq':
                return $actual !== $value;
            case 'in':
                return in_array($actual, $value, true);
            case 'not_in':
                return !in_array($actual, $value, true);
            case 'contains':
                return is_array($actual) && in_array($value, $actual, true);
            case 'not_contains':
                return !(is_array($actual) && in_array($value, $actual, true));
        }
        throw new InvalidArgumentException("unhandled depends_on op '$op'"); // unreachable
    }

    /**
     * @param array<string, mixed> $question
     * @param array<string, mixed> $answers
     */
    public static function isApplicable(array $question, array $answers): bool
    {
        $conditions = $question['depends_on'] ?? [];
        foreach ($conditions as $condition) {
            if (!self::evaluateCondition($condition, $answers)) {
                return false;
            }
        }
        return true;
    }
}
