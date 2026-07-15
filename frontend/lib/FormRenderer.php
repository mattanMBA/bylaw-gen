<?php
/**
 * Generic form renderer: switches on schema `type`, never hardcodes a
 * field list (see docs/architecture.md section 5 -- "PHP should be a
 * generic renderer"). Each question renders as a wrapper <div> carrying
 * data-question-id / data-depends-on attributes that assets/wizard.js
 * reads to do live client-side show/hide.
 */

final class FormRenderer
{
    public static function renderQuestion(array $q): string
    {
        if ($q['type'] === 'note') {
            return self::wrap($q, self::renderNote($q));
        }

        $inner = match ($q['type']) {
            'text' => self::renderText($q),
            'number' => self::renderNumber($q),
            'boolean' => self::renderBoolean($q),
            'select' => self::renderSelect($q),
            'multiselect' => self::renderMultiselect($q),
            'repeater' => self::renderRepeater($q),
            default => '<p class="error">סוג שאלה לא נתמך: ' . h($q['type']) . '</p>',
        };

        return self::wrap($q, $inner);
    }

    private static function wrap(array $q, string $inner): string
    {
        $dependsOn = htmlspecialchars(json_encode($q['depends_on'] ?? []), ENT_QUOTES, 'UTF-8');
        $required = !empty($q['required']) ? '1' : '0';
        return <<<HTML
        <div class="question" data-question-id="{$q['id']}" data-depends-on='{$dependsOn}' data-required="{$required}">
            {$inner}
        </div>
        HTML;
    }

    private static function label(array $q): string
    {
        if (empty($q['label_he'])) {
            return '';
        }
        $legal = !empty($q['legal_ref']) ? ' <span class="legal-ref">(' . self::linkLegalRef($q['legal_ref']) . ')</span>' : '';
        $help = !empty($q['help_he']) ? '<p class="help">' . h($q['help_he']) . '</p>' : '';
        $warn = !empty($q['warning_he']) ? '<p class="warning">' . h($q['warning_he']) . '</p>' : '';
        return '<label class="question-label" for="' . h($q['id']) . '">' . h($q['label_he']) . $legal . '</label>' . $help . $warn;
    }

    /**
     * Turns section numbers inside a legal_ref string (e.g. "סעיפים 33, 18
     * לחוק") into deep links to the Companies Law text on Hebrew Wikisource,
     * whose section anchors are of the form "סעיף_<number>". Opens in a new
     * tab so the user doesn't lose their answers.
     */
    private static function linkLegalRef(string $ref): string
    {
        $base = 'https://he.wikisource.org/wiki/' . rawurlencode('חוק_החברות');
        return preg_replace_callback('/\d+[א-ת]*/u', function (array $m) use ($base): string {
            $anchor = rawurlencode('סעיף_' . $m[0]);
            return '<a class="legal-ref-link" href="' . $base . '#' . $anchor
                . '" target="_blank" rel="noopener noreferrer"'
                . ' title="לצפייה בסעיף ' . h($m[0]) . ' בחוק החברות (ויקיטקסט)">' . h($m[0]) . '</a>';
        }, h($ref));
    }

    private static function renderNote(array $q): string
    {
        return '<p class="note">' . h($q['help_he'] ?? '') . '</p>';
    }

    private static function renderText(array $q): string
    {
        $long = !empty($q['warning_he']);
        $req = !empty($q['required']) ? 'required' : '';
        $field = $long
            ? '<textarea id="' . h($q['id']) . '" name="' . h($q['id']) . '" rows="3" ' . $req . '></textarea>'
            : '<input type="text" id="' . h($q['id']) . '" name="' . h($q['id']) . '" ' . $req . '>';
        return self::label($q) . $field;
    }

    private static function renderNumber(array $q): string
    {
        $req = !empty($q['required']) ? 'required' : '';
        $default = isset($q['default']) ? 'value="' . h((string) $q['default']) . '"' : '';
        return self::label($q)
            . '<input type="number" id="' . h($q['id']) . '" name="' . h($q['id']) . '" ' . $default . ' ' . $req . '>';
    }

    private static function renderBoolean(array $q): string
    {
        $default = $q['default'] ?? null;
        $yesChecked = $default === true ? 'checked' : '';
        $noChecked = $default === false ? 'checked' : '';
        $name = h($q['id']);
        return self::label($q) . <<<HTML
        <div class="boolean-choice">
            <label class="radio-option"><input type="radio" name="{$name}" value="true" {$yesChecked}> כן</label>
            <label class="radio-option"><input type="radio" name="{$name}" value="false" {$noChecked}> לא</label>
        </div>
        HTML;
    }

    private static function renderSelect(array $q): string
    {
        $name = h($q['id']);
        $opts = '';
        foreach ($q['options'] as $opt) {
            $selected = (isset($q['default']) && $q['default'] === $opt['value']) ? 'selected' : '';
            $opts .= '<option value="' . h($opt['value']) . '" ' . $selected . '>' . h($opt['label_he']) . '</option>';
        }
        return self::label($q) . '<select id="' . $name . '" name="' . $name . '">' . $opts . '</select>';
    }

    private static function renderMultiselect(array $q): string
    {
        $name = h($q['id']);
        $defaults = $q['default'] ?? [];
        $boxes = '';
        foreach ($q['options'] as $opt) {
            $checked = in_array($opt['value'], $defaults, true) ? 'checked' : '';
            $id = $name . '__' . $opt['value'];
            $boxes .= '<label class="checkbox-option"><input type="checkbox" id="' . h($id) . '" name="' . $name . '[]" value="' . h($opt['value']) . '" ' . $checked . '> ' . h($opt['label_he']) . '</label>';
        }
        return self::label($q) . '<div class="multiselect">' . $boxes . '</div>';
    }

    private static function renderRepeater(array $q): string
    {
        $name = h($q['id']);
        $fieldsJson = htmlspecialchars(json_encode($q['fields']), ENT_QUOTES, 'UTF-8');
        $minItems = (int) ($q['min_items'] ?? 0);
        return self::label($q) . <<<HTML
        <div class="repeater" data-repeater-name="{$name}" data-fields='{$fieldsJson}' data-min-items="{$minItems}">
            <div class="repeater-rows"></div>
            <button type="button" class="repeater-add">הוסף שורה</button>
        </div>
        HTML;
    }
}

function h(?string $s): string
{
    return htmlspecialchars($s ?? '', ENT_QUOTES, 'UTF-8');
}
