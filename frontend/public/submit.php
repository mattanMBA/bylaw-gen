<?php
declare(strict_types=1);

require_once __DIR__ . '/../lib/SchemaLoader.php';
require_once __DIR__ . '/../lib/ConditionEvaluator.php';
require_once __DIR__ . '/../lib/GeneratorClient.php';

$configPath = __DIR__ . '/../config.php';
if (is_file($configPath)) {
    require_once $configPath;
}

header('Content-Type: application/json; charset=utf-8');

function respond_error(int $status, string $message, array $details = []): void
{
    http_response_code($status);
    echo json_encode(['error' => $message, 'details' => $details], JSON_UNESCAPED_UNICODE);
    exit;
}

if ($_SERVER['REQUEST_METHOD'] !== 'POST') {
    respond_error(405, 'שיטת בקשה לא נתמכת.');
}

$raw = file_get_contents('php://input');
$submitted = json_decode($raw, true);
if (!is_array($submitted)) {
    respond_error(400, 'גוף הבקשה אינו JSON תקין.');
}

$questions = SchemaLoader::load();

// First-pass, client-facing validation (defense in depth, NOT the
// authoritative check -- the Python service always re-validates
// independently from scratch; see docs/architecture.md section 5). This
// walks questions in schema order purely to produce fast, friendly error
// messages for required-but-missing fields; it does NOT rebuild the
// payload sent onward. `$known` mirrors what will be sent (raw submitted
// values, dropping empty/blank ones) purely so depends_on chain checks
// here have something to evaluate against -- it is NOT the request body.
//
// IMPORTANT: the actual payload forwarded to Python is $submitted itself
// (the client's raw answers), NOT a PHP-reconstructed version. Explicitly
// setting a key to null here (to represent "inapplicable"/"blank") and
// then sending THAT to Python would make Python's resolver think the key
// was genuinely answered with null and fail type validation -- Python's
// own resolver only treats an ABSENT key as "not answered".
$known = [];
$errors = [];

foreach ($questions as $q) {
    $id = $q['id'];

    if ($q['type'] === 'note') {
        continue;
    }

    $hasValue = array_key_exists($id, $submitted) && $submitted[$id] !== null && $submitted[$id] !== '';

    try {
        $applicable = ConditionEvaluator::isApplicable($q, $known);
    } catch (InvalidArgumentException $e) {
        $errors[] = "'$id': " . $e->getMessage();
        continue;
    }

    if ($applicable && !$hasValue && !array_key_exists('default', $q) && !empty($q['required'])) {
        $errors[] = "'$id': שדה חובה זה לא מולא.";
    }

    $known[$id] = $hasValue ? $submitted[$id] : ($q['default'] ?? null);
}

if (!empty($errors)) {
    respond_error(400, 'נמצאו שגיאות בטופס.', $errors);
}

$result = GeneratorClient::generate($submitted);
if (!$result['ok']) {
    respond_error($result['status'], $result['error']);
}

header('Content-Type: application/vnd.openxmlformats-officedocument.wordprocessingml.document');
header('Content-Disposition: attachment; filename="tikanon.docx"');
header('Content-Length: ' . strlen($result['docx']));
echo $result['docx'];
