<?php
declare(strict_types=1);

require_once __DIR__ . '/../lib/SchemaLoader.php';
require_once __DIR__ . '/../lib/FormRenderer.php';
require_once __DIR__ . '/../lib/ChapterTitles.php';
require_once __DIR__ . '/../lib/Stages.php';
require_once __DIR__ . '/../lib/Embed.php';

$configPath = __DIR__ . '/../config.php';
if (is_file($configPath)) {
    require_once $configPath;
}

// Must run before any output -- see lib/Embed.php and docs/INTEGRATION.md.
Embed::sendFramingHeaders();

// ?embed=1 drops the standalone page's own <h1> and page background, so the
// wizard sits inside the host site's chrome instead of repeating a title the
// host page already shows. Everything else is identical -- the embed is the
// same page, not a second implementation.
$embed = isset($_GET['embed']) && $_GET['embed'] !== '0';

$questions = SchemaLoader::load();
$groups = SchemaLoader::groupByChapter($questions);
$stages = Stages::build($groups);
$schemaJson = json_encode($questions, JSON_UNESCAPED_UNICODE);
$frameTargetsJson = json_encode(Embed::messageTargets(), JSON_UNESCAPED_SLASHES);
?>
<!DOCTYPE html>
<html lang="he" dir="rtl">
<head>
<meta charset="UTF-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>שאלון ליצירת תקנון חברה</title>
<link rel="stylesheet" href="assets/rtl.css">
</head>
<body class="<?= $embed ? 'embedded' : '' ?>">
<?php if (!$embed): ?>
<div class="page-header">
    <h1>שאלון ליצירת תקנון חברה מותאם אישית</h1>
    <p class="intro" id="header-intro" style="display:none">ענו על השאלות שלב אחר שלב כדי להפיק תקנון חברה מותאם. שדות המסומנים בכוכבית (*) הם חובה, וחלק מהשאלות יופיעו רק בהתאם לתשובות קודמות. ניתן לדלג בין השלבים בעזרת תוכן העניינים.</p>
</div>
<?php endif; ?>

<div id="intro-screen" class="intro-screen">
    <div class="intro-card">
        <h2>ברוכים הבאים למחולל התקנון</h2>
        <p>
            מערכת זו מפיקה <strong>תקנון חברה פרטית מותאם אישית</strong>, בהתאם להוראות
            <a class="legal-ref-link" href="https://he.wikisource.org/wiki/%D7%97%D7%95%D7%A7_%D7%94%D7%97%D7%91%D7%A8%D7%95%D7%AA" target="_blank" rel="noopener noreferrer">חוק החברות, התשנ"ט-1999</a>.
            עונים על שאלון מודרך המחולק לשבעה שלבים — פרטי החברה, הון המניות, בעלי המניות,
            האסיפה הכללית, הדירקטוריון ועוד — ובסיום מופק קובץ Word של התקנון, מוכן להורדה, לעיון ועריכה..
        </p>
        <ul class="intro-points">
            <li>שאלון מודרך בשלבים, עם תוכן עניינים חופשי למעבר בין הנושאים</li>
            <li>כל שאלה רלוונטית מלווה בקישור ישיר לסעיף המתאים בחוק החברות</li>
            <li>שאלות מופיעות ונעלמות אוטומטית בהתאם לתשובות קודמות</li>
            <li>התוצאה: קובץ Word ערוך של תקנון מותאם לחברה שלכם</li>
        </ul>
        <button type="button" id="start-btn" class="nav-btn primary start-btn">התחלת השאלון &larr;</button>
        <p class="credits">פותח על ידי עו"ד מישל אוחיון ומר מתן בן-אשר, בחסות מרכז אוחיון למצוינות בדירקטוריון.</p>
        <p class="credits"> כל הזכויות שמורות 2026 </p>
        <p class="disclaimer">המסמך המופק אינו מהווה ייעוץ משפטי. מומלץ לעבור על התקנון עם עורך-דין לפני אימוצו.</p>
        <p class="disclaimer">המערכת אינה אוספת מידע אישי או שומרת את התשובות שלכם. השימוש במערכת הינו באחריות המשתמש, מפתחי התוכן אינם אחראים לתוצאות המנגנון. </p>
    </div>
</div>

<div class="wizard-layout" id="wizard-layout" style="display:none">
    <nav class="toc" aria-label="תוכן עניינים">
        <p class="toc-heading">שלבי השאלון</p>
        <ol class="toc-list">
            <?php foreach ($stages as $i => $stage): ?>
            <li>
                <button type="button" class="toc-item" data-stage-link="<?= $i ?>">
                    <span class="toc-num"><?= $i + 1 ?></span>
                    <span class="toc-title"><?= htmlspecialchars($stage['title'], ENT_QUOTES, 'UTF-8') ?></span>
                    <span class="toc-status" data-stage-status="<?= $i ?>"></span>
                </button>
            </li>
            <?php endforeach; ?>
        </ol>
        <p class="toc-hint">מספר אדום מציין שדות חובה שטרם מולאו בשלב.</p>
    </nav>

    <div class="wizard-container">
        <div class="progress">
            <span class="progress-text" id="progress-text"></span>
            <div class="progress-track"><div class="progress-fill" id="progress-fill"></div></div>
        </div>

        <div id="form-error" class="form-error" style="display:none"></div>

        <form id="wizard-form" novalidate>
            <?php foreach ($stages as $i => $stage): ?>
            <section class="stage" data-stage="<?= $i ?>" aria-label="שלב <?= $i + 1 ?>">
                <h2 class="stage-title"><span class="stage-num"><?= $i + 1 ?></span><?= htmlspecialchars($stage['title'], ENT_QUOTES, 'UTF-8') ?></h2>
                <?php foreach ($stage['chapters'] as $chapter => $chapterQuestions): ?>
                <fieldset class="chapter-group">
                    <legend><?= htmlspecialchars(ChapterTitles::get((string) $chapter), ENT_QUOTES, 'UTF-8') ?></legend>
                    <?php foreach ($chapterQuestions as $q): ?>
                        <?= FormRenderer::renderQuestion($q) ?>
                    <?php endforeach; ?>
                </fieldset>
                <?php endforeach; ?>
            </section>
            <?php endforeach; ?>

            <div class="wizard-nav">
                <button type="button" id="prev-btn" class="nav-btn secondary">&rarr; הקודם</button>
                <span class="stage-counter" id="stage-counter"></span>
                <button type="button" id="next-btn" class="nav-btn primary">הבא &larr;</button>
                <button type="submit" id="submit-btn" class="nav-btn primary">הפק תקנון</button>
            </div>
        </form>

        <div id="loading" class="loading" style="display:none">מפיק את התקנון, נא להמתין...</div>

        <!-- Manual fallback. Some sites embed third-party content in a
             sandboxed iframe, where the automatic download click is blocked
             with no visible error; this link gives the user a way through.
             See docs/INTEGRATION.md ("if the download does not start"). -->
        <div id="download-fallback" class="download-fallback" style="display:none">
            <p>התקנון הופק בהצלחה. אם ההורדה לא התחילה אוטומטית:</p>
            <a id="download-link" class="nav-btn primary" download="takanon.docx" target="_blank" rel="noopener">הורדת התקנון (Word)</a>
        </div>
    </div>
</div>

<script id="schema-data" type="application/json"><?= $schemaJson ?></script>
<script id="frame-targets" type="application/json"><?= $frameTargetsJson ?></script>
<script src="assets/wizard.js"></script>
</body>
</html>
