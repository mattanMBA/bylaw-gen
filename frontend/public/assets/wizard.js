// Generic wizard engine: reads the schema embedded by index.php, evaluates
// depends_on client-side for live show/hide (mirrors the same grammar as
// backend/conditions.py and lib/ConditionEvaluator.php -- see those files),
// manages the one repeater field (founders), splits the form into stages
// with TOC navigation, and submits the collected answers as JSON to
// submit.php, triggering a file download on success.
(function () {
  'use strict';

  var schema = JSON.parse(document.getElementById('schema-data').textContent);
  var byId = {};
  schema.forEach(function (q) { byId[q.id] = q; });

  var form = document.getElementById('wizard-form');
  var errorBox = document.getElementById('form-error');
  var loadingBox = document.getElementById('loading');
  var submitBtn = document.getElementById('submit-btn');
  var prevBtn = document.getElementById('prev-btn');
  var nextBtn = document.getElementById('next-btn');
  var stageCounter = document.getElementById('stage-counter');
  var progressText = document.getElementById('progress-text');
  var progressFill = document.getElementById('progress-fill');

  var stages = Array.prototype.slice.call(document.querySelectorAll('.stage'));
  var tocItems = Array.prototype.slice.call(document.querySelectorAll('.toc-item'));
  var currentStage = 0;

  // ---- intro screen ----

  var introScreen = document.getElementById('intro-screen');
  var wizardLayout = document.getElementById('wizard-layout');
  var headerIntro = document.getElementById('header-intro');
  document.getElementById('start-btn').addEventListener('click', function () {
    introScreen.style.display = 'none';
    wizardLayout.style.display = '';
    headerIntro.style.display = '';
    showStage(0);
  });

  // ---- depends_on evaluation (mirrors ConditionEvaluator.php) ----

  function evaluateCondition(cond, answers) {
    var actual = answers[cond.field];
    switch (cond.op) {
      case 'eq': return actual === cond.value;
      case 'neq': return actual !== cond.value;
      case 'in': return cond.value.indexOf(actual) !== -1;
      case 'not_in': return cond.value.indexOf(actual) === -1;
      case 'contains': return Array.isArray(actual) && actual.indexOf(cond.value) !== -1;
      case 'not_contains': return !(Array.isArray(actual) && actual.indexOf(cond.value) !== -1);
      default: return true;
    }
  }

  // ---- collecting current form values into a plain answers object ----

  function currentAnswers() {
    var answers = {};
    schema.forEach(function (q) {
      if (q.type === 'note') return;
      answers[q.id] = readFieldValue(q);
    });
    return answers;
  }

  // Like currentAnswers(), but drops null-valued keys entirely -- this is
  // what actually gets sent to submit.php. The backend's Python validator
  // treats an ABSENT key as "not answered" (falls back to the schema
  // default, or stays unset for an inapplicable/optional question) but
  // treats an EXPLICIT null as "the user answered null", which fails type
  // validation (e.g. a number field expecting a number, not null). Only
  // currentAnswers() (which keeps nulls) is used for live show/hide, where
  // comparing against null is a normal, valid depends_on check.
  function answersForSubmission() {
    var answers = currentAnswers();
    var cleaned = {};
    Object.keys(answers).forEach(function (id) {
      if (answers[id] !== null) cleaned[id] = answers[id];
    });
    return cleaned;
  }

  function readFieldValue(q) {
    switch (q.type) {
      case 'boolean': {
        var checked = form.querySelector('input[name="' + cssEscape(q.id) + '"]:checked');
        return checked ? checked.value === 'true' : null;
      }
      case 'number': {
        var el = document.getElementById(q.id);
        return el && el.value !== '' ? Number(el.value) : null;
      }
      case 'multiselect': {
        var boxes = form.querySelectorAll('input[name="' + cssEscape(q.id) + '[]"]:checked');
        return Array.prototype.map.call(boxes, function (b) { return b.value; });
      }
      case 'select': {
        var sel = document.getElementById(q.id);
        return sel ? sel.value : null;
      }
      case 'repeater': {
        return readRepeaterValue(q);
      }
      default: {
        var input = document.getElementById(q.id);
        return input ? input.value : null;
      }
    }
  }

  function cssEscape(s) {
    return s.replace(/[^a-zA-Z0-9_-]/g, '\\$&');
  }

  // ---- stage navigation ----

  function showStage(index) {
    currentStage = Math.max(0, Math.min(index, stages.length - 1));
    stages.forEach(function (stage, i) {
      stage.classList.toggle('active', i === currentStage);
    });
    tocItems.forEach(function (item, i) {
      item.classList.toggle('current', i === currentStage);
    });
    prevBtn.disabled = currentStage === 0;
    var last = currentStage === stages.length - 1;
    nextBtn.style.display = last ? 'none' : '';
    submitBtn.style.display = last ? '' : 'none';
    stageCounter.textContent = 'שלב ' + (currentStage + 1) + ' מתוך ' + stages.length;
    progressText.textContent = 'שלב ' + (currentStage + 1) + ' מתוך ' + stages.length;
    progressFill.style.width = (((currentStage + 1) / stages.length) * 100) + '%';
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function stageIndexOf(element) {
    var stage = element.closest('.stage');
    return stage ? stages.indexOf(stage) : 0;
  }

  tocItems.forEach(function (item, i) {
    item.addEventListener('click', function () { showStage(i); });
  });
  prevBtn.addEventListener('click', function () { showStage(currentStage - 1); });
  nextBtn.addEventListener('click', function () { showStage(currentStage + 1); });

  // ---- live show/hide + per-stage TOC status ----

  function isMissing(value) {
    if (value === null || value === '') return true;
    if (Array.isArray(value) && value.length === 0) return true;
    return false;
  }

  function refreshVisibility() {
    var answers = currentAnswers();
    document.querySelectorAll('.question').forEach(function (el) {
      var id = el.getAttribute('data-question-id');
      var q = byId[id];
      if (!q) return;
      var dependsOn = JSON.parse(el.getAttribute('data-depends-on') || '[]');
      var visible = dependsOn.every(function (c) { return evaluateCondition(c, answers); });
      el.style.display = visible ? '' : 'none';
      el.querySelectorAll('input, select, textarea').forEach(function (input) {
        input.disabled = !visible;
      });
    });

    // Collapse chapter boxes whose questions are all hidden by conditions.
    document.querySelectorAll('.chapter-group').forEach(function (group) {
      var questions = group.querySelectorAll('.question');
      var anyVisible = Array.prototype.some.call(questions, function (el) {
        return el.style.display !== 'none';
      });
      group.style.display = anyVisible ? '' : 'none';
    });

    // TOC badges: count required, currently-visible, unanswered questions
    // per stage. 0 shows a checkmark; otherwise the number of open fields.
    stages.forEach(function (stage, i) {
      var missing = 0;
      stage.querySelectorAll('.question').forEach(function (el) {
        if (el.style.display === 'none') return;
        if (el.getAttribute('data-required') !== '1') return;
        var q = byId[el.getAttribute('data-question-id')];
        if (!q || q.type === 'note') return;
        if (isMissing(answers[q.id])) missing++;
      });
      var badge = document.querySelector('[data-stage-status="' + i + '"]');
      if (!badge) return;
      badge.textContent = missing === 0 ? '✓' : String(missing);
      badge.classList.toggle('done', missing === 0);
    });
  }

  form.addEventListener('input', refreshVisibility);
  form.addEventListener('change', refreshVisibility);

  // ---- repeater (founders table) ----

  function initRepeaters() {
    document.querySelectorAll('.repeater').forEach(function (rep) {
      var fields = JSON.parse(rep.getAttribute('data-fields'));
      var minItems = parseInt(rep.getAttribute('data-min-items'), 10) || 0;
      var rowsContainer = rep.querySelector('.repeater-rows');
      var addBtn = rep.querySelector('.repeater-add');

      function addRow() {
        var row = document.createElement('div');
        row.className = 'repeater-row';
        fields.forEach(function (f) {
          var wrapper = document.createElement('label');
          wrapper.className = 'repeater-field';
          wrapper.textContent = f.label_he;
          var input = document.createElement('input');
          input.type = f.type === 'number' ? 'number' : 'text';
          input.className = 'repeater-input';
          input.dataset.field = f.id;
          wrapper.appendChild(input);
          row.appendChild(wrapper);
        });
        var removeBtn = document.createElement('button');
        removeBtn.type = 'button';
        removeBtn.className = 'repeater-remove';
        removeBtn.textContent = 'הסר';
        removeBtn.addEventListener('click', function () {
          if (rowsContainer.children.length > minItems) {
            row.remove();
          }
        });
        row.appendChild(removeBtn);
        rowsContainer.appendChild(row);
      }

      addBtn.addEventListener('click', addRow);
      for (var i = 0; i < Math.max(minItems, 1); i++) addRow();
    });
  }

  function readRepeaterValue(q) {
    var rep = document.querySelector('.repeater[data-repeater-name="' + cssEscape(q.id) + '"]');
    if (!rep) return [];
    var rows = rep.querySelectorAll('.repeater-row');
    return Array.prototype.map.call(rows, function (row) {
      var obj = {};
      row.querySelectorAll('.repeater-input').forEach(function (input) {
        var val = input.value;
        obj[input.dataset.field] = input.type === 'number' && val !== '' ? Number(val) : val;
      });
      return obj;
    });
  }

  // ---- submission ----

  // The form is novalidate because native validation can't focus fields on
  // hidden stages. Instead we find the first invalid enabled field, jump to
  // its stage, and let the browser show its message there.
  function firstInvalidField() {
    var elements = form.querySelectorAll('input, select, textarea');
    for (var i = 0; i < elements.length; i++) {
      var el = elements[i];
      if (!el.disabled && el.willValidate && !el.checkValidity()) return el;
    }
    return null;
  }

  form.addEventListener('submit', function (evt) {
    evt.preventDefault();
    errorBox.style.display = 'none';
    errorBox.textContent = '';

    var invalid = firstInvalidField();
    if (invalid) {
      showStage(stageIndexOf(invalid));
      invalid.reportValidity();
      return;
    }

    submitBtn.disabled = true;
    loadingBox.style.display = '';

    var answers = answersForSubmission();

    fetch('submit.php', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify(answers),
    })
      .then(function (resp) {
        var contentType = resp.headers.get('Content-Type') || '';
        if (contentType.indexOf('json') !== -1) {
          return resp.json().then(function (data) {
            throw new Error((data.error || 'שגיאה לא ידועה') + (data.details && data.details.length ? '\n' + data.details.join('\n') : ''));
          });
        }
        return resp.blob();
      })
      .then(function (blob) {
        var url = URL.createObjectURL(blob);
        var a = document.createElement('a');
        a.href = url;
        a.download = 'tikanon.docx';
        document.body.appendChild(a);
        a.click();
        a.remove();
        URL.revokeObjectURL(url);
      })
      .catch(function (err) {
        errorBox.textContent = err.message;
        errorBox.style.display = '';
      })
      .finally(function () {
        submitBtn.disabled = false;
        loadingBox.style.display = 'none';
      });
  });

  initRepeaters();
  refreshVisibility();
  showStage(0);
})();
