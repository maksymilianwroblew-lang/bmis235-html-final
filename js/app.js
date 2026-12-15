/*
 * app.js — the user interface: lesson navigation, the practice grid,
 * the formula bar, answer checking and saved progress.
 */
(function () {
  'use strict';

  const E = window.FormulaEngine;
  const C = window.Checker;
  const LESSONS = window.LESSONS;
  const STORAGE_KEY = 'excel-basics-lab:v1';

  const $ = (id) => document.getElementById(id);
  const els = {
    list: $('lesson-list'), eyebrow: $('lesson-eyebrow'), title: $('lesson-title'), concept: $('concept'),
    steps: $('steps'), prompt: $('task-prompt'), nameBox: $('name-box'), input: $('formula-input'),
    check: $('check-btn'), hint: $('hint-btn'), answer: $('answer-btn'), preview: $('preview'),
    feedback: $('feedback'), grid: $('grid'), inspector: $('inspector'),
    prev: $('prev-btn'), next: $('next-btn'), reset: $('reset-btn'),
    progressText: $('progress-text'), progressFill: $('progress-fill'),
  };

  /* ---------- Progress (saved in the browser) ---------- */

  function loadProgress() {
    try {
      const p = JSON.parse(localStorage.getItem(STORAGE_KEY));
      if (p && typeof p === 'object' && p.done) return p;
    } catch (e) { /* storage unavailable: progress lasts for this visit only */ }
    return { done: {}, last: 0 };
  }
  function saveProgress() {
    try { localStorage.setItem(STORAGE_KEY, JSON.stringify(state.progress)); } catch (e) { /* ignore */ }
  }

  const state = { lesson: 0, task: 0, progress: loadProgress(), attempt: null, drag: null, solvedNow: false };

  const taskKey = (li, ti) => `${LESSONS[li].id}:${ti}`;
  const isDone = (li, ti) => Object.prototype.hasOwnProperty.call(state.progress.done, taskKey(li, ti));
  const lessonDone = (li) => LESSONS[li].tasks.every((_, ti) => isDone(li, ti));
  const totalTasks = LESSONS.reduce((n, l) => n + l.tasks.length, 0);
  const doneTasks = () => LESSONS.reduce((n, l, li) => n + l.tasks.filter((_, ti) => isDone(li, ti)).length, 0);
  const lesson = () => LESSONS[state.lesson];
  const task = () => lesson().tasks[state.task];

  // The sheet for the current lesson, including every completed step except `skip`.
  function buildSheet(skip) {
    const sheet = new E.Sheet(lesson().cells);
    lesson().tasks.forEach((t, ti) => {
      if (ti !== skip && isDone(state.lesson, ti)) C.applyFormula(sheet, t, state.progress.done[taskKey(state.lesson, ti)]);
    });
    return sheet;
  }

  /* ---------- Rendering ---------- */

  function renderLessonList() {
    els.list.innerHTML = '';
    LESSONS.forEach((l, li) => {
      const li_ = document.createElement('li');
      const btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'lesson-link' + (li === state.lesson ? ' current' : '') + (lessonDone(li) ? ' done' : '');
      if (li === state.lesson) btn.setAttribute('aria-current', 'step');
      btn.innerHTML = `<span class="num">${lessonDone(li) ? '✓' : li + 1}</span>
        <span class="txt"><span class="t">${l.title}</span><span class="s">${l.summary}</span></span>`;
      btn.addEventListener('click', () => goToLesson(li));
      li_.appendChild(btn);
      els.list.appendChild(li_);
    });
    // On small screens the list scrolls sideways: bring the current lesson into view.
    if (els.list.scrollWidth > els.list.clientWidth) {
      const cur = els.list.querySelector('.current');
      if (cur) els.list.scrollLeft = cur.parentElement.offsetLeft - els.list.offsetLeft - 8;
    }
    const d = doneTasks();
    els.progressText.textContent = `${d} of ${totalTasks} steps complete`;
    const pct = Math.round((d / totalTasks) * 100);
    els.progressFill.style.width = pct + '%';
    els.progressFill.parentElement.setAttribute('aria-valuenow', String(pct));
  }

  function renderLesson() {
    const l = lesson();
    els.eyebrow.textContent = `Lesson ${state.lesson + 1} of ${LESSONS.length}`;
    els.title.textContent = l.title;
    els.concept.innerHTML = l.concept;
    els.prev.disabled = state.lesson === 0;
    els.next.disabled = state.lesson === LESSONS.length - 1;
    renderLessonList();
    renderTask();
  }

  function renderTask(opts) {
    const keepFeedback = opts && opts.keepFeedback;
    const l = lesson();
    const t = task();
    els.steps.innerHTML = '';
    l.tasks.forEach((_, ti) => {
      const s = document.createElement('li');
      s.className = (ti === state.task ? 'current ' : '') + (isDone(state.lesson, ti) ? 'done' : '');
      s.textContent = isDone(state.lesson, ti) ? '✓' : ti + 1;
      s.title = `Step ${ti + 1}`;
      s.addEventListener('click', () => { state.task = ti; resetAttempt(); renderTask(); });
      els.steps.appendChild(s);
    });
    const fillNote = t.fillTo ? ` <span class="fill-note">↓ fills down to ${t.fillTo}</span>` : '';
    els.prompt.innerHTML = `<span class="step-label">Step ${state.task + 1} of ${l.tasks.length}.</span> ${t.prompt}${fillNote}`;
    els.nameBox.textContent = t.target;
    const saved = state.progress.done[taskKey(state.lesson, state.task)];
    els.input.value = saved || '';
    if (keepFeedback) { updatePreview(); renderGrid(); return; }
    state.solvedNow = false;
    if (saved) showFeedback('success', `✓ You've already completed this step. ${t.explain}`, nextAction());
    else hideFeedback();
    updatePreview();
    renderGrid();
  }

  function cellsOf(t) { return C.targetCells(t); }

  function refHighlights() {
    const text = els.input.value.trim();
    if (!text.startsWith('=')) return [];
    try { return E.collectRefs(E.parse(text)); } catch (e) { return []; }
  }

  function renderGrid() {
    const l = lesson();
    const t = task();
    const done = isDone(state.lesson, state.task);
    const sheet = state.attempt ? state.attempt.sheet : buildSheet(done ? -1 : state.task);
    const targets = cellsOf(t);
    const resultByRef = {};
    if (state.attempt && state.attempt.results) state.attempt.results.forEach((r) => { resultByRef[r.ref] = r; });

    // Grid size: big enough for all data and targets, plus one spare row/column.
    let maxCol = 1;
    let maxRow = 1;
    const consider = (ref) => { const p = E.parseRef(ref); maxCol = Math.max(maxCol, p.col); maxRow = Math.max(maxRow, p.row); };
    Object.keys(l.cells).forEach(consider);
    l.tasks.forEach((tk) => cellsOf(tk).forEach(consider));
    maxCol += 1;
    maxRow += 1;

    const highlights = refHighlights();
    const inHighlight = (c, r) => highlights.some((h) => c >= h.c1 && c <= h.c2 && r >= h.r1 && r <= h.r2);

    const parts = ['<thead><tr><th class="corner" scope="col"></th>'];
    for (let c = 1; c <= maxCol; c++) parts.push(`<th scope="col">${E.numToCol(c)}</th>`);
    parts.push('</tr></thead><tbody>');
    for (let r = 1; r <= maxRow; r++) {
      parts.push(`<tr><th scope="row">${r}</th>`);
      for (let c = 1; c <= maxCol; c++) {
        const ref = E.refName(c, r);
        const raw = sheet.getRaw(ref);
        const isTarget = targets.includes(ref);
        let value = sheet.valueAt(ref);
        // Hide the answer cells until the learner has filled them.
        if (isTarget && !done && !state.attempt) value = null;
        const cls = [];
        if (r === 1 && raw !== null && typeof raw === 'string' && !raw.startsWith('=')) cls.push('header');
        if (typeof value === 'number') cls.push('num');
        if (E.isError(value)) cls.push('err');
        if (typeof raw === 'string' && raw.startsWith('=')) cls.push('formula');
        if (isTarget) cls.push(ref === t.target ? 'target' : 'target-fill');
        if (resultByRef[ref]) cls.push(resultByRef[ref].ok ? 'good' : 'bad');
        else if (isTarget && done) cls.push('good');
        if (inHighlight(c, r)) cls.push('ref-hl');
        if (state.drag && inRect(c, r, state.drag)) cls.push('selecting');
        parts.push(`<td data-ref="${ref}" class="${cls.join(' ')}">${escapeHtml(E.formatValue(value))}</td>`);
      }
      parts.push('</tr>');
    }
    parts.push('</tbody>');
    els.grid.innerHTML = parts.join('');
  }

  function escapeHtml(s) {
    return String(s).replace(/[&<>"']/g, (ch) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]));
  }

  /* ---------- Feedback ---------- */

  function showFeedback(kind, message, action) {
    els.feedback.hidden = false;
    els.feedback.className = `feedback ${kind}`;
    els.feedback.innerHTML = '';
    const p = document.createElement('p');
    p.textContent = message;
    els.feedback.appendChild(p);
    if (action) {
      const b = document.createElement('button');
      b.type = 'button';
      b.className = 'btn primary';
      b.textContent = action.label;
      b.addEventListener('click', action.run);
      els.feedback.appendChild(b);
    }
  }
  function hideFeedback() { els.feedback.hidden = true; }

  function nextAction() {
    const l = lesson();
    const nextUndone = l.tasks.findIndex((_, ti) => ti > state.task && !isDone(state.lesson, ti));
    if (state.task < l.tasks.length - 1) {
      const target = nextUndone >= 0 ? nextUndone : state.task + 1;
      return { label: 'Next step →', run: () => { state.task = target; resetAttempt(); renderTask(); els.input.focus(); } };
    }
    if (state.lesson < LESSONS.length - 1) return { label: 'Next lesson →', run: () => goToLesson(state.lesson + 1) };
    return null;
  }

  /* ---------- Actions ---------- */

  function resetAttempt() { state.attempt = null; }

  function check() {
    const t = task();
    const base = buildSheet(state.task);
    const result = C.checkAnswer(base, t, els.input.value);
    state.attempt = result.sheet ? { sheet: result.sheet, results: result.results } : null;

    if (result.ok) {
      state.progress.done[taskKey(state.lesson, state.task)] = els.input.value.trim();
      state.progress.last = state.lesson;
      saveProgress();
      state.attempt = null;
      state.solvedNow = true;
      let msg = `${result.message} ${t.explain}`;
      if (doneTasks() === totalTasks) msg += ` 🎓 You've completed all ${totalTasks} steps in ${LESSONS.length} lessons!`;
      showFeedback('success', msg, nextAction());
      renderLessonList();
      renderTask({ keepFeedback: true });
    } else {
      showFeedback('error', result.message);
      renderGrid();
    }
  }

  function goToLesson(li) {
    state.lesson = Math.max(0, Math.min(LESSONS.length - 1, li));
    const firstUndone = lesson().tasks.findIndex((_, ti) => !isDone(state.lesson, ti));
    state.task = firstUndone >= 0 ? firstUndone : 0;
    state.progress.last = state.lesson;
    saveProgress();
    resetAttempt();
    if (location.hash !== `#${lesson().id}`) history.replaceState(null, '', `#${lesson().id}`);
    renderLesson();
    window.scrollTo({ top: 0, behavior: 'smooth' });
  }

  function updatePreview() {
    const text = els.input.value.trim();
    els.preview.textContent = '';
    if (!text.startsWith('=') || text.length < 2) return;
    try { E.parse(text); } catch (e) { return; }
    const sheet = buildSheet(state.task);
    sheet.set(task().target, text);
    els.preview.textContent = `Preview: ${task().target} = ${E.formatValue(sheet.valueAt(task().target)) || '(blank)'}`;
  }

  /* ---------- Grid interaction (click / drag to insert references) ---------- */

  const inRect = (c, r, d) => {
    const a = E.parseRef(d.anchor);
    const b = E.parseRef(d.end);
    return c >= Math.min(a.col, b.col) && c <= Math.max(a.col, b.col) && r >= Math.min(a.row, b.row) && r <= Math.max(a.row, b.row);
  };

  function rangeText(d) {
    if (d.anchor === d.end) return d.anchor;
    const a = E.parseRef(d.anchor);
    const b = E.parseRef(d.end);
    return `${E.refName(Math.min(a.col, b.col), Math.min(a.row, b.row))}:${E.refName(Math.max(a.col, b.col), Math.max(a.row, b.row))}`;
  }

  const editingFormula = () => document.activeElement === els.input && els.input.value.trim().startsWith('=');

  els.grid.addEventListener('pointerdown', (e) => {
    const td = e.target.closest('td[data-ref]');
    if (!td) return;
    const editing = editingFormula();
    if (editing) e.preventDefault(); // keep the cursor in the formula bar
    state.drag = { anchor: td.dataset.ref, end: td.dataset.ref, editing };
    renderGrid();
  });
  els.grid.addEventListener('pointerover', (e) => {
    if (!state.drag) return;
    const td = e.target.closest('td[data-ref]');
    if (td && td.dataset.ref !== state.drag.end) { state.drag.end = td.dataset.ref; renderGrid(); }
  });
  document.addEventListener('pointerup', () => {
    const d = state.drag;
    if (!d) return;
    state.drag = null;
    if (d.editing) {
      const ref = rangeText(d);
      const input = els.input;
      const start = input.selectionStart ?? input.value.length;
      const end = input.selectionEnd ?? input.value.length;
      input.value = input.value.slice(0, start) + ref + input.value.slice(end);
      input.focus();
      input.setSelectionRange(start + ref.length, start + ref.length);
      resetAttempt();
      updatePreview();
    } else {
      inspect(d.end);
    }
    renderGrid();
  });

  function inspect(ref) {
    const done = isDone(state.lesson, state.task);
    const sheet = state.attempt ? state.attempt.sheet : buildSheet(done ? -1 : state.task);
    const raw = sheet.getRaw(ref);
    if (raw === null) { els.inspector.textContent = `${ref} is empty.`; return; }
    if (typeof raw === 'string' && raw.startsWith('=')) {
      els.inspector.innerHTML = `<b>${ref}</b> holds the formula <code>${escapeHtml(raw)}</code>, which shows <b>${escapeHtml(E.formatValue(sheet.valueAt(ref)))}</b>.`;
    } else {
      els.inspector.innerHTML = `<b>${ref}</b> holds the ${typeof raw === 'number' ? 'number' : 'text'} <b>${escapeHtml(String(raw))}</b>.`;
    }
  }

  /* ---------- Wire up controls ---------- */

  els.check.addEventListener('click', check);
  els.input.addEventListener('keydown', (e) => {
    if (e.key === 'Enter') {
      e.preventDefault();
      if (state.solvedNow) { const a = nextAction(); if (a) a.run(); }
      else check();
    }
  });
  els.input.addEventListener('input', () => {
    state.solvedNow = false;
    resetAttempt();
    updatePreview();
    renderGrid();
  });
  els.hint.addEventListener('click', () => showFeedback('info', `Hint: ${task().hint}`));
  els.answer.addEventListener('click', () => {
    els.input.value = task().solution;
    resetAttempt();
    updatePreview();
    renderGrid();
    showFeedback('info', 'Here\'s one correct answer. Read it piece by piece, then press Check. Next time, try typing it yourself!');
    els.input.focus();
  });
  els.prev.addEventListener('click', () => goToLesson(state.lesson - 1));
  els.next.addEventListener('click', () => goToLesson(state.lesson + 1));
  els.reset.addEventListener('click', () => {
    if (els.reset.dataset.confirm !== '1') {
      els.reset.dataset.confirm = '1';
      els.reset.textContent = 'Click again to confirm reset';
      setTimeout(() => { els.reset.dataset.confirm = ''; els.reset.textContent = 'Reset my progress'; }, 4000);
      return;
    }
    els.reset.dataset.confirm = '';
    els.reset.textContent = 'Reset my progress';
    state.progress = { done: {}, last: 0 };
    saveProgress();
    goToLesson(0);
  });
  window.addEventListener('hashchange', () => {
    const li = LESSONS.findIndex((l) => `#${l.id}` === location.hash);
    if (li >= 0 && li !== state.lesson) goToLesson(li);
  });

  /* ---------- Start ---------- */

  const fromHash = LESSONS.findIndex((l) => `#${l.id}` === location.hash);
  state.lesson = fromHash >= 0 ? fromHash : Math.min(state.progress.last || 0, LESSONS.length - 1);
  const firstUndone = lesson().tasks.findIndex((_, ti) => !isDone(state.lesson, ti));
  state.task = firstUndone >= 0 ? firstUndone : 0;
  renderLesson();
})();
