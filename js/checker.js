/*
 * checker.js — grades a learner's formula for one task and explains mistakes.
 *
 * Grading is by RESULT, not by exact text: any formula that produces the
 * right values is accepted (=B2+B3+B4 and =SUM(B2:B4) both work), as long as
 * it uses cell references and any function the task requires.
 *
 * For "fill down" tasks the formula is copied down the column exactly like
 * Excel's fill handle, and every row is checked — this is what catches
 * missing $ signs.
 */
(function (root, factory) {
  const E = typeof module === 'object' && module.exports ? require('./formula.js') : root.FormulaEngine;
  const api = factory(E);
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.Checker = api;
})(typeof self !== 'undefined' ? self : this, function (E) {
  'use strict';

  // All cells a task fills: target, plus every row down to fillTo.
  function targetCells(task) {
    const start = E.parseRef(task.target);
    const end = task.fillTo ? E.parseRef(task.fillTo) : start;
    const cells = [];
    for (let r = start.row; r <= end.row; r++) cells.push(E.refName(start.col, r));
    return cells;
  }

  // Put a formula into the task's cells, shifting it as it is filled down.
  function applyFormula(sheet, task, formula) {
    targetCells(task).forEach((ref, i) => sheet.set(ref, E.shiftFormula(formula, i, 0)));
    return sheet;
  }

  const show = (v) => {
    if (typeof v === 'string' && !E.isError(v)) return `"${v}"`;
    const s = E.formatValue(v);
    return s === '' ? '(blank)' : s;
  };

  function checkAnswer(baseSheet, task, input) {
    const text = String(input || '').trim();
    if (!text) return { ok: false, kind: 'empty', message: 'Type a formula into the formula bar first.' };

    if (!text.startsWith('=')) {
      return {
        ok: false,
        kind: 'no-equals',
        message: 'Formulas always start with an equals sign (=). Without it, Excel treats what you typed as plain text or a number, not a calculation.',
      };
    }

    let ast;
    try {
      ast = E.parse(text);
    } catch (e) {
      if (e instanceof E.ParseError) {
        return { ok: false, kind: 'parse', message: `Excel can't read that formula yet. ${e.message}` };
      }
      throw e;
    }

    if (!E.collectRefs(ast).length) {
      return {
        ok: false,
        kind: 'hardcoded',
        message: 'Use cell references (like C2) instead of typing the numbers in. That way the formula updates automatically when the data changes. This is the whole point of a spreadsheet!',
      };
    }

    const used = E.functionsUsed(ast);
    for (const need of task.mustUse || []) {
      const options = need.split('|');
      if (!options.some((fn) => used.has(fn))) {
        return {
          ok: false,
          kind: 'must-use',
          message: `That might work, but this step is practice for ${options.join(' or ')}. Try writing it with ${options.length > 1 ? 'one of those functions' : 'that function'}.`,
        };
      }
    }

    const learner = applyFormula(baseSheet.clone(), task, text);
    const answer = applyFormula(baseSheet.clone(), task, task.solution);
    const results = targetCells(task).map((ref) => {
      const got = learner.valueAt(ref);
      const expected = answer.valueAt(ref);
      return { ref, formula: learner.getRaw(ref), got, expected, ok: E.valuesEqual(got, expected) };
    });

    const bad = results.find((r) => !r.ok);
    if (!bad) {
      return {
        ok: true,
        kind: 'correct',
        results,
        sheet: learner,
        message: results.length > 1
          ? `Correct! Your formula worked in all ${results.length} rows (${results[0].ref} to ${results[results.length - 1].ref}).`
          : `Correct! ${results[0].ref} = ${show(results[0].got)}.`,
      };
    }

    let message;
    if (E.isError(bad.got)) {
      message = `${bad.ref} shows ${bad.got.code}. ${bad.got.detail}`.trim();
      if (bad !== results[0]) message += ` (After filling down, the formula there became ${bad.formula}.)`;
      if (bad !== results[0] && task.fillTip) message += ' ' + task.fillTip;
      else if (task.wrongTip) message += ' ' + task.wrongTip;
    } else if (bad !== results[0]) {
      message = `The first row works, but filled down to ${bad.ref} your formula becomes ${bad.formula} and gives ${show(bad.got)} instead of ${show(bad.expected)}.`;
      if (task.fillTip) message += ' ' + task.fillTip;
    } else {
      message = `Not quite. Your formula gives ${show(bad.got)}, but ${bad.ref} should be ${show(bad.expected)}.`;
      if (task.wrongTip) message += ' ' + task.wrongTip;
    }

    return { ok: false, kind: 'wrong-value', results, sheet: learner, message };
  }

  return { checkAnswer, targetCells, applyFormula };
});
