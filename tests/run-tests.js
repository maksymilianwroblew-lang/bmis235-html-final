/*
 * Test suite — no dependencies. Run with:  npm test   (or: node tests/run-tests.js)
 */
'use strict';
const E = require('../js/formula.js');
const { checkAnswer } = require('../js/checker.js');
const LESSONS = require('../js/lessons.js');

let passed = 0;
let failed = 0;
function test(name, fn) {
  try { fn(); passed++; console.log(`  ✓ ${name}`); }
  catch (e) { failed++; console.log(`  ✗ ${name}\n      ${e.message}`); }
}
function eq(actual, expected, label) {
  const a = E.isError(actual) ? actual.code : actual;
  if (!E.valuesEqual(a, expected) && a !== expected) {
    throw new Error(`${label || ''} expected ${JSON.stringify(expected)}, got ${JSON.stringify(a)}`);
  }
}

const sheet = new E.Sheet({
  A1: 10, A2: 20, A3: 30, A4: 'text', A5: '',
  B1: 'East', B2: 'West', B3: 'East',
  C1: '=A1*2', C2: '=C1+A2',
  D1: '=D2', D2: '=D1',
});
const ev = (f) => E.evaluateFormula(f, sheet);

console.log('\nFormula engine');
test('arithmetic & precedence', () => { eq(ev('=2+3*4'), 14); eq(ev('=(2+3)*4'), 20); eq(ev('=2^3'), 8); eq(ev('=-2+5'), 3); });
test('percent', () => eq(ev('=50%*A2'), 10));
test('cell references', () => { eq(ev('=A1+A2'), 30); eq(ev('=$A$1+A$2'), 30); });
test('formulas that depend on formulas', () => eq(ev('=C2'), 40));
test('ranges in SUM skip text and blanks', () => eq(ev('=SUM(A1:A5)'), 60));
test('AVERAGE, MIN, MAX, COUNT, COUNTA', () => {
  eq(ev('=AVERAGE(A1:A3)'), 20); eq(ev('=MIN(A1:A3)'), 10); eq(ev('=MAX(A1:A3)'), 30);
  eq(ev('=COUNT(A1:A5)'), 3); eq(ev('=COUNTA(A1:A5)'), 4);
});
test('division by zero', () => eq(ev('=A1/0'), '#DIV/0!'));
test('math on text gives #VALUE!', () => eq(ev('=A4+1'), '#VALUE!'));
test('circular reference detected', () => eq(ev('=D1'), '#CIRC!'));
test('IF with numbers and text', () => {
  eq(ev('=IF(A1>5,"big","small")'), 'big'); eq(ev('=IF(B2="east",1,0)'), 0); eq(ev('=IF(B1="east",1,0)'), 1);
});
test('AND / OR / NOT', () => { eq(ev('=AND(A1>5,A2>5)'), true); eq(ev('=OR(A1>50,A2>50)'), false); eq(ev('=NOT(A1>50)'), true); });
test('COUNTIF / SUMIF / AVERAGEIF', () => {
  eq(ev('=COUNTIF(B1:B3,"East")'), 2);
  eq(ev('=SUMIF(B1:B3,"East",A1:A3)'), 40);
  eq(ev('=COUNTIF(A1:A3,">15")'), 2);
  eq(ev('=AVERAGEIF(A1:A3,">=20")'), 25);
  eq(ev('=COUNTIF(B1:B3,"E*")'), 2);
});
test('VLOOKUP exact & missing', () => {
  const s = new E.Sheet({ A1: 'x', B1: 1, A2: 'y', B2: 2 });
  eq(E.evaluateFormula('=VLOOKUP("y",A1:B2,2,FALSE)', s), 2);
  eq(E.evaluateFormula('=VLOOKUP("z",A1:B2,2,FALSE)', s), '#N/A');
  eq(E.evaluateFormula('=XLOOKUP("y",A1:A2,B1:B2)', s), 2);
});
test('ROUND rounds half away from zero', () => { eq(ev('=ROUND(2.5,0)'), 3); eq(ev('=ROUND(-2.5,0)'), -3); eq(ev('=ROUND(3.14159,2)'), 3.14); });
test('text joining with &', () => eq(ev('=B1&"-"&A1'), 'East-10'));
test('parse errors are friendly', () => {
  for (const bad of ['=SUMM(A1:A3)', '=SUM(A1:A3', '=A1+', '=East', '=IF(A1>1;2;3)']) {
    let threw = false;
    try { E.parse(bad); } catch (e) { threw = e instanceof E.ParseError; }
    if (!threw) throw new Error(`${bad} should be a ParseError`);
  }
  try { E.parse('=SUMM(A1)'); } catch (e) { if (!/Did you mean SUM/.test(e.message)) throw new Error(e.message); }
});
test('function names with digits are not cell refs', () => {
  let msg = '';
  try { E.parse('=LOG10(5)'); } catch (e) { msg = e.message; }
  if (!/no function called LOG10/.test(msg)) throw new Error('LOG10 should be read as a function name');
});
test('shiftFormula respects $ and strings', () => {
  eq(E.shiftFormula('=E2*$H$1', 2, 0), '=E4*$H$1');
  eq(E.shiftFormula('=A$1+$A1', 1, 1), '=B$1+$A2');
  eq(E.shiftFormula('=IF(B2="A1",SUM(C2:C3),0)', 1, 0), '=IF(B3="A1",SUM(C3:C4),0)');
});

console.log('\nChecker');
const base = new E.Sheet(LESSONS.find((l) => l.id === 'absolute').cells);
const absTask = LESSONS.find((l) => l.id === 'absolute').tasks[0];
test('accepts the right answer', () => { if (!checkAnswer(base, absTask, '=E2*$H$1').ok) throw new Error('rejected'); });
test('accepts equivalent answers (H$1 is enough for fill-down)', () => { if (!checkAnswer(base, absTask, '=$H$1*E2').ok || !checkAnswer(base, absTask, '=E2*H$1').ok) throw new Error('rejected'); });
test('catches a missing $ when filling down', () => {
  const r = checkAnswer(base, absTask, '=E2*H1');
  if (r.ok || !/first row works/.test(r.message)) throw new Error(r.message);
});
test('requires the = sign', () => { if (checkAnswer(base, absTask, 'E2*$H$1').kind !== 'no-equals') throw new Error(); });
test('rejects hard-coded numbers', () => { if (checkAnswer(base, absTask, '=540*0.08').kind !== 'hardcoded') throw new Error(); });
test('enforces the function being taught', () => {
  const sumLesson = LESSONS.find((l) => l.id === 'sum');
  const r = checkAnswer(new E.Sheet(sumLesson.cells), sumLesson.tasks[0], '=E2+E3+E4+E5+E6');
  if (r.kind !== 'must-use') throw new Error(r.kind);
});
test('order-of-operations mistake is caught', () => {
  const l = LESSONS.find((x) => x.id === 'operators');
  const r = checkAnswer(new E.Sheet(l.cells), l.tasks[1], '=B2-B3/B2');
  if (r.ok) throw new Error('should fail');
});
test('COUNTIF without $ fails when filled down', () => {
  const l = LESSONS.find((x) => x.id === 'conditional');
  if (checkAnswer(new E.Sheet(l.cells), l.tasks[0], '=COUNTIF(B2:B6,G2)').ok) throw new Error('should fail');
});
test('VLOOKUP without $ fails when filled down', () => {
  const l = LESSONS.find((x) => x.id === 'lookup');
  if (checkAnswer(new E.Sheet(l.cells), l.tasks[0], '=VLOOKUP(D2,A2:B6,2,FALSE)').ok) throw new Error('should fail');
});

console.log('\nLessons (every solution must pass, in order)');
const expected = {
  'cells': [1445, 1200 / 1445],
  'operators': [2400, 0.3],
  'fill-down': [540],
  'sum': [2926, 78],
  'stats': [585.2, 750, 22, 5],
  'absolute': [43.2],
  'if': ['Target met', 25],
  'conditional': [2, 1450],
  'lookup': [60, 180],
  'capstone': [27, 126.5, 31.625],
};
for (const lesson of LESSONS) {
  test(`${lesson.id}: ${lesson.title}`, () => {
    const s = new E.Sheet(lesson.cells);
    lesson.tasks.forEach((task, i) => {
      const r = checkAnswer(s, task, task.solution);
      if (!r.ok) throw new Error(`task ${i + 1}: ${r.message}`);
      eq(r.results[0].got, expected[lesson.id][i], `task ${i + 1}`);
      // apply the solution so later tasks can build on it
      r.results.forEach((res) => s.set(res.ref, res.formula));
    });
  });
}

console.log(`\n${passed} passed, ${failed} failed\n`);
process.exit(failed ? 1 : 0);
