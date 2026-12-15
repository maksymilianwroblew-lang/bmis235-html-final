/*
 * formula.js — a small Excel-style formula engine, written for teaching.
 *
 * Supports: numbers, "text", TRUE/FALSE, cell references (A1, $A$1, A$1),
 * ranges (A1:B5), + - * / ^ & % and comparisons (= <> < > <= >=), plus a set
 * of common functions (SUM, AVERAGE, IF, COUNTIF, SUMIF, VLOOKUP, XLOOKUP ...).
 *
 * Errors are returned as FormulaError values (like Excel's #DIV/0!) rather
 * than thrown, so one bad cell never crashes the sheet. Syntax mistakes throw
 * ParseError with a beginner-friendly message.
 *
 * Works in the browser (window.FormulaEngine) and in Node (module.exports).
 */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.FormulaEngine = api;
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  /* ---------- Error types ---------- */

  class FormulaError {
    constructor(code, detail) {
      this.code = code;
      this.detail = detail || '';
    }
    toString() { return this.code; }
  }

  class ParseError extends Error {}

  const isErr = (v) => v instanceof FormulaError;

  /* ---------- Cell address helpers ---------- */

  function colToNum(col) {
    let n = 0;
    for (const ch of col.toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
    return n;
  }

  function numToCol(n) {
    let s = '';
    while (n > 0) {
      const m = (n - 1) % 26;
      s = String.fromCharCode(65 + m) + s;
      n = Math.floor((n - 1) / 26);
    }
    return s;
  }

  const refName = (col, row) => numToCol(col) + row;

  function parseRef(text) {
    const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(String(text).trim());
    if (!m || +m[2] < 1) return null;
    return { col: colToNum(m[1]), row: +m[2] };
  }

  /* ---------- Tokenizer ---------- */

  // A cell reference must not be directly followed by a letter, digit or "("
  // (so LOG10( is treated as a function name, not cell LOG10).
  const REF_RE = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)(?![A-Za-z0-9_(])/;

  function tokenize(src) {
    const tokens = [];
    let i = 0;
    while (i < src.length) {
      const ch = src[i];
      if (/\s/.test(ch)) { i++; continue; }

      if (ch === '"') {
        let j = i + 1;
        let s = '';
        for (;;) {
          if (j >= src.length) throw new ParseError('A piece of text is missing its closing quote (").');
          if (src[j] === '"') {
            if (src[j + 1] === '"') { s += '"'; j += 2; continue; }
            break;
          }
          s += src[j++];
        }
        tokens.push({ type: 'str', value: s });
        i = j + 1;
        continue;
      }

      const rest = src.slice(i);
      let m = REF_RE.exec(rest);
      if (m) {
        tokens.push({
          type: 'ref',
          text: m[0].toUpperCase(),
          col: colToNum(m[2]),
          row: +m[4],
        });
        i += m[0].length;
        continue;
      }

      m = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(rest);
      if (m) {
        tokens.push({ type: 'num', value: parseFloat(m[0]) });
        i += m[0].length;
        continue;
      }

      m = /^[A-Za-z_][A-Za-z0-9_.]*/.exec(rest);
      if (m) {
        tokens.push({ type: 'ident', value: m[0].toUpperCase() });
        i += m[0].length;
        continue;
      }

      const two = src.substr(i, 2);
      if (two === '<>' || two === '<=' || two === '>=') {
        tokens.push({ type: 'op', value: two });
        i += 2;
        continue;
      }
      if ('+-*/^&=<>%'.includes(ch)) { tokens.push({ type: 'op', value: ch }); i++; continue; }
      if ('(),:'.includes(ch)) { tokens.push({ type: ch }); i++; continue; }
      if (ch === ';') throw new ParseError('Use commas (,) to separate the inputs to a function, not semicolons.');
      if (ch === '“' || ch === '”') throw new ParseError('Those are "curly" quotes. Use straight quotes (") around text.');
      throw new ParseError(`"${ch}" isn't something Excel understands in a formula.`);
    }
    return tokens;
  }

  /* ---------- Parser (recursive descent) ---------- */

  function parse(formula) {
    let src = String(formula).trim();
    if (src.startsWith('=')) src = src.slice(1);
    if (!src.trim()) throw new ParseError('The formula is empty. Type something after the = sign.');

    const tokens = tokenize(src);
    let pos = 0;
    const peek = () => tokens[pos];
    const next = () => tokens[pos++];
    const isOp = (t, ...ops) => t && t.type === 'op' && ops.includes(t.value);

    function comparison() {
      let l = concat();
      while (isOp(peek(), '=', '<>', '<', '>', '<=', '>=')) {
        const op = next().value;
        l = { t: 'bin', op, l, r: concat() };
      }
      return l;
    }
    function concat() {
      let l = additive();
      while (isOp(peek(), '&')) { next(); l = { t: 'bin', op: '&', l, r: additive() }; }
      return l;
    }
    function additive() {
      let l = term();
      while (isOp(peek(), '+', '-')) {
        const op = next().value;
        l = { t: 'bin', op, l, r: term() };
      }
      return l;
    }
    function term() {
      let l = power();
      while (isOp(peek(), '*', '/')) {
        const op = next().value;
        l = { t: 'bin', op, l, r: power() };
      }
      return l;
    }
    function power() {
      let l = unary();
      while (isOp(peek(), '^')) { next(); l = { t: 'bin', op: '^', l, r: unary() }; }
      return l;
    }
    function unary() {
      if (isOp(peek(), '-')) { next(); return { t: 'neg', e: unary() }; }
      if (isOp(peek(), '+')) { next(); return unary(); }
      return postfix();
    }
    function postfix() {
      let e = primary();
      while (isOp(peek(), '%')) { next(); e = { t: 'pct', e }; }
      return e;
    }
    function primary() {
      const t = next();
      if (!t) throw new ParseError('The formula ends too early. Is something missing at the end?');
      if (t.type === 'num') return { t: 'num', v: t.value };
      if (t.type === 'str') return { t: 'str', v: t.value };

      if (t.type === 'ref') {
        if (t.row < 1) throw new ParseError(`${t.text} isn't a real cell. Rows start at 1.`);
        if (peek() && peek().type === ':') {
          next();
          const t2 = next();
          if (!t2 || t2.type !== 'ref') throw new ParseError('A range needs a cell on both sides of the colon, like A1:A5.');
          if (t2.row < 1) throw new ParseError(`${t2.text} isn't a real cell. Rows start at 1.`);
          return {
            t: 'range',
            c1: Math.min(t.col, t2.col), r1: Math.min(t.row, t2.row),
            c2: Math.max(t.col, t2.col), r2: Math.max(t.row, t2.row),
            text: `${t.text}:${t2.text}`,
          };
        }
        return { t: 'ref', col: t.col, row: t.row, text: t.text };
      }

      if (t.type === 'ident') {
        if (peek() && peek().type === '(') {
          next();
          const args = [];
          if (peek() && peek().type === ')') { next(); return { t: 'call', name: t.value, args }; }
          for (;;) {
            args.push(comparison());
            const s = next();
            if (!s) throw new ParseError(`${t.value}( is missing its closing parenthesis ")".`);
            if (s.type === ')') break;
            if (s.type !== ',') throw new ParseError(`Separate the inputs to ${t.value} with commas.`);
          }
          return { t: 'call', name: t.value, args };
        }
        if (t.value === 'TRUE') return { t: 'bool', v: true };
        if (t.value === 'FALSE') return { t: 'bool', v: false };
        throw new ParseError(
          `Excel doesn't know "${t.value}". If it's text, put it in quotes like "${t.value}". ` +
          'If it\'s a function, add parentheses after it.'
        );
      }

      if (t.type === '(') {
        const e = comparison();
        const c = next();
        if (!c || c.type !== ')') throw new ParseError('A "(" is missing its closing ")".');
        return e;
      }
      if (t.type === ')') throw new ParseError('There\'s an extra ")" or something missing before it.');
      if (t.type === ',') throw new ParseError('There\'s a comma in an unexpected place.');
      throw new ParseError(`Didn't expect "${t.value || t.type}" there. Is a cell or number missing?`);
    }

    const ast = comparison();
    if (pos < tokens.length) {
      const t = tokens[pos];
      if (t.type === ')') throw new ParseError('There\'s an extra ")" in the formula.');
      throw new ParseError(
        `Something is off near "${t.text || t.value || t.type}". Are you missing an operator like + or a comma?`
      );
    }
    validate(ast);
    return ast;
  }

  /* ---------- Validation (known functions, argument counts) ---------- */

  function editDistance(a, b) {
    const dp = Array.from({ length: a.length + 1 }, (_, i) => [i]);
    for (let j = 1; j <= b.length; j++) dp[0][j] = j;
    for (let i = 1; i <= a.length; i++) {
      for (let j = 1; j <= b.length; j++) {
        dp[i][j] = Math.min(
          dp[i - 1][j] + 1,
          dp[i][j - 1] + 1,
          dp[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)
        );
      }
    }
    return dp[a.length][b.length];
  }

  function validate(node) {
    if (!node || typeof node !== 'object') return;
    if (node.t === 'call') {
      const spec = FUNCTIONS[node.name];
      if (!spec) {
        let best = null;
        let bestD = 3;
        for (const name of Object.keys(FUNCTIONS)) {
          const d = editDistance(node.name, name);
          if (d < bestD) { best = name; bestD = d; }
        }
        throw new ParseError(
          `There's no function called ${node.name} here.` + (best ? ` Did you mean ${best}?` : '')
        );
      }
      const n = node.args.length;
      if (n < spec.min || n > spec.max) {
        const want = spec.min === spec.max ? `${spec.min}` :
          spec.max === Infinity ? `at least ${spec.min}` : `${spec.min} to ${spec.max}`;
        throw new ParseError(`${node.name} needs ${want} input${want === '1' ? '' : 's'}, but got ${n}. Usage: ${spec.usage}`);
      }
      node.args.forEach(validate);
    }
    if (node.l) validate(node.l);
    if (node.r) validate(node.r);
    if (node.e) validate(node.e);
  }

  /* ---------- Value helpers ---------- */

  const isRange = (v) => v !== null && typeof v === 'object' && v.range === true;

  function scalar(v) {
    if (isRange(v)) {
      if (v.rows.length === 1 && v.rows[0].length === 1) return v.rows[0][0];
      return new FormulaError('#VALUE!', 'A range of several cells was used where a single value was expected.');
    }
    return v;
  }

  const asRange = (v) => (isRange(v) ? v : { range: true, rows: [[v]] });
  const flat = (r) => r.rows.reduce((a, row) => a.concat(row), []);
  const isBlank = (v) => v === null || v === undefined || v === '';

  function toNumber(v) {
    if (isErr(v)) return v;
    if (isBlank(v)) return 0;
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (typeof v === 'string') {
      const n = Number(v.trim());
      if (v.trim() !== '' && !Number.isNaN(n)) return n;
      return new FormulaError('#VALUE!', `You can't do math with the text "${v}".`);
    }
    return new FormulaError('#VALUE!');
  }

  function toText(v) {
    if (isBlank(v)) return '';
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number') return String(+v.toPrecision(15));
    return String(v);
  }

  function toBool(v) {
    if (isErr(v)) return v;
    if (typeof v === 'boolean') return v;
    if (isBlank(v)) return false;
    if (typeof v === 'number') return v !== 0;
    const u = String(v).toUpperCase();
    if (u === 'TRUE') return true;
    if (u === 'FALSE') return false;
    return new FormulaError('#VALUE!', `"${v}" isn't TRUE or FALSE, so it can't be used as a test.`);
  }

  // Excel ordering: numbers < text < booleans; text comparison ignores case.
  function compare(a, b) {
    if (isBlank(a)) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0;
    if (isBlank(b)) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0;
    const rank = (v) => (typeof v === 'number' ? 0 : typeof v === 'string' ? 1 : 2);
    if (rank(a) !== rank(b)) return rank(a) < rank(b) ? -1 : 1;
    if (typeof a === 'string') { a = a.toLowerCase(); b = b.toLowerCase(); }
    if (typeof a === 'boolean') { a = +a; b = +b; }
    return a < b ? -1 : a > b ? 1 : 0;
  }

  function applyCompare(op, c) {
    switch (op) {
      case '=': return c === 0;
      case '<>': return c !== 0;
      case '<': return c < 0;
      case '>': return c > 0;
      case '<=': return c <= 0;
      case '>=': return c >= 0;
    }
    return false;
  }

  function binary(op, a, b) {
    if (isErr(a)) return a;
    if (isErr(b)) return b;
    if (op === '&') return toText(a) + toText(b);
    if (['=', '<>', '<', '>', '<=', '>='].includes(op)) return applyCompare(op, compare(a, b));
    const x = toNumber(a);
    if (isErr(x)) return x;
    const y = toNumber(b);
    if (isErr(y)) return y;
    switch (op) {
      case '+': return x + y;
      case '-': return x - y;
      case '*': return x * y;
      case '/': return y === 0 ? new FormulaError('#DIV/0!', 'The formula divides by zero (or by an empty cell).') : x / y;
      case '^': return Math.pow(x, y);
    }
    return new FormulaError('#VALUE!');
  }

  /* ---------- Criteria (for COUNTIF / SUMIF / AVERAGEIF) ---------- */

  function wildcardRegex(pattern) {
    let re = '';
    for (let i = 0; i < pattern.length; i++) {
      const ch = pattern[i];
      if (ch === '~' && i + 1 < pattern.length) { re += pattern[++i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); continue; }
      if (ch === '*') re += '[\\s\\S]*';
      else if (ch === '?') re += '[\\s\\S]';
      else re += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
    }
    return new RegExp('^' + re + '$', 'i');
  }

  const numericValue = (v) => {
    if (typeof v === 'number') return v;
    if (typeof v === 'string' && v.trim() !== '' && !Number.isNaN(Number(v))) return Number(v);
    return null;
  };

  function makeMatcher(crit) {
    if (isErr(crit)) return crit;
    if (typeof crit === 'number') return (v) => numericValue(v) === crit;
    if (typeof crit === 'boolean') return (v) => v === crit;
    const text = toText(crit);
    const m = /^(<=|>=|<>|<|>|=)?([\s\S]*)$/.exec(text);
    const op = m[1] || '=';
    const operand = m[2];

    if (operand.trim() !== '' && !Number.isNaN(Number(operand))) {
      const n = Number(operand);
      return (v) => {
        const x = numericValue(v);
        if (x === null) return op === '<>';
        return applyCompare(op, x < n ? -1 : x > n ? 1 : 0);
      };
    }
    if (operand === '') {
      if (op === '=') return (v) => isBlank(v);
      if (op === '<>') return (v) => !isBlank(v);
    }
    if (op === '=' || op === '<>') {
      const re = wildcardRegex(operand);
      return (v) => (op === '=') === re.test(toText(v));
    }
    return (v) => typeof v === 'string' && applyCompare(op, compare(v, operand));
  }

  /* ---------- Functions ---------- */

  // Numbers from arguments: cells/ranges contribute only numeric cells (text
  // and blanks are skipped, like Excel); values typed directly are converted.
  function collectNumbers(args, nodes) {
    const out = [];
    for (let i = 0; i < args.length; i++) {
      const v = args[i];
      const fromCells = isRange(v) || (nodes[i] && nodes[i].t === 'ref');
      for (const c of fromCells ? flat(asRange(v)) : [v]) {
        if (isErr(c)) return c;
        if (fromCells) { if (typeof c === 'number') out.push(c); }
        else {
          const n = toNumber(c);
          if (isErr(n)) return n;
          out.push(n);
        }
      }
    }
    return out;
  }

  const sum = (xs) => xs.reduce((s, v) => s + v, 0);

  function roundHalfAway(x, digits) {
    const f = Math.pow(10, digits);
    const r = Math.round(Math.abs(x) * f + 1e-9) / f;
    return x < 0 ? -r : r;
  }

  function conditional(args, mode) {
    const range = asRange(args[0]);
    const matcher = makeMatcher(scalar(args[1]));
    if (isErr(matcher)) return matcher;
    const target = args.length > 2 ? asRange(args[2]) : range;
    let count = 0;
    let total = 0;
    for (let i = 0; i < range.rows.length; i++) {
      for (let j = 0; j < range.rows[i].length; j++) {
        if (!matcher(range.rows[i][j])) continue;
        if (mode === 'count') { count++; continue; }
        const v = target.rows[i] ? target.rows[i][j] : null;
        if (isErr(v)) return v;
        if (typeof v === 'number') { total += v; count++; }
      }
    }
    if (mode === 'count') return count;
    if (mode === 'sum') return total;
    return count ? total / count : new FormulaError('#DIV/0!', 'No cells matched, so there was nothing to average.');
  }

  function logical(args, isAnd) {
    let seen = false;
    let result = isAnd;
    for (const a of args) {
      const values = isRange(a) ? flat(a).filter((v) => !isBlank(v) && typeof v !== 'string') : [a];
      for (const v of values) {
        const b = toBool(v);
        if (isErr(b)) return b;
        seen = true;
        result = isAnd ? result && b : result || b;
      }
    }
    return seen ? result : new FormulaError('#VALUE!', 'There were no TRUE/FALSE values to check.');
  }

  const FUNCTIONS = {
    SUM: { min: 1, max: Infinity, usage: '=SUM(A1:A5)', fn: (a, n) => { const x = collectNumbers(a, n); return isErr(x) ? x : sum(x); } },
    AVERAGE: {
      min: 1, max: Infinity, usage: '=AVERAGE(A1:A5)',
      fn: (a, n) => {
        const x = collectNumbers(a, n);
        if (isErr(x)) return x;
        return x.length ? sum(x) / x.length : new FormulaError('#DIV/0!', 'There were no numbers to average.');
      },
    },
    MIN: { min: 1, max: Infinity, usage: '=MIN(A1:A5)', fn: (a, n) => { const x = collectNumbers(a, n); return isErr(x) ? x : x.length ? Math.min(...x) : 0; } },
    MAX: { min: 1, max: Infinity, usage: '=MAX(A1:A5)', fn: (a, n) => { const x = collectNumbers(a, n); return isErr(x) ? x : x.length ? Math.max(...x) : 0; } },
    COUNT: {
      min: 1, max: Infinity, usage: '=COUNT(A1:A5)',
      fn: (a) => a.reduce((c, v) => c + flat(asRange(v)).filter((x) => typeof x === 'number').length, 0),
    },
    COUNTA: {
      min: 1, max: Infinity, usage: '=COUNTA(A1:A5)',
      fn: (a) => a.reduce((c, v) => c + flat(asRange(v)).filter((x) => !isBlank(x)).length, 0),
    },
    ROUND: {
      min: 1, max: 2, usage: '=ROUND(A1, 2)',
      fn: (a) => {
        const x = toNumber(scalar(a[0]));
        if (isErr(x)) return x;
        const d = a.length > 1 ? toNumber(scalar(a[1])) : 0;
        if (isErr(d)) return d;
        return roundHalfAway(x, Math.trunc(d));
      },
    },
    ABS: { min: 1, max: 1, usage: '=ABS(A1)', fn: (a) => { const x = toNumber(scalar(a[0])); return isErr(x) ? x : Math.abs(x); } },
    IF: {
      min: 2, max: 3, usage: '=IF(A1>10, "Yes", "No")',
      fn: (a) => {
        const c = toBool(scalar(a[0]));
        if (isErr(c)) return c;
        if (c) return scalar(a[1]);
        return a.length > 2 ? scalar(a[2]) : false;
      },
    },
    AND: { min: 1, max: Infinity, usage: '=AND(A1>0, B1>0)', fn: (a) => logical(a, true) },
    OR: { min: 1, max: Infinity, usage: '=OR(A1>0, B1>0)', fn: (a) => logical(a, false) },
    NOT: { min: 1, max: 1, usage: '=NOT(A1>0)', fn: (a) => { const b = toBool(scalar(a[0])); return isErr(b) ? b : !b; } },
    COUNTIF: { min: 2, max: 2, usage: '=COUNTIF(B2:B6, "East")', fn: (a) => conditional(a, 'count') },
    SUMIF: { min: 2, max: 3, usage: '=SUMIF(B2:B6, "East", E2:E6)', fn: (a) => conditional(a, 'sum') },
    AVERAGEIF: { min: 2, max: 3, usage: '=AVERAGEIF(B2:B6, "East", E2:E6)', fn: (a) => conditional(a, 'avg') },
    VLOOKUP: {
      min: 3, max: 4, usage: '=VLOOKUP(D2, A2:B6, 2, FALSE)',
      fn: (a) => {
        const key = scalar(a[0]);
        if (isErr(key)) return key;
        const table = asRange(a[1]);
        const col = toNumber(scalar(a[2]));
        if (isErr(col)) return col;
        if (col < 1) return new FormulaError('#VALUE!', 'The column number must be 1 or more.');
        if (col > table.rows[0].length) return new FormulaError('#REF!', `The table only has ${table.rows[0].length} column(s), so column ${col} doesn't exist.`);
        const approx = a.length > 3 ? toBool(scalar(a[3])) : true;
        if (isErr(approx)) return approx;
        let found = -1;
        for (let i = 0; i < table.rows.length; i++) {
          const c = compare(table.rows[i][0], key);
          const sameType = typeof table.rows[i][0] === typeof key;
          if (!approx) { if (sameType && c === 0) { found = i; break; } }
          else if (sameType && c <= 0) found = i;
          else if (sameType && c > 0) break;
        }
        if (found < 0) return new FormulaError('#N/A', `"${toText(key)}" wasn't found in the first column of the table.`);
        return table.rows[found][Math.trunc(col) - 1];
      },
    },
    XLOOKUP: {
      min: 3, max: 4, usage: '=XLOOKUP(D2, A2:A6, B2:B6)',
      fn: (a) => {
        const key = scalar(a[0]);
        if (isErr(key)) return key;
        const look = flat(asRange(a[1]));
        const ret = flat(asRange(a[2]));
        if (look.length !== ret.length) return new FormulaError('#VALUE!', 'The lookup range and return range must be the same size.');
        for (let i = 0; i < look.length; i++) {
          if (typeof look[i] === typeof key && compare(look[i], key) === 0) return ret[i];
        }
        if (a.length > 3) return scalar(a[3]);
        return new FormulaError('#N/A', `"${toText(key)}" wasn't found in the lookup range.`);
      },
    },
    CONCAT: { min: 1, max: Infinity, usage: '=CONCAT(A1, " ", B1)', fn: (a) => a.map((v) => flat(asRange(v)).map(toText).join('')).join('') },
    CONCATENATE: { min: 1, max: Infinity, usage: '=CONCATENATE(A1, " ", B1)', fn: (a) => a.map((v) => toText(scalar(v))).join('') },
    UPPER: { min: 1, max: 1, usage: '=UPPER(A1)', fn: (a) => toText(scalar(a[0])).toUpperCase() },
    LOWER: { min: 1, max: 1, usage: '=LOWER(A1)', fn: (a) => toText(scalar(a[0])).toLowerCase() },
    LEN: { min: 1, max: 1, usage: '=LEN(A1)', fn: (a) => toText(scalar(a[0])).length },
    TRIM: { min: 1, max: 1, usage: '=TRIM(A1)', fn: (a) => toText(scalar(a[0])).trim().replace(/ {2,}/g, ' ') },
  };

  /* ---------- Evaluator ---------- */

  function evaluate(node, sheet) {
    switch (node.t) {
      case 'num':
      case 'str':
      case 'bool':
        return node.v;
      case 'ref':
        return sheet.getValue(node.col, node.row);
      case 'range': {
        const rows = [];
        for (let r = node.r1; r <= node.r2; r++) {
          const row = [];
          for (let c = node.c1; c <= node.c2; c++) row.push(sheet.getValue(c, r));
          rows.push(row);
        }
        return { range: true, rows };
      }
      case 'neg': { const v = toNumber(scalar(evaluate(node.e, sheet))); return isErr(v) ? v : -v; }
      case 'pct': { const v = toNumber(scalar(evaluate(node.e, sheet))); return isErr(v) ? v : v / 100; }
      case 'bin':
        return binary(node.op, scalar(evaluate(node.l, sheet)), scalar(evaluate(node.r, sheet)));
      case 'call': {
        const args = node.args.map((a) => evaluate(a, sheet));
        const out = FUNCTIONS[node.name].fn(args, node.args);
        return out === undefined ? null : out;
      }
    }
    return new FormulaError('#VALUE!');
  }

  function evaluateFormula(formula, sheet) {
    let ast;
    try {
      ast = parse(formula);
    } catch (e) {
      if (e instanceof ParseError) return new FormulaError('#NAME?', e.message);
      throw e;
    }
    const v = scalar(evaluate(ast, sheet));
    if (typeof v === 'number' && !Number.isFinite(v)) return new FormulaError('#NUM!', 'The result is too large to show.');
    return isBlank(v) ? 0 : v;
  }

  /* ---------- Sheet ---------- */

  class Sheet {
    constructor(cells) {
      this.raw = new Map();
      this.cache = new Map();
      this.inProgress = new Set();
      if (cells) for (const [k, v] of Object.entries(cells)) this.set(k, v);
    }

    set(ref, value) {
      const p = parseRef(ref);
      if (!p) throw new Error(`Bad cell reference: ${ref}`);
      const key = refName(p.col, p.row);
      if (isBlank(value)) this.raw.delete(key);
      else this.raw.set(key, value);
      this.cache.clear();
    }

    getRaw(ref) {
      const p = parseRef(ref);
      if (!p) return null;
      const key = refName(p.col, p.row);
      return this.raw.has(key) ? this.raw.get(key) : null;
    }

    getValue(col, row) {
      const key = refName(col, row);
      if (this.cache.has(key)) return this.cache.get(key);
      const raw = this.raw.has(key) ? this.raw.get(key) : null;
      let val = raw;
      if (typeof raw === 'string' && raw.startsWith('=')) {
        if (this.inProgress.has(key)) {
          return new FormulaError('#CIRC!', `${key} ends up referring to itself (a circular reference).`);
        }
        this.inProgress.add(key);
        try { val = evaluateFormula(raw, this); }
        finally { this.inProgress.delete(key); }
      }
      this.cache.set(key, val);
      return val;
    }

    valueAt(ref) {
      const p = parseRef(ref);
      return p ? this.getValue(p.col, p.row) : null;
    }

    clone() {
      const s = new Sheet();
      for (const [k, v] of this.raw) s.raw.set(k, v);
      return s;
    }
  }

  /* ---------- Formula utilities ---------- */

  // Shift relative references, exactly like copying/filling a formula in Excel.
  // "$" in front of a column or row locks that part.
  function shiftFormula(formula, dRow, dCol) {
    let out = '';
    let i = 0;
    const s = String(formula);
    while (i < s.length) {
      const ch = s[i];
      if (ch === '"') {
        let j = i + 1;
        while (j < s.length) {
          if (s[j] === '"') { if (s[j + 1] === '"') { j += 2; continue; } break; }
          j++;
        }
        out += s.slice(i, j + 1);
        i = j + 1;
        continue;
      }
      const prev = i > 0 ? s[i - 1] : '';
      if (!/[A-Za-z0-9_.]/.test(prev)) {
        const m = REF_RE.exec(s.slice(i));
        if (m) {
          let col = colToNum(m[2]);
          let row = +m[4];
          if (!m[1]) col += dCol || 0;
          if (!m[3]) row += dRow || 0;
          out += col < 1 || row < 1 ? '#REF!' : `${m[1]}${numToCol(col)}${m[3]}${row}`;
          i += m[0].length;
          continue;
        }
      }
      out += ch;
      i++;
    }
    return out;
  }

  // Every cell or range a formula points at, as {c1, r1, c2, r2}.
  function collectRefs(ast, out = []) {
    if (!ast || typeof ast !== 'object') return out;
    if (ast.t === 'ref') out.push({ c1: ast.col, r1: ast.row, c2: ast.col, r2: ast.row, text: ast.text });
    if (ast.t === 'range') out.push({ c1: ast.c1, r1: ast.r1, c2: ast.c2, r2: ast.r2, text: ast.text });
    if (ast.args) ast.args.forEach((a) => collectRefs(a, out));
    ['l', 'r', 'e'].forEach((k) => collectRefs(ast[k], out));
    return out;
  }

  function functionsUsed(ast, out = new Set()) {
    if (!ast || typeof ast !== 'object') return out;
    if (ast.t === 'call') { out.add(ast.name); ast.args.forEach((a) => functionsUsed(a, out)); }
    ['l', 'r', 'e'].forEach((k) => functionsUsed(ast[k], out));
    return out;
  }

  function formatValue(v) {
    if (isBlank(v)) return '';
    if (isErr(v)) return v.code;
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (typeof v === 'number') {
      const r = Math.round(v * 10000) / 10000;
      return r.toLocaleString('en-US', { maximumFractionDigits: 4, useGrouping: false });
    }
    return String(v);
  }

  function valuesEqual(a, b) {
    if (isErr(a) || isErr(b)) return isErr(a) && isErr(b) && a.code === b.code;
    if (typeof a === 'number' && typeof b === 'number') {
      return Math.abs(a - b) <= 1e-6 * Math.max(1, Math.abs(b));
    }
    if (typeof a === 'string' && typeof b === 'string') {
      return a.trim().toLowerCase() === b.trim().toLowerCase();
    }
    if (isBlank(a) && isBlank(b)) return true;
    return a === b;
  }

  return {
    parse,
    ParseError,
    FormulaError,
    Sheet,
    evaluateFormula,
    shiftFormula,
    collectRefs,
    functionsUsed,
    formatValue,
    valuesEqual,
    parseRef,
    refName,
    colToNum,
    numToCol,
    isError: isErr,
    FUNCTION_NAMES: Object.keys(FUNCTIONS),
  };
});
