# Excel Basics Lab

**An interactive website that teaches Excel formulas by having learners write them.**

Each lesson explains one concept in plain language, with a business example, and then gives the learner a
practice spreadsheet with a task like *"In E2, calculate revenue."* The learner types a real Excel formula and
the site checks it. If the answer is wrong, the site explains **why**. It doesn't just say "incorrect."

> 🔗 **Live site:** `https://maksymilianwroblew-lang.github.io/bmis235-html-final/`

---

## Why this project (BMIS context)

Spreadsheets are the most widely used information system in business. Budgets, sales reports, forecasts
and commission plans all run on them. Spreadsheet errors are also common and costly: a missing `$` or a
misplaced parenthesis can quietly break a report that people rely on for decisions.

Most tutorials show formulas but don't let you practice them, and practice files don't tell you what you
did wrong. Excel Basics Lab closes that gap:

| Problem | How this project addresses it |
|---|---|
| Learners watch tutorials but don't practice | Every lesson ends with hands-on tasks in a live grid |
| "Wrong answer" with no explanation | Targeted feedback for common mistakes (missing `=`, hard-coded numbers, missing `$`, order of operations, missing `FALSE` in VLOOKUP) |
| Examples feel abstract | Every lesson uses business data: budgets, sales by region, invoices, commission |
| Needs software or accounts | Runs in any browser with no install or login. Hosted free on GitHub Pages |

## Features

- **10 lessons, 21 hands-on steps**, from first formula to a capstone commission model
- **A working formula engine** written from scratch in JavaScript. It supports cell references, ranges,
  `$` absolute references, operators, comparisons, and 23 functions
- **Answer checking by result, not exact text.** `=B2+B3+B4` and `=SUM(B2:B4)` are both accepted
- **Real fill-down simulation.** The learner's formula is copied down the column exactly like Excel's fill
  handle, so relative/absolute reference mistakes appear in red right in the grid
- **Excel-like interaction:** click or drag cells to insert references, a live result preview, and a cell inspector
- **Hints and "show answer"** for when learners get stuck
- **Progress saved** in the browser, so learners can close the tab and pick up where they left off
- **Responsive** design that works on laptops and phones
- **Automated tests** (37 checks) that run on every push using GitHub Actions

## Curriculum

| # | Lesson | Skills |
|---|---|---|
| 1 | Cells & your first formula | Cell addresses, the `=` sign, references vs. typed numbers |
| 2 | Math operators & order of operations | `+ - * / ^`, parentheses, profit margin |
| 3 | Fill down & relative references | Copying formulas down a column |
| 4 | SUM & ranges | Functions, arguments, `A1:A5` ranges |
| 5 | AVERAGE, MIN, MAX & COUNT | Summary statistics, `COUNT` vs `COUNTA` |
| 6 | Absolute references (`$`) | Locking assumption cells like a tax rate |
| 7 | IF: making decisions | Conditions, comparison operators, text results |
| 8 | COUNTIF & SUMIF | Totals by category (sales by region) |
| 9 | VLOOKUP: finding data | Looking up prices, exact match, `XLOOKUP` |
| 10 | Capstone: commission report | IF + `$` + SUM + AVERAGEIF together |

## How to use it

**Online:** open the GitHub Pages link above.

**On your computer:** download or clone this repository and double-click `index.html`. No server or
install is needed.

```bash
git clone https://github.com/maksymilianwroblew-lang/bmis235-html-final.git
cd bmis235-html-final
open index.html        # macOS  (Windows: start index.html)
```

## Publishing with GitHub Pages

1. Push this repository to GitHub.
2. Open the repository's **Settings → Pages**.
3. Under **Build and deployment**, choose **Deploy from a branch**, branch **main**, folder **/ (root)**, then click **Save**.
4. After a minute or two, the site is live at `https://maksymilianwroblew-lang.github.io/bmis235-html-final/`.

## Project structure

```
bmis235-html-final/
├── index.html            Page layout
├── css/styles.css        Visual design (Excel-inspired green theme, responsive)
├── js/
│   ├── formula.js        Formula engine: tokenizer → parser → evaluator, plus fill-down logic
│   ├── checker.js        Grades a formula and writes beginner-friendly feedback
│   ├── lessons.js        All course content (edit this to add or change lessons)
│   └── app.js            User interface: navigation, grid, formula bar, saved progress
├── tests/run-tests.js    Automated tests (engine, checker, and every lesson's solution)
├── .github/workflows/    GitHub Actions: runs the tests on every push
└── package.json
```

### How it works

1. **Tokenizer:** breaks `=SUM(E2:E6)*$H$1` into pieces: function name, range, operator, absolute reference.
2. **Parser:** builds a tree that follows Excel's order of operations, and produces friendly error messages
   (for example, *"There's no function called SUMM. Did you mean SUM?"*).
3. **Evaluator:** calculates the result against the lesson's data. Errors such as `#DIV/0!`, `#N/A` and
   circular references are handled like Excel does.
4. **Checker:** fills the learner's formula down the target cells (shifting relative references and keeping
   `$` references fixed), compares each row to the reference solution, and explains the first mismatch.

## Running the tests

Requires [Node.js](https://nodejs.org/) 18 or newer. There are no other dependencies.

```bash
npm test
```

The suite checks the formula engine, confirms that common mistakes are caught, and solves every lesson
step to make sure the course content is correct.

## Adding a lesson

Open `js/lessons.js`, copy an existing lesson object, and change its `concept`, `cells` (starting data) and
`tasks`. Each task needs a `target` cell, a reference `solution`, and a `hint`. Add `fillTo` for fill-down
tasks and `mustUse: ['FUNCTIONNAME']` to require a specific function. Then run `npm test`.

## Future improvements

- More lessons: text functions, dates, PivotTables, charts, data validation
- A final quiz and a printable certificate of completion
- An instructor dashboard to see class progress
- A "free play" sandbox sheet

## Credits

Created by **[Your Name]** as the final project for **[Course name / number]**, [Semester Year].
Built with plain HTML, CSS and JavaScript, using no frameworks or external libraries.

Licensed under the MIT License. See [LICENSE](LICENSE).
