/*
 * lessons.js — course content. Each lesson has:
 *   id, title, summary, concept (HTML), cells (starting data), tasks[]
 * Each task has:
 *   prompt (HTML), target, fillTo (optional, for fill-down), solution,
 *   mustUse (optional; "A|B" means either), hint, explain (shown on success),
 *   wrongTip / fillTip (optional extra coaching for common mistakes)
 *
 * To add a lesson, copy one of these objects and edit it. Run `npm test` to
 * confirm every solution passes the checker.
 */
(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  else root.LESSONS = api;
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  // Shared dataset: a small online store's product sales.
  const SALES = {
    A1: 'Product', B1: 'Region', C1: 'Price', D1: 'Units', E1: 'Revenue',
    A2: 'Laptop Stand', B2: 'East', C2: 45, D2: 12,
    A3: 'USB-C Hub', B3: 'West', C3: 30, D3: 25,
    A4: 'Desk Lamp', B4: 'East', C4: 22, D4: 18,
    A5: 'Webcam', B5: 'North', C5: 60, D5: 9,
    A6: 'Keyboard', B6: 'West', C6: 50, D6: 14,
  };
  const withRevenue = (extra) => Object.assign({}, SALES, {
    E2: '=C2*D2', E3: '=C3*D3', E4: '=C4*D4', E5: '=C5*D5', E6: '=C6*D6',
  }, extra || {});

  return [
    {
      id: 'cells',
      title: 'Cells & your first formula',
      summary: 'Cell addresses and the = sign',
      concept: `
        <p>A spreadsheet is a grid. Columns are lettered (A, B, C…) and rows are numbered (1, 2, 3…).
        Each box is a <strong>cell</strong>, and its <strong>address</strong> is its column letter plus its row number.
        So the cell in column B, row 3 is <code>B3</code>.</p>
        <p>A <strong>formula</strong> tells Excel to calculate something. Every formula starts with an equals sign:</p>
        <pre>=B2+B3</pre>
        <p>This means "add whatever is in B2 to whatever is in B3." The formula points at <em>cells</em> instead of
        typed-in numbers, so the answer updates by itself whenever B2 or B3 changes.</p>
        <div class="callout"><strong>Why it matters in business:</strong> budgets and forecasts change constantly.
        When your formulas use cell references, you change one number and every total that depends on it updates.</div>
        <p class="tip">💡 While typing a formula, click a cell in the grid to insert its address.</p>`,
      cells: {
        A1: 'Expense', B1: 'Monthly cost',
        A2: 'Rent', B2: 1200,
        A3: 'Utilities', B3: 180,
        A4: 'Internet', B4: 65,
        A5: 'Total',
        A6: 'Rent share',
      },
      tasks: [
        {
          prompt: 'In <b>B5</b>, write a formula that adds up the three monthly expenses in B2, B3 and B4.',
          target: 'B5',
          solution: '=B2+B3+B4',
          hint: 'Start with =, then join the three cell addresses with + signs.',
          explain: 'Excel added the values stored in B2, B3 and B4. If rent goes up, B5 recalculates automatically.',
        },
        {
          prompt: 'In <b>B6</b>, work out what share of the total goes to rent: divide the rent (B2) by the total (B5).',
          target: 'B6',
          solution: '=B2/B5',
          hint: 'Division uses a forward slash: /. You can point at B5 even though it holds a formula.',
          explain: 'Formulas can build on other formulas. In real Excel, press Ctrl+Shift+% to display 0.83 as 83%.',
        },
      ],
    },

    {
      id: 'operators',
      title: 'Math operators & order of operations',
      summary: '+ − * / ^ and parentheses',
      concept: `
        <p>Excel uses these math operators:</p>
        <table class="mini">
          <tr><th>Operator</th><th>Meaning</th><th>Example</th></tr>
          <tr><td><code>+</code></td><td>Add</td><td><code>=A1+A2</code></td></tr>
          <tr><td><code>-</code></td><td>Subtract</td><td><code>=A1-A2</code></td></tr>
          <tr><td><code>*</code></td><td>Multiply</td><td><code>=A1*A2</code></td></tr>
          <tr><td><code>/</code></td><td>Divide</td><td><code>=A1/A2</code></td></tr>
          <tr><td><code>^</code></td><td>Power</td><td><code>=A1^2</code></td></tr>
        </table>
        <p>Excel follows the <strong>order of operations</strong> you learned in math class: parentheses first, then powers,
        then multiplication and division, then addition and subtraction.</p>
        <pre>=2+3*4     → 14   (multiplies first)
=(2+3)*4   → 20   (parentheses first)</pre>
        <div class="callout"><strong>Why it matters in business:</strong> a missing pair of parentheses in a margin or
        growth-rate formula is one of the most common spreadsheet errors, and it can quietly throw off a report.</div>`,
      cells: {
        A1: 'Metric', B1: 'Amount',
        A2: 'Revenue', B2: 8000,
        A3: 'Cost of goods', B3: 5600,
        A4: 'Gross profit',
        A5: 'Profit margin',
      },
      tasks: [
        {
          prompt: 'In <b>B4</b>, calculate gross profit: revenue (B2) minus cost of goods (B3).',
          target: 'B4',
          solution: '=B2-B3',
          hint: 'Subtract one cell from the other with the - sign.',
          explain: 'Gross profit = revenue − cost of goods sold.',
        },
        {
          prompt: 'In <b>B5</b>, calculate profit margin: (revenue − cost) ÷ revenue. Write it using B2 and B3.',
          target: 'B5',
          solution: '=(B2-B3)/B2',
          hint: 'Put the subtraction in parentheses so it happens before the division: =(…)/B2',
          wrongTip: 'If you got a number near 8000, Excel divided before subtracting. Wrap the subtraction in parentheses.',
          explain: 'A 0.3 margin means 30 cents of every sales dollar is gross profit. =B4/B2 gives the same result.',
        },
      ],
    },

    {
      id: 'fill-down',
      title: 'Fill down & relative references',
      summary: 'One formula, many rows',
      concept: `
        <p>You rarely type a formula once. Usually you write it for the first row and then <strong>fill it down</strong>
        by dragging the small square in the cell's bottom-right corner (the <em>fill handle</em>) or pressing
        <kbd>Ctrl</kbd>+<kbd>D</kbd>.</p>
        <p>As the formula moves down, Excel shifts its references to match:</p>
        <pre>E2:  =C2*D2
E3:  =C3*D3
E4:  =C4*D4  …</pre>
        <p>These are called <strong>relative references</strong> because they're relative to the cell the formula is in.</p>
        <p class="tip">💡 In this lab, when you check a fill-down task, your formula is filled down automatically and
        every row is checked.</p>`,
      cells: Object.assign({}, SALES),
      tasks: [
        {
          prompt: 'In <b>E2</b>, calculate revenue as price × units. It will be filled down to <b>E6</b>.',
          target: 'E2',
          fillTo: 'E6',
          solution: '=C2*D2',
          hint: 'Multiply with *. Use the cells in row 2: price is C2, units is D2.',
          explain: 'One formula became five, and each row used its own price and units. That\'s relative referencing.',
        },
      ],
    },

    {
      id: 'sum',
      title: 'SUM & ranges',
      summary: 'Functions and the colon',
      concept: `
        <p>A <strong>function</strong> is a built-in calculation. You type its name, then its inputs (called
        <em>arguments</em>) inside parentheses:</p>
        <pre>=SUM(E2:E6)</pre>
        <p>The colon means "through," so <code>E2:E6</code> is a <strong>range</strong>: every cell from E2 down to E6.
        That's much easier than <code>=E2+E3+E4+E5+E6</code>, especially with 5,000 rows.</p>
        <p class="tip">💡 In Excel, <kbd>Alt</kbd>+<kbd>=</kbd> (<kbd>⌘</kbd>+<kbd>Shift</kbd>+<kbd>T</kbd> on Mac) inserts AutoSum.
        In this lab, drag across cells to insert a range.</p>
        <div class="callout"><strong>Why it matters in business:</strong> totals are the backbone of every sales
        report, budget and invoice.</div>`,
      cells: withRevenue({ A7: 'Total' }),
      tasks: [
        {
          prompt: 'In <b>E7</b>, use <code>SUM</code> to total all revenue (E2 to E6).',
          target: 'E7',
          solution: '=SUM(E2:E6)',
          mustUse: ['SUM'],
          hint: '=SUM( then the first cell, a colon, and the last cell, then close the parenthesis.',
          explain: 'SUM added every cell in the range. Insert a new row inside the range in Excel and the total still includes it.',
        },
        {
          prompt: 'In <b>D7</b>, use <code>SUM</code> to total the units sold.',
          target: 'D7',
          solution: '=SUM(D2:D6)',
          mustUse: ['SUM'],
          hint: 'Same idea, but with column D.',
          explain: 'The store sold 78 units in total.',
        },
      ],
    },

    {
      id: 'stats',
      title: 'AVERAGE, MIN, MAX & COUNT',
      summary: 'Quick summary statistics',
      concept: `
        <p>These functions work exactly like SUM. Give them a range:</p>
        <table class="mini">
          <tr><th>Function</th><th>Returns</th></tr>
          <tr><td><code>AVERAGE(range)</code></td><td>The mean of the numbers</td></tr>
          <tr><td><code>MAX(range)</code></td><td>The largest number</td></tr>
          <tr><td><code>MIN(range)</code></td><td>The smallest number</td></tr>
          <tr><td><code>COUNT(range)</code></td><td>How many cells hold <em>numbers</em></td></tr>
          <tr><td><code>COUNTA(range)</code></td><td>How many cells are <em>not empty</em> (text counts too)</td></tr>
        </table>
        <div class="callout"><strong>Why it matters in business:</strong> these give a quick read of any dataset:
        typical order size, best and worst performers, and how many records you have.</div>`,
      cells: withRevenue({
        G1: 'Summary', H1: 'Value',
        G2: 'Average revenue',
        G3: 'Best revenue',
        G4: 'Lowest price',
        G5: 'Products listed',
      }),
      tasks: [
        {
          prompt: 'In <b>H2</b>, find the average revenue per product.',
          target: 'H2',
          solution: '=AVERAGE(E2:E6)',
          mustUse: ['AVERAGE'],
          hint: '=AVERAGE(E2:E6)… but try typing it yourself!',
          explain: 'AVERAGE adds the numbers and divides by how many there are.',
        },
        {
          prompt: 'In <b>H3</b>, find the highest revenue of any product.',
          target: 'H3',
          solution: '=MAX(E2:E6)',
          mustUse: ['MAX'],
          hint: 'Which function returns the largest value?',
          explain: 'The USB-C Hub is the top earner at 750.',
        },
        {
          prompt: 'In <b>H4</b>, find the lowest <em>price</em> (column C).',
          target: 'H4',
          solution: '=MIN(C2:C6)',
          mustUse: ['MIN'],
          hint: 'MIN works like MAX. Make sure you point at the Price column.',
          explain: 'The Desk Lamp is the cheapest product at 22.',
        },
        {
          prompt: 'In <b>H5</b>, count how many products are listed, using <code>COUNT</code> or <code>COUNTA</code>.',
          target: 'H5',
          solution: '=COUNTA(A2:A6)',
          mustUse: ['COUNT|COUNTA'],
          hint: 'Product names are text, so COUNTA works on column A. COUNT works on a numeric column like C.',
          explain: 'COUNTA counts any non-empty cell. COUNT only counts numbers, so COUNT(A2:A6) would return 0.',
        },
      ],
    },

    {
      id: 'absolute',
      title: 'Absolute references ($)',
      summary: 'Locking a cell in place',
      concept: `
        <p>Sometimes a formula needs to point at <em>one fixed cell</em> no matter where it's copied, like a tax
        rate or exchange rate kept in a single cell.</p>
        <p>If you write <code>=E2*H1</code> and fill it down, Excel shifts it to <code>=E3*H2</code>, <code>=E4*H3</code>…
        but H2 and H3 are empty! A <strong>$</strong> sign locks a reference:</p>
        <table class="mini">
          <tr><th>Reference</th><th>When filled</th></tr>
          <tr><td><code>H1</code></td><td>Column and row both shift</td></tr>
          <tr><td><code>$H$1</code></td><td>Never shifts (absolute)</td></tr>
          <tr><td><code>H$1</code></td><td>Row is locked, column shifts</td></tr>
          <tr><td><code>$H1</code></td><td>Column is locked, row shifts</td></tr>
        </table>
        <p class="tip">💡 In Excel, press <kbd>F4</kbd> (<kbd>⌘</kbd>+<kbd>T</kbd> on Mac) after a reference to cycle through these.</p>
        <div class="callout"><strong>Why it matters in business:</strong> keeping assumptions like tax rates, growth
        rates and discounts in one labeled cell lets you run "what if" scenarios by changing a single number.</div>`,
      cells: withRevenue({ F1: 'Sales tax', G1: 'Tax rate', H1: 0.08 }),
      tasks: [
        {
          prompt: 'In <b>F2</b>, calculate sales tax as revenue × the tax rate in <b>H1</b>. It will be filled down to <b>F6</b>, so make sure H1 stays locked.',
          target: 'F2',
          fillTo: 'F6',
          solution: '=E2*$H$1',
          hint: 'Revenue (E2) should shift as you fill down, but the tax rate should not. Put $ before the H and before the 1.',
          fillTip: 'The tax-rate reference slid down to empty cells. Lock it with dollar signs: $H$1.',
          explain: 'E2 shifted row by row, while $H$1 stayed fixed. Change H1 to 0.1 in real Excel and every tax amount updates.',
        },
      ],
    },

    {
      id: 'if',
      title: 'IF: making decisions',
      summary: 'Different results for different conditions',
      concept: `
        <p><code>IF</code> checks a condition and returns one value if it's true and another if it's false:</p>
        <pre>=IF(test, value_if_true, value_if_false)
=IF(E2>=500, "Target met", "Below target")</pre>
        <p>Tests use comparison operators: <code>=</code> equal, <code>&lt;&gt;</code> not equal, <code>&gt;</code>,
        <code>&lt;</code>, <code>&gt;=</code>, <code>&lt;=</code>. Text always goes inside "double quotes."</p>
        <div class="callout"><strong>Why it matters in business:</strong> IF powers flags and rules like
        "reorder when stock &lt; 10," "approve if credit score ≥ 650," or "pay a bonus if sales beat target."</div>`,
      cells: withRevenue({ F1: 'Status', G1: 'Promo credit' }),
      tasks: [
        {
          prompt: 'In <b>F2</b>, show <code>"Target met"</code> if revenue is 500 or more, otherwise <code>"Below target"</code>. Fills down to F6.',
          target: 'F2',
          fillTo: 'F6',
          solution: '=IF(E2>=500,"Target met","Below target")',
          mustUse: ['IF'],
          hint: 'The test is E2>=500. Put both labels in double quotes, separated by commas.',
          wrongTip: 'Check your test (500 or more means >=) and that the labels are spelled exactly "Target met" and "Below target".',
          explain: 'Only the Desk Lamp (396) missed the target.',
        },
        {
          prompt: 'In <b>G2</b>, give a promo credit of <b>25</b> if the region (column B) is <code>"East"</code>, otherwise <b>0</b>. Fills down to G6.',
          target: 'G2',
          fillTo: 'G6',
          solution: '=IF(B2="East",25,0)',
          mustUse: ['IF'],
          hint: 'Compare text with =, and put the text in quotes: B2="East"',
          explain: 'IF can compare text as well as numbers. The comparison ignores capitalization, so "east" also matches.',
        },
      ],
    },

    {
      id: 'conditional',
      title: 'COUNTIF & SUMIF',
      summary: 'Totals by category',
      concept: `
        <p>These functions count or add up only the rows that match a condition (the <em>criteria</em>):</p>
        <pre>=COUNTIF(range, criteria)
=SUMIF(range, criteria, sum_range)</pre>
        <p><code>=SUMIF(B2:B6, "East", E2:E6)</code> means: look down B2:B6, and wherever it says East, add the
        matching revenue from E2:E6.</p>
        <p>Instead of typing "East," you can point at a cell that contains the category. Then one formula filled down works
        for every region. Lock the data ranges with $ so they don't slide.</p>
        <div class="callout"><strong>Why it matters in business:</strong> "Sales by region," "orders per customer"
        and "spend by department" are everyday management reports, and this is how you build them.</div>`,
      cells: withRevenue({
        G1: 'Region', H1: 'Products', I1: 'Revenue',
        G2: 'West', G3: 'East', G4: 'North',
      }),
      tasks: [
        {
          prompt: 'In <b>H2</b>, count how many products are in the region named in <b>G2</b>. Fills down to H4.',
          target: 'H2',
          fillTo: 'H4',
          solution: '=COUNTIF($B$2:$B$6,G2)',
          mustUse: ['COUNTIF'],
          hint: 'The range to search is the Region column, B2:B6 (locked with $). The criteria is the cell G2 (not locked).',
          fillTip: 'Lock the data range with $ ($B$2:$B$6) so it doesn\'t slide, and point at G2 for the region instead of typing it.',
          explain: 'The data range stayed locked while G2 → G3 → G4 shifted, so one formula covers every region.',
        },
        {
          prompt: 'In <b>I2</b>, total the revenue for the region in <b>G2</b>. Fills down to I4.',
          target: 'I2',
          fillTo: 'I4',
          solution: '=SUMIF($B$2:$B$6,G2,$E$2:$E$6)',
          mustUse: ['SUMIF'],
          hint: '=SUMIF(where to look, what to look for, what to add up). Lock both ranges.',
          fillTip: 'Lock both ranges with $ and point at the region cell in column G.',
          explain: 'West brings in the most revenue (1,450), even though it has the same number of products as East.',
        },
      ],
    },

    {
      id: 'lookup',
      title: 'VLOOKUP: finding data',
      summary: 'Pulling values from a table',
      concept: `
        <p>Lookups find a value in one table and bring back related information, like looking up a price in a price list:</p>
        <pre>=VLOOKUP(lookup_value, table, column_number, FALSE)
=VLOOKUP(D2, $A$2:$B$6, 2, FALSE)</pre>
        <ul>
          <li><strong>lookup_value</strong>: what to search for (the product name in D2)</li>
          <li><strong>table</strong>: where to search. VLOOKUP always searches the table's <em>first</em> column</li>
          <li><strong>column_number</strong>: which column of the table to return (2 = Price)</li>
          <li><strong>FALSE</strong>: exact match only. Always use it unless you know you need otherwise!</li>
        </ul>
        <p class="tip">💡 Newer Excel also has <code>XLOOKUP(lookup_value, lookup_range, return_range)</code>, which is simpler. It's accepted here too.</p>
        <div class="callout"><strong>Why it matters in business:</strong> lookups connect data, like prices to orders,
        customer IDs to names, or employee IDs to departments. It's the spreadsheet version of joining tables in a database.</div>`,
      cells: {
        A1: 'Product', B1: 'Price',
        A2: 'Laptop Stand', B2: 45,
        A3: 'USB-C Hub', B3: 30,
        A4: 'Desk Lamp', B4: 22,
        A5: 'Webcam', B5: 60,
        A6: 'Keyboard', B6: 50,
        D1: 'Order item', E1: 'Qty', F1: 'Unit price', G1: 'Line total',
        D2: 'Webcam', E2: 3,
        D3: 'Keyboard', E3: 2,
        D4: 'USB-C Hub', E4: 5,
      },
      tasks: [
        {
          prompt: 'In <b>F2</b>, look up the price of the item in <b>D2</b> from the price list (A2:B6). Fills down to F4.',
          target: 'F2',
          fillTo: 'F4',
          solution: '=VLOOKUP(D2,$A$2:$B$6,2,FALSE)',
          mustUse: ['VLOOKUP|XLOOKUP'],
          hint: '=VLOOKUP(D2, $A$2:$B$6, 2, FALSE). Lock the price list so it doesn\'t slide as you fill down.',
          wrongTip: 'Did you include FALSE as the last input? Without it, VLOOKUP assumes the list is sorted and can return the wrong row.',
          fillTip: 'Lock the price-list range with $ ($A$2:$B$6) so every row searches the whole list.',
          explain: 'Each order row found its product in the price list and pulled back the price.',
        },
        {
          prompt: 'In <b>G2</b>, calculate the line total: quantity × unit price. Fills down to G4.',
          target: 'G2',
          fillTo: 'G4',
          solution: '=E2*F2',
          hint: 'Multiply the Qty cell by the Unit price cell in the same row.',
          explain: 'That\'s how an invoice works: look up the price, then multiply by quantity.',
        },
      ],
    },

    {
      id: 'capstone',
      title: 'Capstone: commission report',
      summary: 'Put it all together',
      concept: `
        <p>Time to combine everything. The sales team earns commission on each product line, but <strong>only</strong>
        when its revenue reaches a minimum. The rules are kept in cells H1 and H2 so managers can change them later.</p>
        <p>You'll need IF, absolute references, SUM, and one new function:</p>
        <pre>=AVERAGEIF(range, criteria)</pre>
        <p>Criteria can include a comparison inside quotes. <code>"&gt;0"</code> means "greater than zero," so
        <code>=AVERAGEIF(F2:F6, "&gt;0")</code> averages only the commissions that were actually paid.</p>
        <div class="callout"><strong>Why it matters in business:</strong> this is a real compensation model. Because the
        rules live in cells instead of inside formulas, a manager can test "What if the rate were 6%?" in seconds.</div>`,
      cells: withRevenue({
        F1: 'Commission',
        G1: 'Commission rate', H1: 0.05,
        G2: 'Minimum sale', H2: 500,
        G4: 'Total commission',
        G5: 'Avg. paid commission',
      }),
      tasks: [
        {
          prompt: 'In <b>F2</b>: if revenue is at least the minimum sale (<b>H2</b>), commission is revenue × the rate (<b>H1</b>). Otherwise it\'s 0. Fills down to F6.',
          target: 'F2',
          fillTo: 'F6',
          solution: '=IF(E2>=$H$2,E2*$H$1,0)',
          mustUse: ['IF'],
          hint: '=IF(E2>=$H$2, E2*$H$1, 0). Lock both rule cells.',
          fillTip: 'Both rule cells (H1 and H2) need to be locked with $ signs.',
          explain: 'You combined a decision (IF), a calculation, and locked assumptions in one formula.',
        },
        {
          prompt: 'In <b>H4</b>, total all commission paid.',
          target: 'H4',
          solution: '=SUM(F2:F6)',
          mustUse: ['SUM'],
          hint: 'SUM the commission column.',
          explain: 'Total commission is 126.5.',
        },
        {
          prompt: 'In <b>H5</b>, use <code>AVERAGEIF</code> to average only the commissions greater than 0.',
          target: 'H5',
          solution: '=AVERAGEIF(F2:F6,">0")',
          mustUse: ['AVERAGEIF'],
          hint: '=AVERAGEIF(F2:F6, ">0"). The criteria goes in quotes.',
          wrongTip: 'A plain AVERAGE includes the 0 commission. This one should skip it.',
          explain: 'Four products earned commission, averaging 31.625 each. You\'ve finished the course! 🎉',
        },
      ],
    },
  ];
});
