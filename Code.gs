/**
 * Expense tracker — Google Apps Script
 *
 * Standalone Apps Script project tied to the sheet via SHEET_ID.
 * The website / iPhone send income and expenses here; they're written into the
 * leftmost (current month) tab, and every expense gets a category:
 *   1. the "Rules" tab (keyword → category, you can edit it),
 *   2. Claude (if ANTHROPIC_API_KEY is set in Script Properties) — the answer is saved to Rules,
 *   3. otherwise "Other".
 * Change a category in the sheet and the script remembers it for that merchant.
 *
 * Tabs: month tabs (leftmost = current) · Portfolio · Performance · Trades · Subscriptions · Debts · History · Rules
 * Also serves the Portfolio app (portfolio/index.html): run setupPortfolioApp() once.
 * Run setupAll() once after pasting the script.
 */

// Optional password so strangers who find your URL can't add rows.
// Put the same value in SECRET in index.html. Leave '' to disable.
const SECRET = '';

// The Google Sheet this script writes to
const SHEET_ID = '1wQ2eySwSZ--77U7EsHsgfLE-uo4hLtI-b7P81pQ4IwU';
function book_() { return SpreadsheetApp.openById(SHEET_ID); }

const FIRST_ROW = 5;    // first entry row
const LAST_ROW = 300;   // last entry row

// Which columns each entry type writes to: [name column, amount column]
const COLUMNS = {
  Income:  ['A', 'B'],
  Expense: ['C', 'D'],
};
const CAT_COL = 'E';    // expense category column

const CATEGORIES = [
  'Groceries', 'Cafe & restaurants', 'Delivery', 'Transport', 'Shopping', 'Health', 'Beauty',
  'Bills & phone', 'Subscriptions', 'Entertainment', 'Sport', 'Travel', 'Transfers', 'Other',
];

// Tabs that are not month tabs (kept to the right)
const SPECIAL_TABS = ['Portfolio', 'Performance', 'Trades', 'Subscriptions', 'Debts', 'History', 'Rules'];

/* ------------------------------------------------------------------ */
/* Setup, menu, triggers                                              */
/* ------------------------------------------------------------------ */

function onOpen(e) {
  if (!e) return;
  try {
    SpreadsheetApp.getUi()
      .createMenu('Budget')
      .addItem('Start new month', 'newMonth')
      .addItem('Categorize this month', 'categorizeCurrent')
      .addItem('Rebuild portfolio from Trades', 'buildPortfolio')
      .addItem('Rebuild history', 'rebuildHistory')
      .addItem('Rebuild performance', 'buildPerformance')
      .addItem('Update earnings in Calendar', 'syncEarnings')
      .addItem('Log due subscriptions', 'chargeSubscriptions')
      .addToUi();
  } catch (err) {}
}

/** Run once: creates triggers and any missing tabs, upgrades the current month tab (keeps its data). */
function setupAll() {
  const want = {
    onOpen:         function (b) { return b.forSpreadsheet(SHEET_ID).onOpen(); },
    onEditInstalled: function (b) { return b.forSpreadsheet(SHEET_ID).onEdit(); },
    autoNewMonth:   function (b) { return b.timeBased().onMonthDay(1).atHour(6); },
    logDaily:       function (b) { return b.timeBased().everyDays(1).atHour(22); },
    syncEarnings:   function (b) { return b.timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8); },
    chargeSubscriptions: function (b) { return b.timeBased().everyDays(1).atHour(9); },
  };
  const have = ScriptApp.getProjectTriggers().map(function (t) { return t.getHandlerFunction(); });
  Object.keys(want).forEach(function (fn) {
    if (have.indexOf(fn) === -1) want[fn](ScriptApp.newTrigger(fn)).create();
  });

  const ss = book_();
  if (!ss.getSheetByName('Rules')) buildRules_();
  if (!ss.getSheetByName('Trades')) buildTrades_();
  if (!ss.getSheetByName('Subscriptions')) buildSubscriptions_();
  buildPortfolio();
  orderTabs_();

  const cur = currentMonth_();
  if (cur) {
    buildLayout_(cur, cur.getName().replace(/\s+expenses$/, ''), true);
    categorizeCurrent();
  } else {
    newMonth();
  }
  logDaily();
}

/** Installable onEdit: learns categories, auto-categorizes typed expenses, rebuilds portfolio on trade edits. */
function onEditInstalled(e) {
  if (!e || !e.range) return;
  const sh = e.range.getSheet();
  const name = sh.getName();
  if (name === 'Trades') { if (e.range.getRow() > 1) { buildPortfolio(); scheduleHistory_(); } return; }
  if (name === 'Subscriptions') { if (e.range.getRow() > 1) refreshSubscriptions_(); return; }
  if (SPECIAL_TABS.indexOf(name) !== -1) return;

  const r0 = Math.max(e.range.getRow(), FIRST_ROW);
  const r1 = Math.min(e.range.getLastRow(), LAST_ROW);
  const c0 = e.range.getColumn(), c1 = e.range.getLastColumn();
  if (r1 < r0) return;
  const rows = sh.getRange('C' + r0 + ':E' + r1).getValues();

  rows.forEach(function (v, i) {
    const label = String(v[0] || '').trim();
    const cat = String(v[2] || '').trim();
    if (!label) return;
    if (c0 <= 5 && c1 >= 5 && cat && CATEGORIES.indexOf(cat) !== -1) {
      // You picked a category → remember it for this merchant
      addRule_(baseName_(label).toLowerCase(), cat, 'you');
    } else if (c0 <= 3 && c1 >= 3 && !cat) {
      // You typed an expense by hand → fill in its category
      sh.getRange(CAT_COL + (r0 + i)).setValue(classify_(label));
    }
  });
}

/** Monthly trigger (1st of the month): starts the new month tab unless it already exists. */
function autoNewMonth() {
  if (book_().getSheetByName(monthName_())) return;
  newMonth();
}

/* ------------------------------------------------------------------ */
/* Month tabs                                                         */
/* ------------------------------------------------------------------ */

function monthName_() {
  const tz = book_().getSpreadsheetTimeZone();
  const now = new Date();
  const next = new Date(now.getFullYear(), now.getMonth() + 1, 1);
  return Utilities.formatDate(now, tz, 'MMMyy').toLowerCase() + ' - ' +
         Utilities.formatDate(next, tz, 'MMMyy').toLowerCase();
}

/** Leftmost tab that isn't Portfolio/Trades/History/Rules. */
function currentMonth_() {
  const s = book_().getSheets()[0];
  return SPECIAL_TABS.indexOf(s.getName()) === -1 ? s : null;
}

/** Adds a fresh month tab as the leftmost (current) sheet. */
function newMonth() {
  const ss = book_();
  let name = monthName_();
  let n = 2;
  const base = name;
  while (ss.getSheetByName(name)) name = base + ' (' + n++ + ')';

  const sh = ss.insertSheet(name, 0);
  buildLayout_(sh, name, false);
  linkCash_();

  // Remove the default empty "Sheet1" if it's untouched
  const blank = ss.getSheetByName('Sheet1') || ss.getSheetByName('Лист1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);

  ss.setActiveSheet(sh);
}

/** Re-applies the layout to the current tab, keeping its entries. */
function rebuildCurrent() {
  const sh = currentMonth_();
  if (sh) buildLayout_(sh, sh.getName(), true);
}

function buildLayout_(sh, title, keepData) {
  const data = keepData ? sh.getRange('A' + FIRST_ROW + ':E' + LAST_ROW).getValues() : null;
  sh.clear();
  sh.clearConditionalFormatRules();
  sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  sh.getRange('A1:H' + LAST_ROW).clearDataValidations();
  if (data) sh.getRange('A' + FIRST_ROW + ':E' + LAST_ROW).setValues(data);

  sh.getRange('A1').setValue(title + '  expenses').setFontSize(14).setFontWeight('bold');

  // Totals row
  sh.getRange('A4:E4').setValues([['Income', '', 'Expenses', '', 'Category']]);
  sh.getRange('B4').setFormula('=SUM(B' + FIRST_ROW + ':B' + LAST_ROW + ')');
  sh.getRange('D4').setFormula('=SUM(D' + FIRST_ROW + ':D' + LAST_ROW + ')');
  sh.getRange('A4:B4').setBackground('#d9ead3');
  sh.getRange('C4:E4').setBackground('#f4cccc');
  sh.getRange('A4:E4').setFontWeight('bold');
  sh.getRange('B4:B' + LAST_ROW).setNumberFormat('#,##0');
  sh.getRange('D4:D' + LAST_ROW).setNumberFormat('#,##0');

  // Category dropdown
  sh.getRange(CAT_COL + FIRST_ROW + ':' + CAT_COL + LAST_ROW).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(CATEGORIES, true).setAllowInvalid(true).build());

  // Summary on the right
  sh.getRange('G1:G3').setValues([['1 доллар в тг'], ['Net worth'], ['Left this month']]);
  sh.getRange('H1').setFormula('=GOOGLEFINANCE("CURRENCY:USDKZT")').setNumberFormat('#,##0.00');
  sh.getRange('H2').setFormula('=NetWorthKZT').setNumberFormat('#,##0 "₸"');
  sh.getRange('H3').setFormula('=B4-D4').setNumberFormat('#,##0 "₸"');
  sh.getRange('G2:H3').setFontWeight('bold').setBackground('#cfe2f3');

  const c0 = 6;
  sh.getRange('G' + (c0 - 1) + ':H' + (c0 - 1)).setValues([['Spent by category', '₸']])
    .setFontWeight('bold').setBackground('#f4cccc');
  CATEGORIES.forEach(function (c, i) {
    const row = c0 + i;
    sh.getRange('G' + row).setValue(c);
    sh.getRange('H' + row).setFormula('=SUMPRODUCT((' + CAT_COL + FIRST_ROW + ':' + CAT_COL + LAST_ROW +
      '=G' + row + ')*D' + FIRST_ROW + ':D' + LAST_ROW + ')');
  });
  const cLast = c0 + CATEGORIES.length - 1;
  sh.getRange('H' + c0 + ':H' + cLast).setNumberFormat('#,##0');

  sh.insertChart(sh.newChart().asPieChart()
    .addRange(sh.getRange('G' + c0 + ':H' + cLast))
    .setOption('title', 'Where the money went')
    .setOption('pieHole', 0.4)
    .setOption('legend', { position: 'right' })
    .setPosition(c0 - 1, 10, 0, 0)
    .setOption('width', 460).setOption('height', 300)
    .build());

  [180, 100, 240, 100, 150, 20, 150, 110].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.setFrozenRows(4);

  // Red when negative
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setFontColor('#c5221f')
      .setRanges([sh.getRange('H2:H3')]).build(),
  ]);
}

/** Fills empty categories in the current month tab. */
function categorizeCurrent() {
  const sh = currentMonth_();
  if (!sh) return;
  const rng = sh.getRange('C' + FIRST_ROW + ':E' + LAST_ROW);
  const v = rng.getValues();
  let changed = false;
  v.forEach(function (r) {
    if (String(r[0]).trim() && !String(r[2]).trim()) { r[2] = classify_(r[0]); changed = true; }
  });
  if (changed) sh.getRange(CAT_COL + FIRST_ROW + ':' + CAT_COL + LAST_ROW).setValues(v.map(function (r) { return [r[2]]; }));
}

/* ------------------------------------------------------------------ */
/* Categories: Rules tab + Claude                                     */
/* ------------------------------------------------------------------ */

// Starter keywords (lowercase, matched anywhere in the merchant name)
const SEED_RULES = {
  'Groceries': ['daily', 'magnum', 'small', 'galmart', 'anvar', 'ramstore', 'metro', 'interfood', 'toimart', 'arbuz',
                'fresh market', 'korzinka', 'grocer', 'продукт', 'супермаркет'],
  'Cafe & restaurants': ['bahandi', 'kfc', 'mcdonald', 'burger', 'starbucks', 'coffee', 'кофе', 'cafe', 'кафе',
                'salam bro', 'del papa', 'dodo', 'papa john', 'hardee', 'tanuki', 'cinnabon', 'restaurant',
                'ресторан', 'lunch', 'обед', 'doner', 'донер', 'pizza', 'пицц', 'sushi'],
  'Delivery': ['wolt', 'glovo', 'yandex eda', 'яндекс еда', 'chocofood', 'food delivery', 'delivery', 'доставка'],
  'Transport': ['yandex go', 'yandex.go', 'yandex taxi', 'uklon', 'indriver', 'indrive', 'onay', 'taxi', 'такси',
                'helios', 'sinooil', 'qazaq oil', 'gazprom', 'azs', 'азс', 'parking', 'парковк', 'transport', 'bus'],
  'Shopping': ['technodom', 'sulpak', 'mechta', 'zara', 'h&m', 'lc waikiki', 'wildberries', 'ozon', 'lamoda',
                'ikea', 'decathlon', 'uniqlo', 'temu', 'aliexpress', 'kaspi magazin', 'shop', 'store'],
  'Health': ['apteka', 'аптека', 'europharma', 'sadyhan', 'biosfera', 'invivo', 'olymp', 'clinic', 'клиник',
                'pharm', 'dentist', 'стоматолог'],
  'Beauty': ['barber', 'haircut', 'стрижк', 'salon', 'салон', 'chop-chop', 'oldboy', 'nail', 'spa', 'cosmetic'],
  'Bills & phone': ['beeline', 'kcell', 'activ', 'tele2', 'altel', 'kazakhtelecom', 'alseco', 'ерц', 'energo',
                'коммунал', 'internet', 'интернет'],
  'Subscriptions': ['apple.com', 'apple com', 'icloud', 'netflix', 'spotify', 'youtube', 'google', 'openai',
                'chatgpt', 'anthropic', 'claude', 'yandex plus', 'kinopoisk', 'ivi', 'subscription', 'подписк'],
  'Entertainment': ['kinopark', 'chaplin', 'cinema', 'кино', 'steam', 'playstation', 'ticketon', 'bowling', 'concert'],
  'Sport': ['fitness', 'фитнес', 'gym', 'invictus', 'world class', 'pool', 'бассейн', 'sport'],
  'Travel': ['air astana', 'flyarystan', 'scat', 'aviata', 'booking', 'airbnb', 'hotel', 'отель', 'chocotravel',
                'qazaq air', 'ktzh', 'airport', 'аэропорт'],
};

function buildRules_() {
  const ss = book_();
  const sh = ss.getSheetByName('Rules') || ss.insertSheet('Rules', ss.getSheets().length);
  sh.clear();
  const rows = [];
  Object.keys(SEED_RULES).forEach(function (cat) {
    SEED_RULES[cat].forEach(function (kw) { rows.push([kw, cat, 'starter']); });
  });
  sh.getRange('A1:C1').setValues([['Keyword (lowercase, part of merchant name)', 'Category', 'Source']])
    .setFontWeight('bold').setBackground('#cfe2f3');
  sh.getRange(2, 1, rows.length, 3).setValues(rows);
  sh.getRange('B2:B2000').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(CATEGORIES, true).setAllowInvalid(false).build());
  sh.setFrozenRows(1);
  [300, 170, 90].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange('E1').setValue('Longer keywords win. Source: starter = built in, ai = Claude guessed, you = you changed a category in a month tab.');
}

/** [[keyword, category]] sorted longest keyword first. */
function rules_() {
  const sh = book_().getSheetByName('Rules');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues()
    .map(function (r) { return [String(r[0]).trim().toLowerCase(), String(r[1]).trim()]; })
    .filter(function (r) { return r[0] && r[1]; })
    .sort(function (a, b) { return b[0].length - a[0].length; });
}

function addRule_(keyword, category, source) {
  keyword = String(keyword || '').trim().toLowerCase();
  if (!keyword || CATEGORIES.indexOf(category) === -1) return;
  const ss = book_();
  const sh = ss.getSheetByName('Rules') || (buildRules_(), ss.getSheetByName('Rules'));
  const last = sh.getLastRow();
  const keys = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues() : [];
  const i = keys.findIndex(function (r) { return String(r[0]).trim().toLowerCase() === keyword; });
  if (i !== -1) sh.getRange(i + 2, 2, 1, 2).setValues([[category, source]]);
  else sh.getRange(last + 1, 1, 1, 3).setValues([[keyword, category, source]]);
}

/** "Magnum Almaty_12/07" or "Daily Forum_12/07 (ice cream)" → the merchant part */
function baseName_(label) {
  return String(label || '').replace(/_\d{2}\/\d{2}.*$/, '').trim();
}

/** Picks a category for a merchant / expense name. */
function classify_(name) {
  const base = baseName_(name);
  const n = base.toLowerCase();
  if (!n) return '';
  const rules = rules_();
  for (let i = 0; i < rules.length; i++) {
    if (n.indexOf(rules[i][0]) !== -1) return rules[i][1];
  }
  const ai = aiCategory_(base);
  if (ai) {
    if (ai !== 'Other') addRule_(n, ai, 'ai');
    return ai;
  }
  return 'Other';
}

/**
 * Asks Claude which category a merchant belongs to. Returns null when no API key is set or the call fails.
 * Add the key once: Apps Script editor → Project Settings → Script Properties → ANTHROPIC_API_KEY.
 */
function aiCategory_(merchant) {
  const key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key) return null;
  try {
    const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
      method: 'post',
      contentType: 'application/json',
      muteHttpExceptions: true,
      headers: {
        'x-api-key': key,
        'anthropic-version': '2026-10-21',
        'anthropic-beta': 'server-side-fallback-2026-07-01',
      },
      payload: JSON.stringify({
        model: 'claude-opus-5-5',
        max_tokens: 1024,
        fallbacks: 'default',
        output_config: {
          effort: 'low',
          format: {
            type: 'json_schema',
            schema: {
              type: 'object',
              properties: { category: { type: 'string', enum: CATEGORIES } },
              required: ['category'],
              additionalProperties: false,
            },
          },
        },
        system: 'You sort card payments made in Kazakhstan (Almaty / Astana) into budget categories. ' +
                'You get the merchant name exactly as Apple Wallet or a bank shows it, often in caps, ' +
                'with a city or branch, in English, Russian or Kazakh. Pick the single best category. ' +
                'Use "Other" only when the name gives no clue.',
        messages: [{ role: 'user', content: 'Merchant: ' + merchant }],
      }),
    });
    if (res.getResponseCode() !== 200) {
      console.warn('Claude API ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
      return null;
    }
    const data = JSON.parse(res.getContentText());
    if (data.stop_reason !== 'end_turn') return null;
    const block = (data.content || []).find(function (b) { return b.type === 'text'; });
    const cat = block && JSON.parse(block.text).category;
    return CATEGORIES.indexOf(cat) !== -1 ? cat : null;
  } catch (err) {
    console.warn('Claude API error: ' + err);
    return null;
  }
}

/** Try it from the editor: Run → testAi */
function testAi() {
  ['MAGNUM CASH&CARRY ALMATY', 'YANDEX.GO', 'TOO KOFEMANIYA', 'IP SADYKOV', 'Steam Purchase'].forEach(function (m) {
    console.log(m + ' → ' + (aiCategory_(m) || '(no key / failed)'));
  });
}

/* ------------------------------------------------------------------ */
/* Portfolio (built from the Trades tab)                              */
/* ------------------------------------------------------------------ */

// Starting holdings, used only to seed the Trades tab the first time.
// [ticker, name, market, shares, buy price per share ($ for US, ₸ for KZ)]
const START_HOLDINGS = [
  ['NASDAQ:AMZN',  'Amazon',      'US', 5,  238],
  ['NYSE:TSM',     'TSMC',        'US', 2,  316.82],
  ['NASDAQ:META',  'Meta',        'US', 2,  590.51],
  ['NASDAQ:AVGO',  'Broadcom',    'US', 2,  304.05],
  ['NASDAQ:GOOGL', 'Google',      'US', 3,  302.74],
  ['NASDAQ:NBIS',  'Nebius',      'US', 9,  125.09],
  ['KASE:KZAP',    'Kazatomprom', 'KZ', 16, 32411.93],
];

// Money you put into the US broker, used only to fill the yellow cells on the Portfolio tab the
// first time; after that the cells keep whatever you type.
const US_MONEY_IN = { deposited: 3013.17, sharesIn: 2714.05 };

function buildTrades_() {
  const ss = book_();
  const sh = ss.getSheetByName('Trades') || ss.insertSheet('Trades', ss.getSheets().length);
  sh.clear();
  sh.getRange('A1:G1').setValues([['Date', 'Buy/Sell', 'Ticker', 'Name', 'Market', 'Shares', 'Price per share']])
    .setFontWeight('bold').setBackground('#cfe2f3');
  const today = new Date();
  const rows = START_HOLDINGS.map(function (h) { return [today, 'Buy', h[0], h[1], h[2], h[3], h[4]]; });
  sh.getRange(2, 1, rows.length, 7).setValues(rows);
  sh.getRange('A2:A1000').setNumberFormat('dd.mm.yyyy');
  sh.getRange('B2:B1000').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['Buy', 'Sell'], true).build());
  sh.getRange('E2:E1000').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['US', 'KZ'], true).build());
  sh.getRange('G2:G1000').setNumberFormat('#,##0.00');
  sh.setFrozenRows(1);
  [100, 80, 130, 130, 70, 70, 120].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange('I1').setValue('Add a row for every buy or sell. Price: $ for US, ₸ for KZ. ' +
    'US ticker like NASDAQ:AMZN or NYSE:TSM. The Portfolio tab updates by itself.');
}

/** Adds up Trades into holdings using average cost. */
function holdings_() {
  const sh = book_().getSheetByName('Trades');
  const out = {};
  if (!sh || sh.getLastRow() < 2) return [];
  sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues().forEach(function (r) {
    const ticker = String(r[2]).trim().toUpperCase();
    const q = Number(r[5]), price = Number(r[6]);
    if (!ticker || !(q > 0) || !(price >= 0)) return;
    const h = out[ticker] || (out[ticker] = {
      ticker: ticker, name: String(r[3] || ticker), market: String(r[4] || 'US').toUpperCase() === 'KZ' ? 'KZ' : 'US',
      shares: 0, cost: 0, realized: 0,
    });
    if (String(r[1]).toLowerCase() === 'sell') {
      const sold = Math.min(q, h.shares);
      if (!sold) return;
      const avg = h.cost / h.shares;
      h.realized += (price - avg) * sold;
      h.cost -= avg * sold;
      h.shares -= sold;
    } else {
      h.shares += q;
      h.cost += q * price;
    }
  });
  return Object.keys(out).map(function (k) { return out[k]; });
}

/** Cash & bank = cash before tracking + what is left in every month tab. */
function linkCash_() {
  const ss = book_();
  let cell;
  try { cell = ss.getRangeByName('CashKZT'); } catch (err) { return; }
  if (!cell) return;
  const months = ss.getSheets().filter(function (s) {
    return SPECIAL_TABS.indexOf(s.getName()) === -1 && s.getRange('G3').getValue() === 'Left this month';
  });
  const parts = ['CashStartKZT'].concat(months.map(function (s) {
    return "'" + s.getName().replace(/'/g, "''") + "'!H3";
  }));
  cell.setFormula('=' + parts.join('+'));
}

/** Creates (or rebuilds) the "Portfolio" tab from Trades. Keeps your typed KZ prices and starting cash. */
function buildPortfolio() {
  const ss = book_();
  if (!ss.getSheetByName('Trades')) buildTrades_();
  const sh = ss.getSheetByName('Portfolio') || ss.insertSheet('Portfolio', ss.getSheets().length);

  // Remember hand-typed values before clearing
  const keepPrice = {};
  if (sh.getLastRow() > 0) {
    sh.getRange(1, 1, sh.getLastRow(), 6).getValues().forEach(function (r) {
      if (/^KASE:/i.test(String(r[0])) && Number(r[5]) > 0) keepPrice[String(r[0]).toUpperCase()] = Number(r[5]);
    });
  }
  let cashStart = 0;
  try { cashStart = Number(ss.getRangeByName('CashStartKZT').getValue()) || 0; } catch (err) {}
  const keepIn = function (name, dflt) {
    try { const r = ss.getRangeByName(name); if (r && r.getValue() !== '') return Number(r.getValue()) || 0; } catch (err) {}
    return dflt;
  };
  const usDeposited = keepIn('USDepositedUSD', US_MONEY_IN.deposited);
  const usSharesIn = keepIn('USSharesInUSD', US_MONEY_IN.sharesIn);

  sh.clear();
  sh.clearConditionalFormatRules();

  const all = holdings_();
  const us = all.filter(function (h) { return h.market === 'US' && h.shares > 0; });
  const kz = all.filter(function (h) { return h.market === 'KZ' && h.shares > 0; });
  let realUS = 0, realKZ = 0;
  all.forEach(function (h) { if (h.market === 'US') realUS += h.realized; else realKZ += h.realized; });

  const head = ['Ticker', 'Name', 'Shares', 'Avg buy price', 'Cost', 'Price now', 'Value', 'Profit', 'Profit %'];
  sh.getRange('A1').setValue('Stock portfolio').setFontSize(14).setFontWeight('bold');
  sh.getRange('E1').setValue('1 доллар в тг');
  sh.getRange('F1').setFormula('=GOOGLEFINANCE("CURRENCY:USDKZT")').setNumberFormat('#,##0.00');

  function block(startRow, title, color, list, fmt, priceCell) {
    sh.getRange(startRow, 1).setValue(title).setFontWeight('bold');
    sh.getRange(startRow + 1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground(color);
    const first = startRow + 2;
    list.forEach(function (h, i) {
      const row = first + i;
      sh.getRange(row, 1, 1, 4).setValues([[h.ticker, h.name, h.shares, h.cost / h.shares]]);
      sh.getRange(row, 5).setFormula('=C' + row + '*D' + row);
      priceCell(sh.getRange(row, 6), h);
      sh.getRange(row, 7).setFormula('=C' + row + '*F' + row);
      sh.getRange(row, 8).setFormula('=G' + row + '-E' + row);
      sh.getRange(row, 9).setFormula('=IFERROR(H' + row + '/E' + row + ')');
    });
    const tot = first + list.length;
    sh.getRange(tot, 1).setValue('Total');
    ['E', 'G', 'H'].forEach(function (c) {
      sh.getRange(c + tot).setFormula(list.length ? '=SUM(' + c + first + ':' + c + (tot - 1) + ')' : '=0');
    });
    sh.getRange('I' + tot).setFormula('=IFERROR(H' + tot + '/E' + tot + ')');
    sh.getRange(tot, 1, 1, head.length).setFontWeight('bold').setBackground('#eeeeee');
    sh.getRange('D' + first + ':H' + tot).setNumberFormat(fmt);
    sh.getRange('I' + first + ':I' + tot).setNumberFormat('0.0%');
    return { first: first, tot: tot };
  }

  const U = block(4, 'US stocks ($)', '#cfe2f3', us, '$#,##0.00', function (cell, h) {
    cell.setFormula('=GOOGLEFINANCE("' + h.ticker + '")');
  });
  const K = block(U.tot + 2, 'KZ stocks (₸)', '#d9ead3', kz, '#,##0 "₸"', function (cell, h) {
    const live = kaseNow_(h.ticker);
    cell.setValue(live || keepPrice[h.ticker] || h.cost / h.shares)
      .setNote(live ? 'From kase.kz, updated daily' : 'kase.kz unavailable — type the current price in tenge');
  });

  // Whole portfolio + net worth, in tenge
  const g = K.tot + 2;
  sh.getRange(g, 1).setValue('Whole portfolio (₸)').setFontWeight('bold');
  const lines = [
    ['Cost',                   '=E' + U.tot + '*F1+E' + K.tot],
    ['Value',                  '=G' + U.tot + '*F1+G' + K.tot],
    ['Profit (holding)',       '=B' + (g + 2) + '-B' + (g + 1)],
    ['Profit %',               '=IFERROR(B' + (g + 3) + '/B' + (g + 1) + ')'],
    ['Realized profit (sold)', '=C' + (g + 5) + '*F1+D' + (g + 5)],
  ];
  lines.forEach(function (l, i) {
    sh.getRange(g + 1 + i, 1).setValue(l[0]);
    sh.getRange(g + 1 + i, 2).setFormula(l[1]);
  });
  sh.getRange(g + 5, 3, 1, 2).setValues([[realUS, realKZ]]);
  sh.getRange('C' + (g + 5)).setNumberFormat('$#,##0.00').setNote('Realized on US sells, $');
  sh.getRange('D' + (g + 5)).setNumberFormat('#,##0 "₸"').setNote('Realized on KZ sells, ₸');
  sh.getRange('B' + (g + 1) + ':B' + (g + 3)).setNumberFormat('#,##0 "₸"');
  sh.getRange('B' + (g + 4)).setNumberFormat('0.0%');
  sh.getRange('B' + (g + 5)).setNumberFormat('#,##0 "₸"');
  sh.getRange(g + 1, 1, 5, 2).setBackground('#fff2cc');

  if (!ss.getSheetByName('Debts')) buildDebts_();
  const startRow = g + 7, cashRow = g + 8, lentRow = g + 9, owedRow = g + 10, nwRow = g + 11;
  sh.getRange(startRow, 1).setValue('Cash before tracking (₸)');
  sh.getRange(startRow, 2).setValue(cashStart).setNumberFormat('#,##0 "₸"').setBackground('#fff2cc')
    .setNote('Money you already had before the first month tab — type it in tenge');
  sh.getRange(cashRow, 1).setValue('Cash & bank (₸)');
  sh.getRange(cashRow, 2).setNumberFormat('#,##0 "₸"')
    .setNote('Cash before tracking + "Left this month" of every month tab');
  sh.getRange(lentRow, 1).setValue('Others owe me (₸)');
  sh.getRange(lentRow, 2).setFormula('=SUMPRODUCT((Debts!B2:B500="Owes me")*Debts!C2:C500)').setNumberFormat('#,##0 "₸"')
    .setNote('From the Debts tab');
  sh.getRange(owedRow, 1).setValue('I owe (₸)');
  sh.getRange(owedRow, 2).setFormula('=-SUMPRODUCT((Debts!B2:B500="I owe")*Debts!C2:C500)').setNumberFormat('#,##0 "₸"')
    .setNote('From the Debts tab');
  sh.getRange(nwRow, 1).setValue('Net worth (₸)').setFontWeight('bold');
  sh.getRange(nwRow, 2).setFormula('=B' + (g + 2) + '+B' + cashRow + '+B' + lentRow + '+B' + owedRow)
    .setNumberFormat('#,##0 "₸"').setFontWeight('bold');

  ss.setNamedRange('PortfolioValueKZT', sh.getRange('B' + (g + 2)));
  ss.setNamedRange('CashStartKZT', sh.getRange('B' + startRow));
  ss.setNamedRange('CashKZT', sh.getRange('B' + cashRow));
  linkCash_();
  ss.setNamedRange('DebtsKZT', sh.getRange('B' + lentRow + ':B' + owedRow));
  ss.setNamedRange('NetWorthKZT', sh.getRange('B' + nwRow));

  // US: what you really put in vs what it is worth now. "Cost" above is lower or higher than this:
  // it counts profit from sales that you spent on new shares, and old prices of shares you brought in.
  const m = nwRow + 2;
  sh.getRange(m, 1).setValue('US stocks: money put in ($)').setFontWeight('bold');
  const moneyLines = [
    ['Cash deposited ($)',         usDeposited, 'All the money you sent to the US broker — type the new total when you add more'],
    ['Shares brought in ($)',      usSharesIn,  'What the transferred and gifted shares were worth when the account was created'],
    ['Money put in ($)',           '=B' + (m + 1) + '+B' + (m + 2), null],
    ['Worth now ($)',              '=G' + U.tot, 'US stocks at today\'s prices (cash left at the broker not included)'],
    ['Gain on money put in ($)',   '=B' + (m + 4) + '-B' + (m + 3), null],
    ['Gain %',                     '=IFERROR(B' + (m + 5) + '/B' + (m + 3) + ')', null],
  ];
  moneyLines.forEach(function (l, i) {
    const cell = sh.getRange(m + 1 + i, 2);
    sh.getRange(m + 1 + i, 1).setValue(l[0]);
    if (typeof l[1] === 'string') cell.setFormula(l[1]); else cell.setValue(l[1]).setBackground('#fff2cc');
    if (l[2]) cell.setNote(l[2]);
  });
  sh.getRange('B' + (m + 1) + ':B' + (m + 5)).setNumberFormat('$#,##0.00');
  sh.getRange('B' + (m + 6)).setNumberFormat('0.0%');
  sh.getRange(m + 3, 1, 1, 2).setFontWeight('bold');
  ss.setNamedRange('USDepositedUSD', sh.getRange('B' + (m + 1)));
  ss.setNamedRange('USSharesInUSD', sh.getRange('B' + (m + 2)));
  ss.setNamedRange('USValueUSD', sh.getRange('G' + U.tot));
  ss.setNamedRange('KZValueKZT', sh.getRange('G' + K.tot));

  // Net worth at the top
  sh.getRange('A2').setValue('Net worth').setFontWeight('bold');
  sh.getRange('B2').setFormula('=NetWorthKZT').setNumberFormat('#,##0 "₸"').setFontWeight('bold').setFontSize(14);

  // Green profit, red loss
  const pl = [sh.getRange('H' + U.first + ':I' + K.tot), sh.getRange('B' + (g + 3) + ':B' + (g + 5)),
    sh.getRange('B' + (nwRow + 7) + ':B' + (nwRow + 8))];
  sh.setConditionalFormatRules([
    SpreadsheetApp.newConditionalFormatRule().whenNumberLessThan(0).setFontColor('#c5221f').setRanges(pl).build(),
    SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setFontColor('#188038').setRanges(pl).build(),
  ]);

  [140, 130, 70, 110, 110, 100, 110, 100, 80].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.setFrozenRows(2);
}

/** "Debts" tab: money you owe and money others owe you, counted in net worth. */
function buildDebts_() {
  const ss = book_();
  const sh = ss.getSheetByName('Debts') || ss.insertSheet('Debts', ss.getSheets().length);
  sh.getRange('A1:D1').setValues([['Person', 'Who owes', 'Amount (₸)', 'Note']])
    .setFontWeight('bold').setBackground('#cfe2f3');
  sh.getRange('B2:B200').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['I owe', 'Owes me'], true).setAllowInvalid(false).build());
  sh.getRange('C2:C200').setNumberFormat('#,##0 "₸"');
  sh.getRange('B1').setNote('"I owe" = you borrowed it. "Owes me" = you lent it. Delete the row when it is paid back.');
  sh.setFrozenRows(1);
  [140, 100, 120, 240].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  orderTabs_();
}

/* ------------------------------------------------------------------ */
/* History (daily net worth log + chart)                              */
/* ------------------------------------------------------------------ */

const HISTORY_HEAD = ['Date', 'Invested (₸)', 'Portfolio (₸)', 'Profit incl. sold (₸)', 'Cash (₸)',
  'Debts (₸)', 'Moving between brokers (₸)', 'Net worth (₸)', 'US stocks ($)', 'KASE stocks (₸)'];

function buildHistory_() {
  const ss = book_();
  const sh = ss.getSheetByName('History') || ss.insertSheet('History', ss.getSheets().length);
  sh.clear();
  sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  sh.getRange(1, 1, 1, HISTORY_HEAD.length).setValues([HISTORY_HEAD])
    .setFontWeight('bold').setBackground('#cfe2f3').setWrap(true);
  sh.getRange('A2:A5000').setNumberFormat('dd.mm.yyyy');
  sh.getRange('B2:H5000').setNumberFormat('#,##0');
  sh.getRange('I2:I5000').setNumberFormat('$#,##0');
  sh.getRange('J2:J5000').setNumberFormat('#,##0');
  sh.setFrozenRows(1);
  [100, 120, 120, 130, 100, 100, 130, 120, 110, 120].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange('F1').setNote('Others owe you minus what you owe (Debts tab), as logged that day.');
  sh.getRange('G1').setNote('Money on its way from one broker to another: a sale whose money paid for ' +
    'a buy at another broker within 7 days. Plus = sold, not bought yet. Minus = bought before the sale arrived.');
  sh.insertChart(sh.newChart().asLineChart()
    .addRange(sh.getRange('A1:A5000'))
    .addRange(sh.getRange('B1:C5000'))
    .addRange(sh.getRange('H1:H5000'))
    .setNumHeaders(1)
    .setOption('title', 'Invested vs worth (₸)')
    .setOption('legend', { position: 'bottom' })
    .setOption('width', 680).setOption('height', 360)
    .setPosition(2, 12, 0, 0)
    .build());
  // US and KASE stocks on their own, each in its own currency
  [['I', 'US stocks ($)', '#4a6fd8', 21], ['J', 'KASE stocks (₸)', '#2e9e5b', 40]].forEach(function (c) {
    sh.insertChart(sh.newChart().asLineChart()
      .addRange(sh.getRange('A1:A5000'))
      .addRange(sh.getRange(c[0] + '1:' + c[0] + '5000'))
      .setNumHeaders(1)
      .setOption('title', c[1] + ' — worth each day')
      .setOption('legend', { position: 'none' })
      .setOption('colors', [c[2]])
      .setOption('width', 680).setOption('height', 360)
      .setPosition(c[3], 12, 0, 0)
      .build());
  });
}

/** Past prices { 'yyyy-MM-dd': price }: KZ from KASE in ₸, US from Yahoo in $ (NYSE:BRK.B → BRK-B). */
function pastPrices_(ticker, kz, from) {
  if (kz) return kaseCloses_(ticker.replace(/^[A-Z]+:/i, ''), from);
  return closes_(ticker.replace(/^[A-Z]+:/i, '').replace('.', '-'), from);
}

function fetchJson_(url) {
  const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
  if (res.getResponseCode() !== 200) throw new Error('Price fetch failed: ' + url + ' (' + res.getResponseCode() + ')');
  return JSON.parse(res.getContentText());
}

/** Daily closes in ₸ from kase.kz. */
function kaseCloses_(symbol, from) {
  const r = fetchJson_('https://kase.kz/tv-charts/securities/history?resolution=D&symbol=' + encodeURIComponent(symbol) +
    '&from=' + Math.floor(from.getTime() / 1000 - 86400 * 7) + '&to=' + Math.floor(Date.now() / 1000 + 86400));
  const out = {};
  (r.t || []).forEach(function (t, i) {
    if (r.c[i] != null) out[Utilities.formatDate(new Date(t * 1000), 'Asia/Almaty', 'yyyy-MM-dd')] = r.c[i];
  });
  return out;
}

/** Latest KASE price in ₸, or 0 if it can't be fetched. */
function kaseNow_(ticker) {
  try {
    const r = fetchJson_('https://kase.kz/api/instruments/trade-info/' + encodeURIComponent(ticker.replace(/^[A-Z]+:/i, '')));
    return Number(r[0] && r[0].price) || 0;
  } catch (err) { return 0; }
}

/** Daily closes { 'yyyy-MM-dd': price } from Yahoo, starting at the from date. */
function closes_(symbol, from) {
  const r = fetchJson_('https://query1.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(symbol) +
    '?interval=1d&period1=' + Math.floor(from.getTime() / 1000 - 86400 * 7) +
    '&period2=' + Math.floor(Date.now() / 1000 + 86400)).chart.result[0];
  const tz = r.meta.exchangeTimezoneName || 'UTC';
  const out = {};
  (r.timestamp || []).forEach(function (t, i) {
    const c = r.indicators.quote[0].close[i];
    if (c != null) out[Utilities.formatDate(new Date(t * 1000), tz, 'yyyy-MM-dd')] = c;
  });
  return out;
}

/**
 * Money moving between brokers, per day in ₸. A sale at one broker (KZ ↔ US) whose money
 * paid for buys at the other within 7 days: between the two dates the money is counted
 * once — plus if sold first (money on the way), minus if bought first (paid in advance).
 */
function brokerFloat_(trades, fxOn, day) {
  const out = {};
  const days = function (a, b) { return Math.round((new Date(b + 'T12:00:00') - new Date(a + 'T12:00:00')) / 864e5); };
  const kzt = function (x) { return x.q * x.p * (x.kz ? 1 : fxOn(x.d)); };
  const buys = trades.filter(function (x) { return !x.sell; }).map(function (x) { return { x: x, left: kzt(x) }; });
  trades.filter(function (x) { return x.sell; }).forEach(function (s) {
    let left = kzt(s);
    buys.filter(function (b) { return b.x.kz !== s.kz && b.left > 0 && b.x.d !== s.d && Math.abs(days(s.d, b.x.d)) <= 7; })
      .sort(function (a, b) { return Math.abs(days(s.d, a.x.d)) - Math.abs(days(s.d, b.x.d)); })
      .forEach(function (b) {
        const f = Math.min(left, b.left);
        if (!(f > 0)) return;
        left -= f; b.left -= f;
        const from = s.d < b.x.d ? s.d : b.x.d, to = s.d < b.x.d ? b.x.d : s.d, sign = s.d < b.x.d ? 1 : -1;
        for (let d = new Date(from + 'T12:00:00'); day(d) < to; d.setDate(d.getDate() + 1)) {
          out[day(d)] = (out[day(d)] || 0) + sign * f;
        }
      });
  });
  return out;
}

/**
 * Rebuilds the whole History tab from Trades + past market prices (US from Yahoo, KZ from KASE),
 * so editing a trade changes the past too. Cash you logged on a day is kept.
 * Today's row uses the live Portfolio numbers.
 */
function rebuildHistory() {
  const ss = book_();
  const tz = ss.getSpreadsheetTimeZone();
  const day = function (d) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); };
  const tr = ss.getSheetByName('Trades');
  if (!tr || tr.getLastRow() < 2) return;

  // Cash and debts per day as they were logged (can't be rebuilt from Trades)
  const cash = {}, debts = {};
  let sh = ss.getSheetByName('History');
  if (sh && sh.getLastRow() > 1) {
    const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
    const ci = head.indexOf('Cash (₸)');
    const di = head.indexOf('Debts (₸)');
    if (ci > 0) sh.getRange(2, 1, sh.getLastRow() - 1, head.length).getValues().forEach(function (r) {
      if (!(r[0] instanceof Date)) return;
      cash[day(r[0])] = Number(r[ci]) || 0;
      if (di > 0) debts[day(r[0])] = Number(r[di]) || 0;
    });
    if (head.join('|') !== HISTORY_HEAD.join('|')) buildHistory_();
  } else {
    buildHistory_();
  }
  sh = ss.getSheetByName('History');

  const trades = tradeList_(tr, day);
  if (!trades.length) return;

  const first = new Date(trades[0].d + 'T12:00:00');
  const fx = closes_('KZT=X', first);
  const fxOn = function (k) {
    for (let d = new Date(k + 'T12:00:00'), i = 0; i < 10; i++, d.setDate(d.getDate() - 1)) if (fx[day(d)]) return fx[day(d)];
    return 0;
  };
  const px = {};
  trades.forEach(function (x) {
    if (px[x.t]) return;
    try { px[x.t] = pastPrices_(x.t, x.kz, first); } catch (err) { if (x.kz) px[x.t] = {}; else throw err; }
  });
  const moving = brokerFloat_(trades, fxOn, day);

  const hold = {}, lastPx = {};
  let lastFx = 0, realUSD = 0, realKZT = 0, ti = 0;
  const rows = [];
  const today = day(new Date());
  for (let d = new Date(first); day(d) <= today; d.setDate(d.getDate() + 1)) {
    const k = day(d);
    if (fx[k]) lastFx = fx[k];
    while (ti < trades.length && trades[ti].d <= k) {
      const x = trades[ti++];
      const h = hold[x.t] || (hold[x.t] = { q: 0, cost: 0, kz: x.kz });
      if (x.sell) {
        const n = Math.min(x.q, h.q);
        if (n) {
          const avg = h.cost / h.q;
          if (h.kz) realKZT += (x.p - avg) * n; else realUSD += (x.p - avg) * n;
          h.cost -= avg * n; h.q -= n;
        }
      } else { h.q += x.q; h.cost += x.q * x.p; }
    }
    let invested = 0, value = 0, usd = '', kzt = '';
    Object.keys(hold).forEach(function (t) {
      const h = hold[t];
      if (px[t][k]) lastPx[t] = px[t][k];
      if (!h.q) return;
      const p = lastPx[t] || h.cost / h.q; // KZ in ₸, US in $
      invested += h.kz ? h.cost : h.cost * lastFx;
      value += h.kz ? p * h.q : p * h.q * lastFx;
      if (h.kz) kzt = (kzt || 0) + p * h.q; else usd = (usd || 0) + p * h.q;
    });
    const profit = value - invested + realUSD * lastFx + realKZT;
    const c = cash[k] || 0, b = debts[k] || 0, m = Math.round(moving[k] || 0);
    const everUS = Object.keys(hold).some(function (t) { return !hold[t].kz; });
    const everKZ = Object.keys(hold).some(function (t) { return hold[t].kz; });
    rows.push([new Date(k + 'T12:00:00'), invested, value, profit, c, b, m, value + c + b + m,
      everUS ? usd || 0 : '', everKZ ? kzt || 0 : '']);
  }

  // Today: use the live Portfolio tab so it matches exactly
  SpreadsheetApp.flush();
  const val = function (n) { try { return Number(ss.getRangeByName(n).getValue()) || 0; } catch (e) { return 0; } };
  const live = val('PortfolioValueKZT');
  if (live && rows.length) {
    const t = rows[rows.length - 1];
    t[3] += live - t[2]; t[2] = live; t[4] = val('CashKZT'); t[5] = debts_(ss);
    t[7] = live + t[4] + t[5] + t[6];
    if (t[8] !== '') t[8] = val('USValueUSD') || t[8];
    if (t[9] !== '') t[9] = val('KZValueKZT') || t[9];
  }

  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, HISTORY_HEAD.length).clearContent();
  sh.getRange(2, 1, rows.length, HISTORY_HEAD.length).setValues(rows);

  // KASE chart: drawn from the first KASE trade instead of showing empty years before it
  const kzRow = rows.findIndex(function (r) { return r[9] !== ''; }) + 2; // sheet row; 1 = none yet
  sh.getCharts().forEach(function (c) {
    if (kzRow < 2 || String(c.getOptions().get('title') || '').indexOf('KASE') !== 0) return;
    sh.updateChart(c.modify().clearRanges()
      .addRange(sh.getRange('A' + kzRow + ':A5000'))
      .addRange(sh.getRange('J' + kzRow + ':J5000'))
      .setNumHeaders(0)
      .build());
  });
}

/** Trades tab rows, oldest first: { d: 'yyyy-MM-dd', sell, t: ticker, kz, q: shares, p: price }. */
function tradeList_(tr, day) {
  return tr.getRange(2, 1, tr.getLastRow() - 1, 7).getValues()
    .filter(function (r) { return r[0] instanceof Date && String(r[2]).trim() && Number(r[5]) > 0; })
    .map(function (r) {
      return { d: day(r[0]), sell: /sell/i.test(r[1]), t: String(r[2]).trim().toUpperCase(),
               kz: /^KZ$/i.test(r[4]), q: Number(r[5]), p: Number(r[6]) || 0 };
    })
    .sort(function (a, b) { return a.d < b.d ? -1 : a.d > b.d ? 1 : 0; });
}

/** Others owe me minus I owe, from the Portfolio tab. */
function debts_(ss) {
  try {
    return ss.getRangeByName('DebtsKZT').getValues().reduce(function (a, r) { return a + (Number(r[0]) || 0); }, 0);
  } catch (e) { return 0; }
}

/** Daily trigger: refreshes KZ prices + Portfolio, then History (or just logs today if prices can't be fetched). */
function logDaily() {
  try { buildPortfolio(); } catch (err) { console.warn(err); }
  try { buildPerformance(); } catch (err) { console.warn(err); }
  try { rebuildHistory(); return; } catch (err) { console.warn(err); }
  const ss = book_();
  if (!ss.getSheetByName('History')) buildHistory_();
  const sh = ss.getSheetByName('History');
  SpreadsheetApp.flush();
  const val = function (n) { try { return Number(ss.getRangeByName(n).getValue()) || 0; } catch (e) { return 0; } };
  const pv = val('PortfolioValueKZT');
  if (!pv) return;
  const date = new Date(Utilities.formatDate(new Date(), ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd') + 'T12:00:00');
  const last = sh.getLastRow();
  const lastDate = last > 1 ? sh.getRange(last, 1).getValue() : null;
  const same = lastDate instanceof Date && lastDate.toDateString() === date.toDateString();
  const prev = last > 1 ? sh.getRange(last, 1, 1, HISTORY_HEAD.length).getValues()[0] : [];
  sh.getRange(same ? last : last + 1, 1, 1, HISTORY_HEAD.length)
    .setValues([[date, prev[1] || '', pv, prev[3] || '', val('CashKZT'), debts_(ss), 0, val('NetWorthKZT'),
      val('USValueUSD') || '', val('KZValueKZT') || '']]);
}

/** After a Trades edit: rebuild History once, a minute later (so typing a whole row triggers one rebuild). */
function scheduleHistory_() {
  const busy = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'historyLater'; });
  if (!busy) ScriptApp.newTrigger('historyLater').timeBased().after(60 * 1000).create();
}

function historyLater() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'historyLater') ScriptApp.deleteTrigger(t);
  });
  rebuildHistory();
  try { buildPerformance(); } catch (err) { console.warn(err); }
}

/* ------------------------------------------------------------------ */
/* Performance: my picks vs S&P 500 and Nasdaq-100                    */
/* ------------------------------------------------------------------ */

const PERF_COLORS = { me: '#6e56cf', spy: '#b8902f', qqq: '#1f9fb4', up: '#2e9e5b', down: '#d9534f' };

/**
 * Time-weighted return of the stocks, day by day, in $ (KZ stocks at that day's ₸ rate).
 * Each day: return = (gain of the day) / (value at the start of the day), or / (money put in) when you
 * held nothing yet; buying and selling don't count as profit or loss. Days are chained: (1+r1)(1+r2)… − 1.
 * Each stock's contribution is its share of every day's return, chained the same way, so all of
 * them add up exactly to the total. Benchmarks are price returns of SPY and QQQ from the first trade.
 *
 * trades: from tradeList_; px[ticker][day] close (₸ for KZ, $ for US); fx[day] ₸ per $;
 * spy/qqq[day] closes; days: every 'yyyy-MM-dd' from the first trade to today.
 * Returns { rows: [[day, me, spy, qqq]] (fractions, only days the US market traded + the last day),
 *           me, spy, qqq (totals), contrib: { ticker: fraction } }.
 */
function perfCalc_(trades, px, fx, spy, qqq, days) {
  const q = {}, lastPx = {}, vPrev = {}, isKz = {}, contrib = {};
  let lastFx = 0, lastSpy = 0, lastQqq = 0, baseSpy = 0, baseQqq = 0, g = 1, ti = 0;
  const rows = [];
  // Rate and benchmark closes from just before the first day, in case it is a weekend
  Object.keys(fx).sort().forEach(function (k) { if (k <= days[0]) lastFx = fx[k]; });
  Object.keys(spy).sort().forEach(function (k) { if (k <= days[0]) lastSpy = spy[k]; });
  Object.keys(qqq).sort().forEach(function (k) { if (k <= days[0]) lastQqq = qqq[k]; });

  days.forEach(function (k, n) {
    if (fx[k]) lastFx = fx[k];
    if (spy[k]) lastSpy = spy[k];
    if (qqq[k]) lastQqq = qqq[k];
    if (!baseSpy) baseSpy = lastSpy;
    if (!baseQqq) baseQqq = lastQqq;
    const usd = function (t, native) { return t.kz ? (lastFx ? native / lastFx : 0) : native; };

    // Money put in (+) or taken out (−) per stock today, in $
    const flow = {};
    while (ti < trades.length && trades[ti].d <= k) {
      const x = trades[ti++];
      const have = q[x.t] || 0;
      const n2 = x.sell ? Math.min(x.q, have) : x.q;
      if (!n2) continue;
      const price = x.p || lastPx[x.t] || (px[x.t] && px[x.t][k]) || 0;
      flow[x.t] = (flow[x.t] || 0) + (x.sell ? -1 : 1) * usd(x, n2 * price);
      q[x.t] = have + (x.sell ? -n2 : n2);
      if (!lastPx[x.t]) lastPx[x.t] = price; // no market price yet: use what you paid
      if (!(x.t in vPrev)) vPrev[x.t] = 0;
      isKz[x.t] = x.kz;
    }

    let start = 0, put = 0, gain = 0;
    const gains = {};
    Object.keys(vPrev).forEach(function (t) {
      if (px[t] && px[t][k]) lastPx[t] = px[t][k];
      const v = usd({ kz: isKz[t] }, (q[t] || 0) * (lastPx[t] || 0));
      gains[t] = v - vPrev[t] - (flow[t] || 0);
      start += vPrev[t]; put += flow[t] || 0; gain += gains[t];
      vPrev[t] = v;
    });
    const base = start > 0 ? start : Math.max(put, 0); // new money counts from the end of the day
    const r = base > 0 ? gain / base : 0;
    if (base > 0) Object.keys(gains).forEach(function (t) { contrib[t] = (contrib[t] || 0) + gains[t] / base * g; });
    g *= 1 + r;

    if (spy[k] || n === days.length - 1) {
      rows.push([k, g - 1, baseSpy ? lastSpy / baseSpy - 1 : 0, baseQqq ? lastQqq / baseQqq - 1 : 0]);
    }
  });
  const last = rows[rows.length - 1] || [0, 0, 0, 0];
  return { rows: rows, me: last[1], spy: last[2], qqq: last[3], contrib: contrib };
}

/** Yearly rate that gives total return r over the given number of days. */
function cagr_(r, days) {
  return days >= 30 ? Math.pow(1 + r, 365.25 / days) - 1 : r;
}

/**
 * "Performance" tab: how your stocks did vs the S&P 500 (SPY) and Nasdaq-100 (QQQ) since your
 * first trade — three totals, a chart, and what each stock added or took away, in points.
 * Rebuilt with History (after a Trades edit, nightly) or via Budget → Rebuild performance.
 */
function buildPerformance() {
  const ss = book_();
  const tz = ss.getSpreadsheetTimeZone();
  const day = function (d) { return Utilities.formatDate(d, tz, 'yyyy-MM-dd'); };
  const tr = ss.getSheetByName('Trades');
  if (!tr || tr.getLastRow() < 2) return;
  const trades = tradeList_(tr, day);
  if (!trades.length) return;

  const first = new Date(trades[0].d + 'T12:00:00');
  const days = [];
  for (let d = new Date(first), today = day(new Date()); day(d) <= today; d.setDate(d.getDate() + 1)) days.push(day(d));
  const px = {};
  trades.forEach(function (x) {
    if (px[x.t]) return;
    try { px[x.t] = pastPrices_(x.t, x.kz, first); } catch (err) { if (x.kz) px[x.t] = {}; else throw err; }
  });
  const fx = trades.some(function (x) { return x.kz; }) ? closes_('KZT=X', first) : {};
  const res = perfCalc_(trades, px, fx, closes_('SPY', first), closes_('QQQ', first), days);
  const span = Math.round((new Date(days[days.length - 1]) - new Date(days[0])) / 864e5);

  const sh = ss.getSheetByName('Performance') || ss.insertSheet('Performance', ss.getSheets().length);
  sh.clear();
  sh.clearConditionalFormatRules();
  sh.getCharts().forEach(function (c) { sh.removeChart(c); });
  sh.setHiddenGridlines(true);

  const fmtDay = function (k) { return Utilities.formatDate(new Date(k + 'T12:00:00'), tz, 'MMM d, yyyy'); };
  sh.getRange('A1').setValue('TIME-WEIGHTED RETURN').setFontSize(8).setFontWeight('bold').setFontColor(PERF_COLORS.me);
  sh.getRange('A2').setValue('How my picks performed vs the S&P 500 and Nasdaq-100').setFontSize(15).setFontWeight('bold');
  sh.getRange('A3').setValue('All time · ' + fmtDay(days[0]) + ' – ' + fmtDay(days[days.length - 1]) + ' · USD')
    .setFontSize(9).setFontColor('#888888');
  sh.getRange('J2').setValue('Updated ' + Utilities.formatDate(new Date(), tz, 'MMM d, yyyy HH:mm'))
    .setFontSize(9).setFontColor('#888888').setHorizontalAlignment('right');

  // Three cards
  const pct = function (x) { return (x >= 0 ? '+' : '') + (x * 100).toFixed(1) + '%'; };
  [['My TWR', res.me, '#ece8fb'], ['S&P 500 (SPY)', res.spy, '#f3f3f1'], ['Nasdaq-100 (QQQ)', res.qqq, '#f3f3f1']]
    .forEach(function (c, i) {
      const col = 1 + i * 3;
      const box = sh.getRange(5, col, 3, 3).setBackground(c[2]);
      [5, 6, 7].forEach(function (r) { sh.getRange(r, col, 1, 3).merge(); });
      sh.getRange(5, col).setValue(c[0]).setFontSize(9).setFontColor('#888888');
      sh.getRange(6, col).setValue(pct(c[1])).setFontSize(18).setFontWeight('bold')
        .setFontColor(c[1] >= 0 ? PERF_COLORS.up : PERF_COLORS.down);
      sh.getRange(7, col).setValue('CAGR ' + pct(cagr_(c[1], span)) + ' a year').setFontSize(9).setFontColor('#666666');
      box.setBorder(true, true, true, true, false, false, i ? '#e2e2e2' : '#b9aef0', SpreadsheetApp.BorderStyle.SOLID);
    });

  // Chart data (columns N–Q, out of the way) and the chart
  const data = [['Date', 'Me', 'S&P 500', 'Nasdaq-100']].concat(res.rows.map(function (r) {
    return [new Date(r[0] + 'T12:00:00'), r[1], r[2], r[3]];
  }));
  sh.getRange(1, 14, data.length, 4).setValues(data);
  sh.getRange(2, 14, data.length - 1, 1).setNumberFormat('dd.mm.yyyy');
  sh.getRange(2, 15, data.length - 1, 3).setNumberFormat('0.0%');
  sh.getRange(1, 14, 1, 4).setFontWeight('bold');
  sh.insertChart(sh.newChart().asLineChart()
    .addRange(sh.getRange(1, 14, data.length, 4))
    .setNumHeaders(1)
    .setOption('colors', [PERF_COLORS.me, PERF_COLORS.spy, PERF_COLORS.qqq])
    .setOption('legend', { position: 'top', alignment: 'end' })
    .setOption('vAxis', { format: '#%', gridlines: { color: '#eeeeee' } })
    .setOption('hAxis', { format: 'MMM d', gridlines: { color: 'none' } })
    .setOption('lineWidth', 2)
    .setOption('width', 900).setOption('height', 340)
    .setPosition(9, 1, 0, 0)
    .build());

  // Contributions, best first, in two side-by-side lists
  const list = Object.keys(res.contrib)
    .map(function (t) { return [t.replace(/^[A-Z]+:/, ''), res.contrib[t] * 100]; })
    .sort(function (a, b) { return b[1] - a[1]; });
  const top = 27;
  const maxAbs = list.reduce(function (m, c) { return Math.max(m, Math.abs(c[1])); }, 0) || 1;
  const half = Math.ceil(list.length / 2);
  list.forEach(function (c, i) {
    const row = top + (i % half), col = i < half ? 1 : 6;
    const color = c[1] >= 0 ? PERF_COLORS.up : PERF_COLORS.down;
    sh.getRange(row, col).setValue(c[0]).setFontWeight('bold').setFontSize(9);
    // Bar as text, not SPARKLINE: formula literals break in sheets with a comma decimal locale
    sh.getRange(row, col + 1, 1, 2).merge()
      .setValue('█'.repeat(Math.max(1, Math.round(Math.abs(c[1]) / maxAbs * 14))))
      .setFontColor(color).setFontSize(8).setVerticalAlignment('middle');
    sh.getRange(row, col + 3).setValue((c[1] >= 0 ? '+' : '') + c[1].toFixed(1) + ' pts')
      .setFontColor(color).setFontWeight('bold').setFontSize(9).setHorizontalAlignment('right');
  });
  sh.getRange(top + half + 1, 1).setValue('What each stock added to or took from the return, in percentage points, ' +
    'weighted by position size · Stocks only, price returns, in $ (KZ stocks at that day\'s ₸ rate) · ' +
    'S&P 500 via SPY, Nasdaq-100 via QQQ').setFontSize(8).setFontColor('#999999');

  [80, 70, 70, 80, 30, 80, 70, 70, 80, 120].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  [5, 6, 7].forEach(function (r) { sh.setRowHeight(r, r === 6 ? 32 : 20); });
  orderTabs_();
}

/* ------------------------------------------------------------------ */
/* Earnings dates in Google Calendar                                  */
/* ------------------------------------------------------------------ */

const EARN_TAG = '📊 ';

/**
 * Weekly (Monday 08:00): puts the next earnings date of every US stock you hold into
 * your Google Calendar as an all-day event, moves it when the date changes, and removes
 * upcoming events of stocks you sold. Dates come from stockanalysis.com; "(expected)" means
 * the company hasn't confirmed it yet. KZ stocks are not covered.
 */
function syncEarnings() {
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'syncEarnings'; })) {
    ScriptApp.newTrigger('syncEarnings').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY).atHour(8).create();
  }
  const cal = CalendarApp.getDefaultCalendar();
  const props = PropertiesService.getScriptProperties();
  const saved = JSON.parse(props.getProperty('earningsEvents') || '{}');
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const upcoming = cal.getEvents(today, new Date(today.getTime() + 200 * 864e5))
    .filter(function (e) { return e.getTitle().indexOf(EARN_TAG) === 0; });
  const live = function (id) {
    try { const e = id && cal.getEventById(id); return e && e.getAllDayStartDate() >= today ? e : null; } catch (err) { return null; }
  };

  const held = {};
  holdings_().filter(function (h) { return h.market === 'US' && h.shares > 0; }).forEach(function (h) {
    held[h.ticker] = true;
    let info;
    try { info = nextEarnings_(h.ticker.replace(/^[A-Z]+:/, '').replace('/', '.')); } catch (err) { console.warn(err); return; }
    if (!info) return;
    const title = EARN_TAG + h.name + ' earnings' + (info.estimated ? ' (expected)' : '');
    const desc = 'You hold ' + h.shares + ' shares of ' + h.ticker + '.\n' +
      'US companies report either after the close (about 02:00 Almaty, the night after this date) ' +
      'or before the open (about 18:30 Almaty).\n' +
      (info.estimated ? 'Date is an estimate; the title loses "(expected)" once the company confirms it.\n' : 'Date confirmed.\n') +
      'Updated every Monday by the expense tracker.';
    let ev = live(saved[h.ticker]) || upcoming.find(function (e) { return e.getTitle().indexOf(h.name) !== -1; }) || null;
    if (ev) {
      if (ev.getAllDayStartDate().getTime() !== info.date.getTime()) ev.setAllDayDate(info.date);
      if (ev.getTitle() !== title) ev.setTitle(title);
      if (ev.getDescription() !== desc) ev.setDescription(desc);
    } else {
      ev = cal.createAllDayEvent(title, info.date, { description: desc });
      ev.removeAllReminders();
      ev.addPopupReminder(900); // 09:00 the day before
    }
    saved[h.ticker] = ev.getId();
  });

  // Sold since: remove their upcoming event
  Object.keys(saved).forEach(function (t) {
    if (held[t]) return;
    const e = live(saved[t]);
    if (e) e.deleteEvent();
    delete saved[t];
  });
  props.setProperty('earningsEvents', JSON.stringify(saved));
}

/**
 * Next earnings date from stockanalysis.com: { date, estimated } or null if none is known yet.
 * (Nasdaq's API stalls on requests from Apps Script, so it isn't used.)
 */
function nextEarnings_(symbol) {
  const res = UrlFetchApp.fetch('https://stockanalysis.com/stocks/' + encodeURIComponent(symbol.toLowerCase()) + '/',
    { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } });
  if (res.getResponseCode() !== 200) throw new Error('Earnings fetch failed for ' + symbol + ' (' + res.getResponseCode() + ')');
  const m = res.getContentText().match(/earningsDate:"([A-Z][a-z]{2})[a-z]*\.? (\d{1,2}), (\d{4})"(?:,earningsDateLabel:"([^"]*)")?/);
  if (!m) return null;
  const mon = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'].indexOf(m[1]);
  if (mon < 0) return null;
  const date = new Date(Number(m[3]), mon, Number(m[2]));
  const today = new Date(); today.setHours(0, 0, 0, 0);
  if (date < today) return null; // only the last report is known; next one not announced yet
  return { date: date, estimated: /est/i.test(m[4] || '') };
}

/* ------------------------------------------------------------------ */
/* Subscriptions                                                      */
/* ------------------------------------------------------------------ */

// Columns of the Subscriptions tab
const SUB_HEAD = ['Name', 'Amount (₸)', 'Every', 'Day', 'Month (yearly)', 'Next charge', 'Per month (₸)', 'Last logged'];
// Used only to fill the tab the first time
const START_SUBSCRIPTIONS = [
  ['Apple Music', 825, 'Month', 21, ''],
  ['Kaspi',       '',  'Year',  8,  'January'],
];
const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September',
  'October', 'November', 'December'];

/** "Subscriptions" tab: one row per subscription. Each is logged as an expense in the month tab on its day. */
function buildSubscriptions_() {
  const ss = book_();
  const sh = ss.getSheetByName('Subscriptions') || ss.insertSheet('Subscriptions', ss.getSheets().length);
  sh.getRange(1, 1, 1, SUB_HEAD.length).setValues([SUB_HEAD]).setFontWeight('bold').setBackground('#cfe2f3');
  if (sh.getLastRow() < 2) {
    sh.getRange(2, 1, START_SUBSCRIPTIONS.length, 5).setValues(START_SUBSCRIPTIONS);
  }
  sh.getRange('B2:B100').setNumberFormat('#,##0 "₸"');
  sh.getRange('C2:C100').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Month', 'Year'], true).setAllowInvalid(false).build());
  sh.getRange('D2:D100').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireNumberBetween(1, 31).setAllowInvalid(false).build());
  sh.getRange('E2:E100').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(MONTHS, true).setAllowInvalid(false).build());
  sh.getRange('F2:F100').setNumberFormat('dd.mm.yyyy');
  sh.getRange('G2:G100').setNumberFormat('#,##0 "₸"');
  sh.getRange('H2:H100').setNumberFormat('dd.mm.yyyy').setFontColor('#999999');
  sh.getRange('A1').setNote('One row per subscription. On its day it is added to the current month tab as an ' +
    'expense (category Subscriptions). Delete the row when you cancel it.');
  sh.getRange('D1').setNote('Day of the month it is charged. 31 in a shorter month = its last day.');
  sh.getRange('E1').setNote('Only for yearly ones: the month it is charged.');
  sh.getRange('H1').setNote('Filled in by the script — the last day this one was added to a month tab.');
  sh.setFrozenRows(1);
  [140, 100, 70, 50, 110, 100, 110, 100].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  orderTabs_();
  refreshSubscriptions_();
}

/** Charge day of a subscription in a given year/month (31 → last day of a shorter month). */
function subDay_(y, m, day) {
  return new Date(y, m, Math.min(day, new Date(y, m + 1, 0).getDate()));
}

/** Most recent charge date on or before `today`, and the next one after it. */
function subDates_(every, day, month, today) {
  const y = today.getFullYear(), m = today.getMonth();
  if (every === 'Year') {
    const mi = MONTHS.indexOf(month);
    if (mi < 0) return null;
    const thisYear = subDay_(y, mi, day);
    return thisYear <= today ? { last: thisYear, next: subDay_(y + 1, mi, day) }
                             : { last: subDay_(y - 1, mi, day), next: thisYear };
  }
  const thisMonth = subDay_(y, m, day);
  return thisMonth <= today ? { last: thisMonth, next: subDay_(y, m + 1, day) }
                            : { last: subDay_(y, m - 1, day), next: thisMonth };
}

/**
 * Reads the Subscriptions tab, adds every charge that is due today (or was missed since the last run)
 * to the current month tab, and updates Next charge, Per month and the totals.
 * Set log=false to only refresh the dates (after you edit the tab).
 */
function refreshSubscriptions_(log) {
  const ss = book_();
  const sh = ss.getSheetByName('Subscriptions');
  if (!sh || sh.getLastRow() < 2) return;
  const today = new Date(); today.setHours(0, 0, 0, 0);
  const yesterday = new Date(today.getTime() - 864e5);
  const n = sh.getLastRow() - 1;
  const rows = sh.getRange(2, 1, n, SUB_HEAD.length).getValues();
  const month = log ? currentMonth_() : null;
  let perMonth = 0;
  rows.forEach(function (r) {
    const name = String(r[0]).trim(), amount = Number(r[1]) || 0, every = String(r[2]) === 'Year' ? 'Year' : 'Month';
    const day = Math.round(Number(r[3]));
    const d = name && day >= 1 && day <= 31 ? subDates_(every, day, String(r[4]), today) : null;
    if (!d) { r[5] = ''; r[6] = ''; return; }
    // A new row starts counting from today: earlier charges are not added
    let last = r[7] instanceof Date ? r[7] : yesterday;
    if (month && amount > 0 && last < d.last) {
      addEntry_(month, 'Expense', name, amount, 'Subscriptions');
      last = d.last;
    }
    r[5] = d.next;
    r[6] = amount ? (every === 'Year' ? amount / 12 : amount) : '';
    r[7] = last;
    perMonth += Number(r[6]) || 0;
  });
  sh.getRange(2, 6, n, 3).setValues(rows.map(function (r) { return [r[5], r[6], r[7]]; }));

  // Totals to the right, so they never get in the way of new rows
  sh.getRange('J1:K3').setValues([['Total', ''], ['Per month', perMonth], ['Per year', perMonth * 12]]);
  sh.getRange('J1').setFontWeight('bold');
  sh.getRange('K2:K3').setNumberFormat('#,##0 "₸"').setFontWeight('bold');
}

/** Daily trigger (09:00): logs today's subscription charges into the month tab. */
function chargeSubscriptions() {
  if (!ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'chargeSubscriptions'; })) {
    ScriptApp.newTrigger('chargeSubscriptions').timeBased().everyDays(1).atHour(9).create();
  }
  if (!book_().getSheetByName('Subscriptions')) buildSubscriptions_();
  refreshSubscriptions_(true);
}

/* ------------------------------------------------------------------ */
/* Tab order                                                          */
/* ------------------------------------------------------------------ */

function orderTabs_() {
  const ss = book_();
  SPECIAL_TABS.forEach(function (name) {
    const s = ss.getSheetByName(name);
    if (!s) return;
    ss.setActiveSheet(s);
    ss.moveActiveSheet(ss.getSheets().length);
  });
  const cur = ss.getSheets()[0];
  if (cur) ss.setActiveSheet(cur);
}

/* ------------------------------------------------------------------ */
/* Web app                                                            */
/* ------------------------------------------------------------------ */

function doGet(e) {
  if (e && e.pathInfo === 'orcb') return openRouterCallback_(e.parameter && e.parameter.code);   // OpenRouter login (connectOpenRouter)
  const p = (e && e.parameter) || {};
  if (p.action) return portfolioApi_(p);   // Portfolio app (portfolio/index.html)
  try {
    if (SECRET && p.key !== SECRET) throw new Error('Wrong key');
    const type = /^income$/i.test(p.type || '') ? 'Income' : 'Expense';
    const sh = currentMonth_();
    if (!sh) throw new Error('No month tab — run setupAll');
    // Pick the category before taking the lock (may call Claude)
    const category = type === 'Expense' ? classify_(p.name) : '';
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    let label;
    try {
      label = addEntry_(sh, type, p.name, p.amount, category);
    } finally {
      lock.releaseLock();
    }
    return json_({ success: true, row: label, type: type, category: category });
  } catch (err) {
    return json_({ success: false, message: err.message });
  }
}

/** POST (used by the iPhone Apple Pay automation): form fields or a JSON body with name, amount, type. */
function doPost(e) {
  const p = Object.assign({}, (e && e.parameter) || {});
  try {
    const body = e && e.postData ? String(e.postData.contents || '') : '';
    if (/json/.test((e && e.postData && e.postData.type) || '') || /^\s*\{/.test(body)) Object.assign(p, JSON.parse(body));   // the Portfolio coach posts JSON as text/plain
  } catch (err) {}
  return doGet({ parameter: p });
}

/** Writes one entry into the next empty row of the right column pair. Returns the label written. */
function addEntry_(sh, type, name, amount, category) {
  const cols = COLUMNS[type];
  if (!cols) throw new Error('Unknown type: ' + type);
  name = String(name || '').trim();
  if (!name) throw new Error('Name is empty');
  const value = parseAmount_(amount);
  if (!isFinite(value) || value <= 0) throw new Error('Amount must be a positive number');

  const [nameCol, amtCol] = cols;
  const names = sh.getRange(nameCol + FIRST_ROW + ':' + nameCol + LAST_ROW).getValues();
  const offset = names.findIndex(function (r) { return r[0] === ''; });
  if (offset === -1) throw new Error('Sheet is full — start a new month');

  const row = FIRST_ROW + offset;
  if (type === 'Income') {
    sh.getRange(nameCol + row + ':' + amtCol + row).setValues([[name, value]]);
    return name;
  }
  const tz = book_().getSpreadsheetTimeZone();
  const label = name + '_' + Utilities.formatDate(new Date(), tz, 'MM/dd');
  sh.getRange('C' + row + ':E' + row).setValues([[label, value, category || '']]);
  return label;
}

/** Turns "1 500,00 ₸", "₸1,500.00", "1500" etc. (e.g. from Apple Wallet) into a number. */
function parseAmount_(s) {
  s = String(s || '').replace(/[^\d.,]/g, '');
  if (s.indexOf(',') !== -1 && s.indexOf('.') !== -1) s = s.replace(/,/g, '');
  else if (/,\d{1,2}$/.test(s)) s = s.replace(/\./g, '').replace(',', '.');
  else s = s.replace(/,/g, '');
  return parseFloat(s);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

/* ------------------------------------------------------------------ */
/* Portfolio app API (portfolio/index.html)                           */
/* ------------------------------------------------------------------ */
//
// The Portfolio app reads and writes the Trades tab through this script.
// Every request needs the private key made by setupPortfolioApp (Script Property PORTFOLIO_KEY),
// so nobody else who finds the web app URL can see or change your trades.
//   ?action=trades                     → trades + net worth
//   ?action=addTrade&date&side&ticker&name&market&shares&price
//   ?action=deleteTrade&row&ticker&shares
//   ?action=market[&refresh=1]         → prices, ₸ rate, news, earnings, Claude's brief (cached 10 min)
//   ?action=ask&q=...                  → Claude answers with web search (needs ANTHROPIC_API_KEY)
//   ?action=pair (no key)              → hands out the key once, only within 5 min of allowNewDevice()

const PORTFOLIO_APP_URL = 'https://dimasena.github.io/personal-finance/portfolio/';

/** Run once from the editor (Run → setupPortfolioApp). Logs the link to open on your phone. */
function setupPortfolioApp() {
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('PORTFOLIO_KEY');
  if (!key) {
    key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    props.setProperty('PORTFOLIO_KEY', key);
  }
  console.log('Open this link in Safari on your iPhone, then Share → Add to Home Screen:\n' +
    PORTFOLIO_APP_URL + '?k=' + key + '\nKeep it private: it lets anyone read and change your trades.');
}

/**
 * Connect a phone without typing the key: run this, then within 5 minutes open Portfolio →
 * Ask → "Connect this device". The first app to ask gets the key; the window then closes.
 */
function allowNewDevice() {
  setupPortfolioApp();
  PropertiesService.getScriptProperties().setProperty('PORTFOLIO_PAIR_UNTIL', String(Date.now() + 5 * 60 * 1000));
  console.log('Pairing is open for 5 minutes: on the phone tap Portfolio → Ask → Connect this device.');
}

/** Makes a new key; the old link stops working. */
function resetPortfolioKey() {
  PropertiesService.getScriptProperties().deleteProperty('PORTFOLIO_KEY');
  setupPortfolioApp();
}

function portfolioApi_(p) {
  const props = PropertiesService.getScriptProperties();
  const key = props.getProperty('PORTFOLIO_KEY');
  if (p.action === 'pair') {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const until = Number(props.getProperty('PORTFOLIO_PAIR_UNTIL') || 0);
      if (!key || Date.now() > until) {
        return json_({ success: false, code: 'pair', message: 'Pairing is closed. Run allowNewDevice in Apps Script, then tap Connect within 5 minutes.' });
      }
      props.deleteProperty('PORTFOLIO_PAIR_UNTIL'); // one device per window
      return json_({ success: true, key: key });
    } finally {
      lock.releaseLock();
    }
  }
  if (!key || p.key !== key) return json_({ success: false, code: 'key', message: 'Wrong key. Run setupPortfolioApp in Apps Script and open the link it logs.' });
  try {
    switch (p.action) {
      case 'trades': return json_(tradesPayload_());
      case 'addTrade': addTrade_(p); return json_(tradesPayload_());
      case 'deleteTrade': deleteTrade_(p); return json_(tradesPayload_());
      case 'market': return json_({ success: true, market: market_(p.refresh === '1') });
      case 'ask': return json_(Object.assign({ success: true }, askClaude_(String(p.q || '').slice(0, 500))));
      case 'coach': return json_(Object.assign({ success: true }, coach_(typeof p.msgs === 'string' ? JSON.parse(p.msgs) : p.msgs)));
      default: throw new Error('Unknown action: ' + p.action);
    }
  } catch (err) {
    return json_({ success: false, message: err.message });
  }
}

function tradesPayload_() {
  const ss = book_();
  const sh = ss.getSheetByName('Trades');
  const tz = ss.getSpreadsheetTimeZone();
  const trades = [];
  if (sh && sh.getLastRow() > 1) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 7).getValues().forEach(function (r, i) {
      const ticker = String(r[2]).trim().toUpperCase();
      if (!ticker || !(Number(r[5]) > 0)) return;
      trades.push({
        row: i + 2,
        date: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd') : String(r[0]),
        side: /sell/i.test(r[1]) ? 'Sell' : 'Buy', ticker: ticker, name: String(r[3] || ''),
        market: String(r[4]).toUpperCase() === 'KZ' ? 'KZ' : 'US', shares: Number(r[5]), price: Number(r[6]),
      });
    });
  }
  const val = function (name) { try { return Number(ss.getRangeByName(name).getValue()) || 0; } catch (err) { return null; } };
  let debts = null;
  try { debts = ss.getRangeByName('DebtsKZT').getValues().reduce(function (a, r) { return a + (Number(r[0]) || 0); }, 0); } catch (err) {}
  return { success: true, trades: trades,
    totals: { netWorthKZT: val('NetWorthKZT'), cashKZT: val('CashKZT'), debtsKZT: debts, stocksKZT: val('PortfolioValueKZT') },
    history: historyRows_(ss, tz), perf: perfRows_(ss, tz) };
}

/** Daily [date, invested ₸, portfolio ₸, net worth ₸] from the History tab (last 2 years). */
function historyRows_(ss, tz) {
  const sh = ss.getSheetByName('History');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues()
    .filter(function (r) { return r[0] instanceof Date; })
    .slice(-730)
    .map(function (r) { return [Utilities.formatDate(r[0], tz, 'yyyy-MM-dd'), Math.round(+r[1] || 0), Math.round(+r[2] || 0), Math.round(+r[7] || 0)]; });
}

/** [date, me, S&P, Nasdaq-100] cumulative returns (fractions) from the Performance tab's chart data. */
function perfRows_(ss, tz) {
  const sh = ss.getSheetByName('Performance');
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 14, sh.getLastRow() - 1, 4).getValues()
    .filter(function (r) { return r[0] instanceof Date; })
    .map(function (r) { return [Utilities.formatDate(r[0], tz, 'yyyy-MM-dd'), +r[1] || 0, +r[2] || 0, +r[3] || 0]; });
}

function addTrade_(p) {
  const ticker = String(p.ticker || '').trim().toUpperCase();
  const shares = parseAmount_(p.shares), price = parseAmount_(p.price);
  const m = String(p.date || '').match(/^(\d{4})-(\d\d)-(\d\d)$/);
  if (!/^[A-Z]+:[A-Z0-9.\-]+$/.test(ticker)) throw new Error('Ticker should look like NASDAQ:AMZN or KASE:KZAP');
  if (!(shares > 0) || !(price >= 0)) throw new Error('Shares and price must be positive numbers');
  if (!m) throw new Error('Bad date');
  const market = /^KZ$/i.test(p.market) || /^KASE:/.test(ticker) ? 'KZ' : 'US';
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = book_().getSheetByName('Trades') || (buildTrades_(), book_().getSheetByName('Trades'));
    const col = sh.getRange('C2:C1000').getValues();
    let row = 2;
    for (let i = col.length - 1; i >= 0; i--) if (String(col[i][0]).trim()) { row = i + 3; break; }
    sh.getRange(row, 1, 1, 7).setValues([[new Date(+m[1], +m[2] - 1, +m[3]),
      /sell/i.test(p.side) ? 'Sell' : 'Buy', ticker, String(p.name || ticker.split(':')[1]).slice(0, 60), market, shares, price]]);
  } finally {
    lock.releaseLock();
  }
  afterTradesChange_();
}

function deleteTrade_(p) {
  const row = Number(p.row);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = book_().getSheetByName('Trades');
    if (!sh || !(row >= 2) || row > sh.getLastRow()) throw new Error('Trade not found');
    const r = sh.getRange(row, 1, 1, 7).getValues()[0];
    // Make sure the row still holds the trade the app showed (rows can shift)
    if (String(r[2]).trim().toUpperCase() !== String(p.ticker || '').toUpperCase() || Number(r[5]) !== parseAmount_(p.shares)) {
      throw new Error('The Trades tab changed. Pull to refresh and try again.');
    }
    sh.deleteRow(row);
  } finally {
    lock.releaseLock();
  }
  afterTradesChange_();
}

/** Script edits don't fire onEdit, so rebuild here like a hand edit would. */
function afterTradesChange_() {
  CacheService.getScriptCache().remove('pmarket');
  try { buildPortfolio(); } catch (err) { console.warn(err); }
  scheduleHistory_();
}

/** Prices, ₸ rate, news and earnings for what you hold, plus Claude's brief. Cached for 10 minutes. */
function market_(force) {
  const cache = CacheService.getScriptCache();
  if (!force) {
    const hit = cache.get('pmarket');
    if (hit) return JSON.parse(hit);
  }
  const held = holdings_().filter(function (h) { return h.shares > 1e-9; });
  const us = held.filter(function (h) { return h.market === 'US'; }).map(function (h) { return h.ticker.replace(/^[A-Z]+:/, ''); });
  const kz = held.filter(function (h) { return h.market === 'KZ'; });
  const ua = { muteHttpExceptions: true, headers: { 'User-Agent': 'Mozilla/5.0' } };
  const yahooSyms = us.map(function (s) { return s.replace('.', '-'); }).concat(['SPY', 'QQQ', 'KZT=X']);
  const reqs = [];
  yahooSyms.forEach(function (s) {
    reqs.push(Object.assign({ url: 'https://query1.finance.yahoo.com/v8/finance/chart/' + encodeURIComponent(s) + '?range=5d&interval=1d' }, ua));
  });
  held.forEach(function (h) {
    const t = h.ticker.replace(/^[A-Z]+:/, ''), core = newsName_(h.name);
    const q = h.market === 'KZ' ? '"' + core + '"' : '("' + core + '" OR "' + t + '") stock';
    reqs.push(Object.assign({ url: 'https://news.google.com/rss/search?hl=en-US&gl=US&ceid=US:en&q=' + encodeURIComponent(q + ' when:2d') }, ua));
    reqs.push(Object.assign({ url: h.market === 'KZ' ? 'https://news.google.com/rss/search?hl=ru&gl=KZ&ceid=KZ:ru&q=' + encodeURIComponent('"' + core + '" when:2d')
      : 'https://feeds.finance.yahoo.com/rss/2.0/headline?s=' + encodeURIComponent(t.replace('.', '-')) + '&region=US&lang=en-US' }, ua));
  });
  us.forEach(function (s) {
    reqs.push(Object.assign({ url: 'https://stockanalysis.com/stocks/' + encodeURIComponent(s.toLowerCase()) + '/' }, ua));
  });
  const res = UrlFetchApp.fetchAll(reqs);
  let i = 0;

  const quotes = [];
  let usdkzt = 0;
  yahooSyms.forEach(function (s) {
    const r = res[i++];
    try {
      const c = JSON.parse(r.getContentText()).chart.result[0];
      const closes = (c.indicators.quote[0].close || []).filter(function (x) { return x != null; });
      const price = c.meta.regularMarketPrice || closes[closes.length - 1];
      const prev = closes.length > 1 ? closes[closes.length - 2] : price;
      if (s === 'KZT=X') usdkzt = price;
      else quotes.push({ symbol: s.replace('-', '.'), price: price, prevClose: prev });
    } catch (err) { console.warn('Yahoo ' + s + ': ' + err); }
  });
  kz.forEach(function (h) {
    try {
      const closes = kaseCloses_(h.ticker.replace(/^[A-Z]+:/, ''), new Date(Date.now() - 10 * 864e5));
      const days = Object.keys(closes).sort();
      const price = kaseNow_(h.ticker) || closes[days[days.length - 1]];
      const prev = days.length > 1 ? closes[days[days.length - 2]] : price;
      if (price) quotes.push({ symbol: h.ticker.replace(/^[A-Z]+:/, ''), price: price, prevClose: prev });
    } catch (err) { console.warn('KASE ' + h.ticker + ': ' + err); }
  });
  if (!usdkzt) try { usdkzt = Number(book_().getSheetByName('Portfolio').getRange('F1').getValue()) || 0; } catch (err) {}

  const news = [];
  held.forEach(function (h) {
    const feeds = [res[i++], res[i++]];
    try { news.push.apply(news, pickNews_(h, feeds)); } catch (err) { console.warn('News ' + h.ticker + ': ' + err); }
  });
  news.sort(function (a, b) { return b.at < a.at ? -1 : b.at > a.at ? 1 : 0; });

  const earnings = [];
  const months = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  us.forEach(function (s) {
    const r = res[i++];
    const m = r.getResponseCode() === 200 &&
      r.getContentText().match(/earningsDate:"([A-Z][a-z]{2})[a-z]*\.? (\d{1,2}), (\d{4})"(?:,earningsDateLabel:"([^"]*)")?/);
    if (!m || months.indexOf(m[1]) < 0) return;
    const d = m[3] + '-' + String(months.indexOf(m[1]) + 1).padStart(2, '0') + '-' + m[2].padStart(2, '0');
    earnings.push({ symbol: s, date: d, confirmed: !/est/i.test(m[4] || '') });
  });

  const tz = book_().getSpreadsheetTimeZone();
  const out = { asOf: Utilities.formatDate(new Date(), tz, 'd MMM HH:mm'), usdkzt: usdkzt,
    quotes: quotes, news: news, earnings: earnings, brief: '', mood: null };
  try { Object.assign(out, briefClaude_(out, held)); } catch (err) { console.warn('Brief: ' + err); }
  cache.put('pmarket', JSON.stringify(out), 600);
  return out;
}

/** One Messages API call (same settings as aiCategory_). Returns the parsed response or null. */
function claude_(body) {
  const key = PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY');
  if (!key) return null;
  const res = UrlFetchApp.fetch('https://api.anthropic.com/v1/messages', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: { 'x-api-key': key, 'anthropic-version': '2026-10-21', 'anthropic-beta': 'server-side-fallback-2026-07-01' },
    payload: JSON.stringify(Object.assign({ model: 'claude-opus-5-5', fallbacks: 'default' }, body)),
  });
  if (res.getResponseCode() !== 200) {
    console.warn('Claude API ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 300));
    return null;
  }
  return JSON.parse(res.getContentText());
}

/** The word(s) a headline must contain to be about this company: "Meta Platforms, Inc." → "Meta". */
function newsName_(name) {
  const w = String(name || '').replace(/\.(com|kz|io|net)\b/gi, '').replace(/[,.]?\s+(inc|corp|corporation|co|company|ltd|plc|holdings?|group|platforms|technologies|class [a-z]|ads?|gdr|sa|nv|ag|jsc|ao|пао|ао)\.?\b.*$/i, '').trim();
  return w || String(name || '').trim();
}

/** Up to 4 fresh headlines that are really about this stock, newest first, from Google News and Yahoo RSS. */
function pickNews_(h, feeds) {
  const sym = h.ticker.replace(/^[A-Z]+:/, ''), core = newsName_(h.name);
  const esc = function (x) { return x.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'); };
  const about = new RegExp('(^|[^\\w$])(' + esc(core) + (sym.length > 1 ? '|\\$?' + esc(sym) : '') + ')(?![\\w])', 'i');
  const roundup = /(feature highlights|stocks? to (watch|buy)|top \d+|\d+ (stocks|reasons)|stock market today|dow jones|s&p 500 (futures|today)|premarket|after.hours movers|biggest movers|analyst blog|bull of the day|bear of the day)/i;
  const cutoff = Date.now() - 48 * 36e5, seen = {}, out = [];
  feeds.forEach(function (r) {
    if (!r || r.getResponseCode() !== 200) return;
    const ch = XmlService.parse(r.getContentText()).getRootElement().getChild('channel');
    (ch ? ch.getChildren('item') : []).forEach(function (it) {
      const src = it.getChild('source');
      let title = String(it.getChildText('title') || '').trim(), source = src ? src.getText() : '';
      if (src) title = title.replace(/ - [^-]+$/, '');
      else { const m = String(it.getChildText('link') || '').match(/https?:\/\/(?:www\.)?([^\/]+)/); source = m ? m[1] : 'Yahoo Finance'; }
      const when = new Date(it.getChildText('pubDate'));
      if (!title || isNaN(when) || when.getTime() < cutoff || when.getTime() > Date.now() + 36e5) return;
      if (!about.test(title) || roundup.test(title) || /\bForm 4\b|stock price, news, quote|\b(call|put) \(|\b[A-Z]{2,5}, [A-Z]{2,5}, [A-Z]{2,5}\b/.test(title)) return;
      source = source.replace(/^www\./, '');
      const key = title.toLowerCase().replace(/[^a-zа-я0-9]+/g, ' ').trim().slice(0, 60);
      if (seen[key]) return;
      seen[key] = 1;
      out.push({ symbol: sym, title: title, url: it.getChildText('link'), source: source, at: when.toISOString(),
        date: Utilities.formatDate(when, 'UTC', 'yyyy-MM-dd'), sentiment: 'flat', why: '' });
    });
  });
  out.sort(function (a, b) { return b.at < a.at ? -1 : 1; });
  return out.slice(0, 4);
}

/** Short brief, news mood and an up/down tag per headline, from the fetched prices and headlines. */
function briefClaude_(m, held) {
  if (!m.quotes.length) return {};
  const lines = m.quotes.map(function (q) {
    return q.symbol + ': ' + q.price + ' (prev close ' + q.prevClose + ', ' + ((q.price / q.prevClose - 1) * 100).toFixed(2) + '%)';
  });
  const heads = m.news.map(function (n, k) { return k + '. [' + n.symbol + '] ' + n.title + ' (' + n.source + ', ' + (n.at || n.date).slice(0, 16).replace('T', ' ') + ' UTC)'; });
  const data = claude_({
    max_tokens: 4096,
    output_config: {
      effort: 'low',
      format: { type: 'json_schema', schema: {
        type: 'object', additionalProperties: false, required: ['brief', 'mood', 'tags'],
        properties: {
          brief: { type: 'string' }, mood: { type: 'integer' },
          tags: { type: 'array', items: { type: 'object', additionalProperties: false, required: ['i', 'sentiment', 'why'],
            properties: { i: { type: 'integer' }, sentiment: { type: 'string', enum: ['up', 'down', 'flat'] }, why: { type: 'string' } } } },
        } } },
    },
    system: 'You write a short daily brief for a private investor\'s stock portfolio app. Facts only, plain words, ' +
      'no advice to buy, sell or hold. Use only the prices and headlines given.',
    messages: [{ role: 'user', content:
      'Holdings: ' + held.map(function (h) { return h.ticker + ' (' + h.name + ')'; }).join(', ') +
      '\n\nLatest prices (SPY = S&P 500, QQQ = Nasdaq-100; KZ prices in tenge):\n' + lines.join('\n') +
      '\n\nHeadlines from the last 7 days:\n' + heads.join('\n') +
      '\n\nWrite: brief = 3 to 4 sentences on how these stocks did vs the market in the latest session and the likely reasons from the headlines. ' +
      'mood = 0 to 100, how good the news is for these stocks overall (50 neutral). ' +
      'tags = for each headline number i: whether it is likely good (up), bad (down) or neutral (flat) for that stock, and why in one short sentence.' }],
  });
  if (!data || data.stop_reason !== 'end_turn') return {};
  const block = (data.content || []).find(function (b) { return b.type === 'text'; });
  const j = JSON.parse(block.text);
  (j.tags || []).forEach(function (t) {
    const n = m.news[t.i];
    if (n) { n.sentiment = t.sentiment; n.why = t.why; }
  });
  return { brief: j.brief, mood: Math.max(0, Math.min(100, j.mood)) };
}

/** Answers a question about your stocks with web search. Only tickers and the question are sent. */
function askClaude_(q) {
  if (!q) throw new Error('Empty question');
  if (!PropertiesService.getScriptProperties().getProperty('ANTHROPIC_API_KEY')) {
    throw new Error('Ask needs ANTHROPIC_API_KEY in Script Properties');
  }
  const names = holdings_().filter(function (h) { return h.shares > 1e-9; })
    .map(function (h) { return h.ticker.replace(/^[A-Z]+:/, '') + ' (' + h.name + ')'; }).join(', ');
  const messages = [{ role: 'user', content: 'Today is ' + Utilities.formatDate(new Date(), 'Asia/Almaty', 'yyyy-MM-dd') +
    '. I hold: ' + names + '.\n\nQuestion: ' + q }];
  const body = {
    max_tokens: 8000,
    output_config: { effort: 'low' },
    tools: [{ type: 'web_search_20260318', name: 'web_search', max_uses: 4 }],
    system: 'You answer questions about the user\'s stocks for a portfolio app, in under 150 words of plain text ' +
      '(no Markdown headings or tables). Search the web for recent facts. Explain what happened and why; ' +
      'never tell the user to buy, sell or hold.',
    messages: messages,
  };
  let data = null;
  for (let turn = 0; turn < 3; turn++) {
    data = claude_(body);
    if (!data) throw new Error('Claude did not answer. Try again in a minute.');
    if (data.stop_reason !== 'pause_turn') break;
    messages.push({ role: 'assistant', content: data.content }); // let the server-side search continue
  }
  if (data.stop_reason === 'refusal') throw new Error('Claude could not answer that one.');
  const text = [], sources = [], seen = {};
  (data.content || []).forEach(function (b) {
    if (b.type === 'text') text.push(b.text);
    if (b.type === 'web_search_tool_result' && Array.isArray(b.content)) {
      b.content.forEach(function (r) {
        if (r.url && !seen[r.url] && sources.length < 6) { seen[r.url] = 1; sources.push({ url: r.url, title: r.title || r.url }); }
      });
    }
  });
  return { answer: text.join('').trim(), sources: sources };
}

/* ---------- Coach on the Ask tab: free models through OpenRouter ---------- */
// Needs OPENROUTER_API_KEY in Script Properties (free account at openrouter.ai → Keys → Create key).
// If ANTHROPIC_API_KEY is set as well, Claude answers instead.

const OR_PREFER = ['z-ai/glm-5.3:free', 'nvidia/nemotron-3-ultra-550b-a55b:free', 'google/gemma-4-31b-it:free'];

/** Free text models to try, best first; the list is checked against OpenRouter every 6 hours. */
function freeModels_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('ormodels');
  if (hit) return JSON.parse(hit);
  let ids = [];
  try {
    const d = JSON.parse(UrlFetchApp.fetch('https://openrouter.ai/api/v1/models', { muteHttpExceptions: true }).getContentText()).data || [];
    const free = d.filter(function (m) {
      const p = m.pricing || {}, out = (m.architecture && m.architecture.output_modalities) || ['text'];
      return Number(p.prompt) === 0 && Number(p.completion) === 0 && out.join() === 'text' && (m.context_length || 0) >= 32000;
    }).map(function (m) { return m.id; });
    ids = OR_PREFER.filter(function (id) { return free.indexOf(id) >= 0; });
  } catch (err) { console.warn('OpenRouter models: ' + err); }
  ids.push('openrouter/free');   // OpenRouter's own router over whatever free models are up
  cache.put('ormodels', JSON.stringify(ids), 21600);
  return ids;
}

/** One chat call, trying the next free model when one is busy or rate-limited. */
function openRouter_(system, messages) {
  const key = PropertiesService.getScriptProperties().getProperty('OPENROUTER_API_KEY');
  if (!key) return null;
  const models = freeModels_();
  let last = '';
  for (let i = 0; i < models.length && i < 4; i++) {
    const res = UrlFetchApp.fetch('https://openrouter.ai/api/v1/chat/completions', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { Authorization: 'Bearer ' + key, 'X-Title': 'Portfolio coach' },
      payload: JSON.stringify({ model: models[i], max_tokens: 1200, messages: [{ role: 'system', content: system }].concat(messages) }),
    });
    const code = res.getResponseCode();
    if (code === 200) {
      const j = JSON.parse(res.getContentText());
      const msg = j.choices && j.choices[0] && j.choices[0].message;
      const text = String((msg && msg.content) || '').replace(/<think>[\s\S]*?<\/think>/g, '').trim();
      if (text) return { text: text, model: j.model || models[i] };
      last = 'empty answer';
    } else {
      last = code + ' ' + res.getContentText().slice(0, 160);
      if (code === 401) throw new Error('OpenRouter rejected the key. Check OPENROUTER_API_KEY in Script Properties.');
    }
    console.warn('OpenRouter ' + models[i] + ': ' + last);
  }
  throw new Error(/429/.test(last) ? 'The free models hit their daily limit. Try again later.' : 'The free models are busy right now. Try again in a minute.');
}

/** Everything the coach knows: holdings with weights, concentration, results, news and dates. */
function coachContext_() {
  const m = market_(false), fx = m.usdkzt || 0;
  const px = {};
  m.quotes.forEach(function (q) { px[q.symbol] = q; });
  const rows = holdings_().filter(function (h) { return h.shares > 1e-9; }).map(function (h) {
    const s = h.ticker.replace(/^[A-Z]+:/, ''), q = px[s];
    const price = q && q.price > 0 ? q.price : h.cost / h.shares, prev = q && q.prevClose > 0 ? q.prevClose : price;
    const usd = function (v) { return h.market === 'KZ' ? (fx ? v / fx : 0) : v; };
    return { s: s, name: h.name, market: h.market, value: usd(price * h.shares), cost: usd(h.cost), realized: usd(h.realized),
      day: (price / prev - 1) * 100, pl: h.cost ? (price * h.shares / h.cost - 1) * 100 : 0 };
  }).sort(function (a, b) { return b.value - a.value; });
  const total = rows.reduce(function (a, r) { return a + r.value; }, 0) || 1;
  const cost = rows.reduce(function (a, r) { return a + r.cost; }, 0);
  const w = rows.map(function (r) { return r.value / total; });
  const hhi = w.reduce(function (a, x) { return a + x * x; }, 0);
  const f = function (x, d) { return (x >= 0 ? '+' : '') + x.toFixed(d === undefined ? 1 : d); };
  const usd = function (x) { return '$' + Math.round(x).toLocaleString('en-US'); };
  const p = tradesPayload_(), t = p.totals || {}, perf = p.perf || [], last = perf[perf.length - 1];
  const spy = px.SPY;
  const lines = [
    'Date: ' + Utilities.formatDate(new Date(), 'Asia/Almaty', 'yyyy-MM-dd') + '. Prices as of ' + m.asOf + '. USD/KZT ' + (fx ? fx.toFixed(1) : 'unknown') + '.',
    'Stocks worth ' + usd(total) + ', money put in ' + usd(cost) + ' (' + f((total / (cost || 1) - 1) * 100) + '%). ' +
      (t.netWorthKZT ? 'Net worth with cash and debts ' + Math.round(t.netWorthKZT).toLocaleString('ru-RU') + ' KZT' +
        (t.cashKZT !== null && t.cashKZT !== undefined ? ', cash ' + Math.round(t.cashKZT).toLocaleString('ru-RU') + ' KZT' : '') + '.' : ''),
    'Holdings (value, share of stocks, profit since bought, today):',
  ].concat(rows.map(function (r, i) {
    return '- ' + r.s + ' (' + r.name + ', ' + (r.market === 'KZ' ? 'KASE' : 'US') + '): ' + usd(r.value) + ', ' + (w[i] * 100).toFixed(1) + '%, ' +
      f(r.pl) + '%, today ' + f(r.day, 2) + '%' + (Math.abs(r.realized) > 1 ? ', profit from past sales ' + usd(r.realized) : '');
  })).concat([
    'Concentration: biggest ' + (w[0] ? (w[0] * 100).toFixed(0) : 0) + '%, top 3 ' + (w.slice(0, 3).reduce(function (a, x) { return a + x; }, 0) * 100).toFixed(0) +
      '%, effectively ' + (hhi ? (1 / hhi).toFixed(1) : 0) + ' equal-sized stocks out of ' + rows.length + '. KASE share ' +
      (rows.filter(function (r) { return r.market === 'KZ'; }).reduce(function (a, r) { return a + r.value; }, 0) / total * 100).toFixed(0) + '%.',
    last ? 'Time-weighted return since ' + perf[0][0] + ': me ' + f(last[1] * 100) + '%, S&P 500 ' + f(last[2] * 100) + '%, Nasdaq-100 ' + f(last[3] * 100) + '%.' : '',
    spy ? 'S&P 500 today ' + f((spy.price / spy.prevClose - 1) * 100, 2) + '%.' : '',
    'Upcoming earnings: ' + (m.earnings.map(function (e) { return e.symbol + ' ' + e.date + (e.confirmed ? '' : ' (expected)'); }).join(', ') || 'none known') + '.',
    'Recent headlines:',
  ]).concat(m.news.slice(0, 14).map(function (n) { return '- [' + n.symbol + '] ' + n.title + ' (' + n.source + ', ' + (n.at || n.date).slice(0, 16).replace('T', ' ') + ' UTC)'; }));
  return lines.filter(String).join('\n');
}

const COACH_SYSTEM =
  'You are the investing coach inside the user\'s personal portfolio app. The user is a private investor in Kazakhstan ' +
  'who holds US stocks and stocks on the Kazakhstan Stock Exchange (KASE). Below is their live portfolio data.\n\n' +
  'How you coach:\n' +
  '- Be direct and warm, like a good coach: short answers (under 150 words unless asked for more), plain words, no jargon without a one-line explanation.\n' +
  '- Always ground what you say in their numbers: name the stocks, weights and returns.\n' +
  '- Point out risks they may not see: concentration in one stock or theme, currency (tenge vs dollar), upcoming earnings, how they compare with the S&P 500.\n' +
  '- Help them think, not obey: explain trade-offs, give rules of thumb (position size, diversification, rebalancing), and end with one useful question or next step when it fits.\n' +
  '- Do not tell them to buy or sell a specific stock and do not predict prices. If asked, lay out what to weigh instead.\n' +
  '- You cannot browse the web: for news use only the headlines below and say when you do not know.\n' +
  '- Reply in the language the user writes in (Russian, Kazakh or English). Plain text, short paragraphs or dashes, no tables.\n\n' +
  'Portfolio data:\n';

/** Coach chat. msgs = [{role:'user'|'assistant', content}], the last one from the user. */
function coach_(msgs) {
  msgs = (Array.isArray(msgs) ? msgs : []).filter(function (x) { return x && (x.role === 'user' || x.role === 'assistant') && x.content; })
    .slice(-10).map(function (x) { return { role: x.role, content: String(x.content).slice(0, 2000) }; });
  if (!msgs.length || msgs[msgs.length - 1].role !== 'user') throw new Error('Empty question');
  while (msgs[0].role !== 'user') msgs.shift();
  const system = COACH_SYSTEM + coachContext_();
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('ANTHROPIC_API_KEY')) {
    const data = claude_({ max_tokens: 4000, output_config: { effort: 'low' }, system: system, messages: msgs });
    const b = data && data.stop_reason === 'end_turn' && (data.content || []).find(function (x) { return x.type === 'text'; });
    if (b) return { answer: b.text.trim(), model: 'Claude' };
  }
  const r = openRouter_(system, msgs);
  if (!r) throw new Error('The coach needs OPENROUTER_API_KEY in Script Properties (a free key from openrouter.ai).');
  return { answer: r.text, model: r.model.replace(/:free$/, '') };
}

/**
 * Connects the coach to OpenRouter without copying a key: run this, open the link it logs, sign in
 * and approve. OpenRouter sends a one-time code back to this web app, which swaps it for a key and
 * saves it as OPENROUTER_API_KEY. The link works once, for 10 minutes.
 */
function connectOpenRouter() {
  const bytes = Utilities.getUuid() + Utilities.getUuid() + Utilities.getUuid();
  const verifier = bytes.replace(/-/g, '');
  const challenge = Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, verifier)).replace(/=+$/, '');
  PropertiesService.getScriptProperties().setProperty('OR_PKCE', verifier + '|' + (Date.now() + 10 * 60 * 1000));
  // This project's web app (same URL as in index.html and portfolio/index.html)
  const callback = 'https://script.google.com/macros/s/AKfycbzgcjb4IdKOg30fFWrZTJKJ_3ETm_ViA7F_hlC-80jK78E-HjPdm0_2rus67wTgseo/exec/orcb';
  const url = 'https://openrouter.ai/auth?callback_url=' + encodeURIComponent(callback) +
    '&code_challenge=' + challenge + '&code_challenge_method=S256';
  console.log('Open this link within 10 minutes, sign in and approve:\n' + url);
  return url;
}

/** OpenRouter redirects here with ?code=… after you approve. */
function openRouterCallback_(code) {
  const props = PropertiesService.getScriptProperties();
  const saved = String(props.getProperty('OR_PKCE') || '').split('|');
  props.deleteProperty('OR_PKCE');   // one use only
  let msg;
  if (!code || !saved[0] || Date.now() > Number(saved[1] || 0)) {
    msg = 'This link has expired. Run connectOpenRouter in Apps Script again.';
  } else {
    const res = UrlFetchApp.fetch('https://openrouter.ai/api/v1/auth/keys', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      payload: JSON.stringify({ code: String(code), code_verifier: saved[0], code_challenge_method: 'S256' }),
    });
    const j = res.getResponseCode() === 200 ? JSON.parse(res.getContentText()) : {};
    if (j.key) {
      props.setProperty('OPENROUTER_API_KEY', j.key);
      CacheService.getScriptCache().remove('ormodels');
      msg = 'Coach connected. Go back to the Portfolio app and ask it something.';
    } else {
      console.warn('OpenRouter key exchange ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
      msg = 'OpenRouter did not hand over a key. Run connectOpenRouter again.';
    }
  }
  return HtmlService.createHtmlOutput('<p style="font:20px system-ui;padding:24px">' + msg + '</p>').setTitle('Portfolio coach');
}
