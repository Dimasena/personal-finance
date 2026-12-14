# Expense tracker

Website / iPhone → Google Apps Script → Google Sheet "Personal Finances".

- Site: https://dimasena.github.io/expense-tracker/ — switch **Expense / Income** at the top.
- Expenses go to columns C/D of the leftmost (current month) tab as `Name_MM/dd`, income to A/B.
- **Category (column E)** is filled automatically:
  1. the **Rules** tab (keyword → category, longest keyword wins, edit freely);
  2. Claude, if `ANTHROPIC_API_KEY` is set (Apps Script → Project Settings → Script Properties) — its answer is saved to Rules;
  3. otherwise `Other`.
  Change a category in the dropdown and that merchant is remembered (Rules, source `you`).
- Right side of each month tab: USD rate, **Net worth**, Left this month, spending by category + donut chart.
- A new month tab is created automatically on the 1st at 06:00 (or menu **Budget → Start new month**).
- **Trades** tab: one row per buy/sell (price in $ for US, ₸ for KZ). The **Portfolio** tab rebuilds itself from it (average cost, realized profit). **Cash & bank** adds up "Left this month" from every month tab, plus the yellow **Cash before tracking** cell for money you had before.
- **Debts** tab: one row per debt — person, `I owe` or `Owes me`, amount in ₸. Counted in net worth (Portfolio → Others owe me / I owe). Delete the row when it's paid back.
- **History** tab: every day since your first trade, rebuilt from Trades with past prices (US from Yahoo, KZ from KASE) — invested, value, profit incl. sold, cash, debts, money moving between brokers, net worth. Rebuilds a minute after you edit Trades, nightly at 22:00, or via Budget → Rebuild history. KZ prices in Portfolio come from KASE automatically.
- **Performance** tab: how your stocks did vs the S&P 500 (SPY) and Nasdaq-100 (QQQ) since your first trade — time-weighted return (buying and selling don't count as gains) with CAGR, a line chart, and what each stock added or took away in percentage points (they add up to your total). In $, KZ stocks at that day's ₸ rate. Rebuilt together with History, or via Budget → Rebuild performance.
- **Earnings in Google Calendar**: every Monday at 08:00 the next earnings date of each US stock you hold is added to your calendar as an all-day event (from stockanalysis.com; "(expected)" = not confirmed yet), moved if the date changes, and removed when you sell the stock. Run it now via Budget → Update earnings in Calendar.
- First install: paste `Code.gs` into Apps Script and run `setupAll` once (creates triggers and tabs, keeps existing data).
- After changing `Code.gs`: Deploy → Manage deployments → ✏️ → Version: New version → Deploy (URL stays the same).
