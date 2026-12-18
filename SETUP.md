# Expense tracker

Website / iPhone → Google Apps Script → Google Sheet "Personal Finances".

- Site: https://dimasena.github.io/personal-finance/ — switch **Expense / Income** at the top.
- Expenses go to columns C/D of the leftmost (current month) tab as `Name_MM/dd`, income to A/B.
- **Category (column E)** is filled automatically:
  1. the **Rules** tab (keyword → category, longest keyword wins, edit freely);
  2. Claude, if `ANTHROPIC_API_KEY` is set (Apps Script → Project Settings → Script Properties) — its answer is saved to Rules;
  3. otherwise `Other`.
  Change a category in the dropdown and that merchant is remembered (Rules, source `you`).
- Right side of each month tab: USD rate, **Net worth**, Left this month, spending by category + donut chart.
- A new month tab is created automatically on the 1st at 06:00 (or menu **Budget → Start new month**).
- **Trades** tab: one row per buy/sell (price in $ for US, ₸ for KZ). The **Portfolio** tab rebuilds itself from it (average cost, realized profit). **Cash & bank** adds up "Left this month" from every month tab, plus the yellow **Cash before tracking** cell for money you had before.
- **US stocks: money put in** (Portfolio tab, under Net worth): yellow cells for the cash you deposited and what the shares you brought in were worth; shows worth now and your real gain on that money. "Cost" above it is different: it also counts profit from sales that you spent on new shares. Type the new deposit total when you send more money.
- **Subscriptions** tab: one row per subscription — name, amount in ₸, every Month or Year, the day (and month, for yearly ones). Every day at 09:00 the ones due that day are added to the current month tab as expenses (category Subscriptions). Shows the next charge, cost per month and the totals. Delete the row when you cancel. Budget → Log due subscriptions runs it now.
- **Debts** tab: one row per debt — person, `I owe` or `Owes me`, amount in ₸. Counted in net worth (Portfolio → Others owe me / I owe). Delete the row when it's paid back.
- **History** tab: every day since your first trade, rebuilt from Trades with past prices (US from Yahoo, KZ from KASE) — invested, value, profit incl. sold, cash, debts, money moving between brokers, net worth, and US stocks ($) and KASE stocks (₸) separately, each with its own chart. Rebuilds a minute after you edit Trades, nightly at 22:00, or via Budget → Rebuild history. KZ prices in Portfolio come from KASE automatically.
- **Performance** tab: how your stocks did vs the S&P 500 (SPY) and Nasdaq-100 (QQQ) since your first trade — time-weighted return (buying and selling don't count as gains) with CAGR, a line chart, and what each stock added or took away in percentage points (they add up to your total). In $, KZ stocks at that day's ₸ rate. Rebuilt together with History, or via Budget → Rebuild performance.
- **Earnings in Google Calendar**: every Monday at 08:00 the next earnings date of each US stock you hold is added to your calendar as an all-day event (from stockanalysis.com; "(expected)" = not confirmed yet), moved if the date changes, and removed when you sell the stock. Run it now via Budget → Update earnings in Calendar.
- First install: paste `Code.gs` into Apps Script and run `setupAll` once (creates triggers and tabs, keeps existing data).
- After changing `Code.gs`: Deploy → Manage deployments → ✏️ → Version: New version → Deploy (URL stays the same).
- **Portfolio app** (`portfolio/`, https://dimasena.github.io/personal-finance/portfolio/): your holdings, today's change, net worth, allocation, news with ▲/▼ tags, earnings dates and an Ask box, in the same dark style as Daily Score. It reads and writes the **Trades** tab: adding or deleting a trade in the app changes the tab, and Portfolio/History rebuild as if you had edited it by hand. Prices from Yahoo and KASE, news from Google News, cached 10 minutes. Brief, news tags and Ask use Claude when `ANTHROPIC_API_KEY` is set.
  - Setup: after deploying the new version, run `setupPortfolioApp` once in the Apps Script editor. It makes a private key and logs a link (`…/portfolio/?k=…`). Open that link in Safari on the iPhone → Share → **Add to Home Screen**. Keep the link private: it can read and change your trades. `resetPortfolioKey` makes a new one and turns the old link off. To connect a phone without typing the key: run `allowNewDevice`, then within 5 minutes tap Portfolio → Ask → **Connect this device** (one device per run).

### Portfolio coach (Ask tab)

The coach answers with free AI models through OpenRouter. One-time setup:

1. Sign in at https://openrouter.ai and create a key under **Keys** (free, no card needed).
2. In Apps Script: **Project Settings → Script Properties → Add**: `OPENROUTER_API_KEY` = your key.

Free models allow about 50 messages a day (1000 a day once the account has $10 of credit).
If `ANTHROPIC_API_KEY` is also set, Claude answers instead.
