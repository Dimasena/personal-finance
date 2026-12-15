# Portfolio app: what's built and ideas for next

## How it fits with your other apps
- **DailyScore** gave it the look (black, Barlow Condensed numbers, three rings, bottom tab bar) and the "score your day" idea.
- **expense-tracker** gave it the data model: the same Trades rows (Date, Buy/Sell, Ticker, Name, Market, Shares, Price), the same average-cost rules, US in $ and KZ in ₸, and your starting holdings (from START_HOLDINGS).

## Built so far
- **Today**: total in $ or ₸, today's change, profit since you bought, net worth with cash and debts, rings (today vs S&P, you vs S&P all time, news mood), a brief, a trend chart (value vs money put in, or you vs S&P and Nasdaq-100), concentration and diversity rings, allocation bars, upcoming earnings.
- **Stocks**: All / US / KASE, holdings with details, add and delete trades straight in the sheet's Trades tab.
- **News**: headlines per stock with ▲/▼ tags and a mood bar per stock.
- **Ask**: a coach chat on free OpenRouter models that sees your holdings, results and headlines (Claude answers instead if ANTHROPIC_API_KEY is set).
- Runs from the sheet's Apps Script (`?action=…`), installed on the iPhone Home Screen, connected with a one-tap pairing.

## Ideas
1. ~~**One source of truth**~~ (done): add a `?action=trades` endpoint to the expense-tracker's Code.gs, so the app reads the Trades tab directly instead of copy-paste, and a trade added in the app goes into the sheet.
2. **Morning brief at 08:00**: a scheduled Claude task writes the brief + news before you wake up, so opening the app is instant (no 1-minute wait).
3. **Price alerts**: "tell me if NBIS drops 5% in a day" or "KZAP above 35 000 ₸", as a notification once it's on your phone.
4. **Earnings week card**: the week before a stock reports, show what analysts expect and what happened last quarter; the day after, show the result vs expectations.
5. ~~**Net worth ring**~~ (done: net worth line): pull Cash & bank and Debts from the sheet so Today shows your whole net worth, not just stocks, plus the "Left this month" number from expenses.
6. **"Why did it move?"**: tap any stock with a big day % and Claude explains the move with sources (the Ask tab already does this by hand).
7. **Weekly report card** in DailyScore style: best/worst stock, you vs S&P and Nasdaq-100 for the week, streak of weeks beating the index.
8. **Dividends and fees**: log dividends and broker fees in Trades so profit is the real number.
9. **Sector and country view**: AI chips, cloud, uranium, Kazakhstan; shows when most of your money rides on one theme (right now: AI/tech).
10. ~~**Phone setup**~~ (done) (later, when you say so): Home Screen icon + a Shortcut like DailyScore's, and the Apple Pay automation from the expense tracker.
