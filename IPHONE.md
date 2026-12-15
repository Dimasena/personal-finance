# iPhone automations (Shortcuts → Automation)

Set up on the iPhone (iOS 26 Shortcuts):

1. **Apple Pay** — "When I tap a Wallet pass or payment card" → Get Contents of URL
   (shortcut named "Open URLs")
   - URL: the Apps Script `/exec` link
   - Method POST, Request Body JSON: `name` = Transaction › Merchant, `amount` = Transaction › Amount
   Logs the payment straight into the sheet in the background; no site opens.

2. **Kaspi** — "When Kaspi.kz is closed" → Choose from Menu "Paid with Kaspi?"
   - Log expense → Open URLs `https://dimasena.github.io/personal-finance/`
   - Skip → nothing

To change or turn one off: Shortcuts → Library → Automation.
