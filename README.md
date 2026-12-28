# Sumford

A private Telegram spending dashboard backed by Google Apps Script and Sheets.
The source is public. Keep the spreadsheet, script properties and deployment credentials private.

## v9

The Mini App embeds the Sumford logo and remembers the selected theme when local storage is available. Tap Credits or P2P included in the overview to see those transactions. The spending chart highlights the largest category. Expand the list to see all categories.

- Choose a category for each outgoing P2P transfer in Telegram or Activity. Unassigned transfers appear under P2P transfers. Use All P2P transfers to see them across categories. Each transfer starts with a blank comment. Edits and deletions apply only to that transfer, even for repeated recipients.

- Open Activity and select a transaction to add or edit its comment. On purchases the checkbox also sets a default for future purchases matching the normalized merchant name. Uncheck it for a single exception. Save a blank comment with it checked to remove the default.
- Outgoing transfers count once in spending, category charts and budgets. The transfer subtotal is already included. Incoming credits appear separately, with the source when supplied, card suffix and balance after the credit. Pending payments stay separate.
- The optional OpenAI integration suggests categories for unfamiliar purchase merchants after the initial alert. Confirm to teach the bot. Comments are excluded from the model input. Use /ai for status and /aioff to pause. /aitest makes a billed request with a fictional merchant.

## Update an existing installation

To change bots, start the new bot from the same private Telegram account. Keep the original sheet, CHAT_ID and Apps Script deployment. Change BOT_TOKEN privately in Script Properties and call the private connectFinance_ helper from the editor. The Run dropdown hides private functions. Temporarily append `function reconnectFinanceOnce(){connectFinance_();}`, save, run reconnectFinanceOnce, check the execution log, then remove that wrapper and save. Never deploy the temporary wrapper. It verifies the private chat, checks for ledger history, restores the menu and commands, and clears the old update offset on the first connection or bot change. The original chat transcript stays with its bot.

Code.gs contains the complete server and embedded Mini App. dashboard.html is the readable matching client. Keep both synchronized. Run node test.js before publishing. Tests use synthetic records and mock services.

Preserve the bound project, its pollTelegram minute trigger, and script properties BOT_TOKEN, CHAT_ID, SHEET_ID, INGEST_KEY and OFFSET. OPENAI_API_KEY is optional. WEB_APP_URL can specify the existing HTTPS web app URL ending in /exec. Otherwise the script uses its service URL. Keep secrets out of version control.

The existing v5.1 schema reserves Transactions column K for Comment, Merchants column C for Default comment and Review column F for Resolution. Mark a review row as resolved only after verifying the matching ledger row.

Save the script and update the existing deployment to a new version to retain the shortcut URL. Publishing to GitHub alone does not update Apps Script.
