# Budget Bot: bank statement PDF → 50/30/20 budget, via Telegram

A personal automation I use for my own monthly budget. Once a week the bot asks me on Telegram for my current N26 bank statement (PDF). It parses the transactions, checks them against the statement's own totals, categorizes what it already knows and asks me about the rest with inline buttons. When a month has no open questions, it fills my 50/30/20 budget workbook (Needs / Wants / Savings) and uploads a calculated copy to Google Drive.

Before, I filled this workbook by hand every month. Now it is answering a few button questions per week.

> The bot's messages and code comments are in Turkish, because I built it for myself. This README is in English.

## How it works

```
N26 statement PDF ──► n26pdf.py ──► core.py ──────────► budget.py ──► Excel workbook ──► drive.py ──► Google Drive
 (sent on Telegram)   parse +       store (SQLite),     fill the        (local)           drive.file
                      verify        classify, ask,      template                         scope only
                      totals        learn rules
                                        ▲
                                        │ inline buttons
                                   bot.py (Telegram, long polling)
```

- **`n26pdf.py`** turns the statement into transactions with `pypdf` and rejects it if the parsed sums do not match the statement's summary page (outgoing, incoming, old and new balance). Counterparty IBANs are dropped while parsing.
- **`core.py`** stores transactions in SQLite and decides for each one: known rule, N26 card category, or ask. Merchant names are normalized (`BOLT.EUO1234567890` → `Bolt`), so a learned answer applies to every future ride. Transfers to people are remembered as "person + amount (±5%)", and anything unusual (large amounts outside the remembered range, PayPal, incoming money from people) is always asked again.
- **Mid-month and final statements overlap.** Re-importing is idempotent: transactions are matched across statements (±3 days, same amount), answers carry over, and if an unexpectedly large share of transactions would disappear, nothing is deleted and the bot warns instead.
- **Coverage tracking:** the bot knows which days are covered by which statement and asks for the missing period (for example the last days of a finished month).
- **Refunds** can be booked against last month's expense, rent is booked into the month named in the payment reference.
- **`budget.py`** fills the workbook layout, keeps formulas, shrinks values that would not fit and folds overflow rows into "Other" with a warning.
- **`drive.py`** uploads a copy whose formulas were calculated by Excel (`excel_export.ps1`), because phone previews do not calculate formulas.

## Security by design

- **No bank access.** No credentials, no banking API; the bot only reads a PDF that I send it.
- **Single user.** The bot answers one Telegram chat id and silently ignores everyone else.
- **No inbound connections.** Long polling only; no open port on the laptop.
- **Minimal retention.** The PDF is processed in memory and the message is deleted from the chat right away. Bot messages that contain amounts are deleted after 30 minutes.
- **Least privilege on Google.** Drive access uses only the `drive.file` scope, so the bot sees nothing but the files it created. The weekly re-login from the phone (OAuth device flow) is locked to the first Google account used, so a leaked code cannot redirect budget files to someone else's Drive.
- **No secrets in logs or git.** The token is never logged (HTTP client logs are silenced because the URL contains it); `.env`, the database, learned rules and all statement/workbook files are git-ignored.
- **No LLM.** Financial data is not sent to any AI service. Categorization is deterministic and verifiable.
- **Known residual risks:** Telegram bot chats are not end-to-end encrypted, and the local SQLite file is unencrypted (relies on disk encryption).

## Setup

Requirements: Python 3.11+, Windows with Excel for the calculated Drive copy (optional).

```bash
pip install python-telegram-bot[job-queue] pypdf openpyxl
pip install google-api-python-client google-auth-oauthlib requests   # only for Drive upload
```

1. Create a bot with @BotFather, copy `.env.example` to `.env` and paste the token.
2. Run `python bot.py`, send `/start`, copy the chat id from the console into `ALLOWED_CHAT_ID`.
3. Point `TEMPLATE` to your budget workbook. The cell layout is defined in `budget.py` (`LAYOUT`); adapt it to your own sheet.
4. Optional Drive upload: create an OAuth client with the Drive API enabled, save it as `data/google_client.json`, run `python drive.py giris` once.

Commands: `/durum` (status and coverage), `/sorular` (open questions), `/excel` (rewrite workbook), `/dosya [YYYY-MM]` (send workbook and PDF to Telegram), `/drive` (renew Drive login from the phone).

## Tests

`test/device_test.py` tests the Drive device-flow login against fake Google and Telegram endpoints (account lock, token age, renewal reminders). The parser and classification tests run against my real bank statements, so they are not published.
