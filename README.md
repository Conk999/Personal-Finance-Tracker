# Personal Finance Tracker — Gmail, Google Sheets, Apps Script & Telegram Bot

**English** | [Bahasa Indonesia](README.id.md)

A free, serverless automated personal finance tracker connecting **Gmail**, **Google Apps Script**, **Google Sheets**, and a **Telegram Bot**. Tailored for the Indonesian banking and e-wallet ecosystem (**BCA**, **SeaBank**, **DANA**, **GoPay**, **GoPay Merchant**, **ShopeePay**, and **Cash/Tunai**).

## Key Features

- **Automated Email Transaction Reader (`checkBankEmails`):** Polls transaction emails from BCA (`Internet Transaction Journal`), SeaBank, DANA, GoPay, and ShopeePay every minute. Tracks emails by **`Message ID`** so multiple BCA emails sharing the same subject thread are all captured reliably.
- **Smart Deduplication:** Prevents double-logging between manual Telegram entries and incoming bank emails within a 120-minute window, while still allowing two distinct bank emails with the same amount.
- **Real-Time Multi-Wallet Tracking:** Tracks live balances across 7 wallets in Telegram (`/dompet`) and automatically syncs the `Saldo Saat Ini` (Current Balance) column in the Google Sheets `Dompet` tab.
- **GoPay Merchant → BCA Settlement Flow:**
  - Enforces GoPay Merchant's **Rp10,000** minimum payout threshold (for both manual `cair` and the scheduled 22:00 auto-settlement).
  - Logs payouts as **`Menunggu Pencairan`** (Pending Settlement): deducts GoPay Merchant immediately while holding BCA unchanged until confirmed via the **`✅ Dana Masuk BCA`** button or auto-matched against an incoming BCA credit email.
- **Auto-Savings to SeaBank:** Categorizing an expense from another wallet as **`Nabung`** automatically transfers that balance into **SeaBank**.
- **Auto-Monthly Tabs & Dynamic Budget Dashboard:** Logs transactions into `Transaksi <Mon> <YYYY>` (e.g., `Transaksi Des 2026`, `Transaksi Jan 2027`). The `Budget` tab uses dynamic `INDIRECT` + `CHOOSE` formulas so monthly totals roll over automatically without manual formula edits.
- **Daily Budget Summary:** Sends a nightly remaining-budget digest per category (23:00–00:00) with color-coded status indicators.

## System Architecture

```mermaid
flowchart LR
    A["Bank / E-Wallet Emails"] -->|"Auto-Forward (optional)"| B["Primary Gmail"]
    B -->|"1-min Trigger"| C["Google Apps Script"]
    D["Telegram Bot"] <-->|"Webhook (200 OK)"| C
    C <--> E["Google Sheets (Transaksi, Budget, Dompet)"]
```

## Telegram Commands

| Command / Format | Function | Example |
| :--- | :--- | :--- |
| `<title> <amount> [wallet]` | Log a `Pending` expense + inline category buttons | `makan 20k`, `kuota 50k gopay` |
| `masuk <amount> [wallet]` | Log income (amount & wallet in any order) | `masuk 100k bca`, `masuk gpm 50k` |
| `pindah <amount> <from> <to>` | Log an inter-wallet transfer (excluded from expenses) | `pindah 500k bca seabank` |
| `cair <amount>` / `cair semua` | Request GoPay Merchant → BCA payout (`Menunggu Pencairan`) | `cair 50k`, `cair semua` |
| `/dompet` | View live balance per wallet, pending payouts, and total | `/dompet` |
| `/set <wallet> <amount>` | Calibrate `Saldo Awal` so bot balances match actual balances | `/set bca 76k`, `/set gpm 50k` |
| `/saldo` | Monthly summary, Mon–Sat allowance projection, and spend per wallet | `/saldo` |
| `/budget` | View remaining budget per category for the current month | `/budget` |
| *Reply to a transaction message* | Rename the transaction title in Sheets and Telegram | Reply with the new title |

## Setup Guide

### 1. Create a Telegram Bot
1. Create a bot via `@BotFather` on Telegram and save your **Bot Token**.
2. Retrieve your Telegram **Chat ID** (for example, via `@userinfobot`).

### 2. Configure Google Sheets & Apps Script
1. Create a new Google Spreadsheet (set locale to Indonesia under **File → Settings → Locale: Indonesia**, or see Technical Notes below for English locale).
2. Open **Extensions → Apps Script**, paste `code.gs`, and save (**Ctrl+S**).
3. Go to **Project Settings** (gear icon) → **Script Properties** and add these 4 keys:

| Property | Value |
| :--- | :--- |
| `BOT_TOKEN` | Telegram Bot Token from `@BotFather` |
| `CHAT_ID` | Your Telegram Chat ID |
| `SECRET_TOKEN` | Random secret string (for optional shortcut endpoint) |
| `WEB_APP_URL` | Deployed Web App URL (filled in Step 3) |

### 3. Deploy Web App & Register Webhook
1. Run **`setupSheets`** once from the Apps Script editor to initialize `Transaksi <Mon> <YYYY>`, `Budget`, and `Dompet`.
2. Click **Deploy → New deployment → Web app**:
   - **Execute as:** Me
   - **Who has access:** Anyone
3. Copy the **Web app URL** and save it in Script Properties as **`WEB_APP_URL`**.
4. Run **`setWebhook`** once from the editor.

> **Important when updating code:** Never create a new deployment (it changes the webhook URL). Always update via **Deploy → Manage deployments → Edit (pencil icon) → Version: New version → Deploy**.

### 4. Add 3 Time-Driven Triggers
Open **Triggers** (clock icon in the left sidebar) → **+ Add Trigger** for these three functions:

| Function | Event Source | Schedule | Purpose |
| :--- | :--- | :--- | :--- |
| `checkBankEmails` | Time-driven | Minutes timer → **Every minute** | Reads new bank/e-wallet emails |
| `autoSettleGoPayMerchant` | Time-driven | Day timer → **10pm to 11pm** | Queues GoPay Merchant settlement (≥ Rp10,000) |
| `sendDailyBudgetSummary` | Time-driven | Day timer → **11pm to midnight** | Sends daily remaining-budget recap to Telegram |

### 5. (Optional) Gmail Auto-Forward for a Separate Bank Email Account
If your bank emails arrive at a different Gmail account than the one hosting Apps Script:
1. In the bank-email Gmail account, open **Settings → Forwarding and POP/IMAP → Add a forwarding address**, verify your Apps Script Gmail address, and leave global forwarding set to **Disable forwarding**.
2. Open **Filters and Blocked Addresses → Create a new filter** and paste this into the **`From`** field:
   ```text
   bca.co.id OR seabank.co.id OR dana.id OR gopay.co.id OR shopee.co.id
   ```
3. Click **Create filter** → check **Forward it to** your Apps Script Gmail address → **Create filter**.

## Customization

All user settings live at the top of `code.gs`:
- **`CONFIG`:** Adjust `DAILY_ALLOWANCE`, `DUPLICATE_WINDOW_MINUTES`, `GOPAY_MERCHANT_MIN_SETTLE`, or `TIMEZONE`.
- **`CATEGORIES`:** Customize categories and example monthly budget targets (after editing, re-run `updateBudgetCategories` and `setupBudgetDashboard`).
- **`WALLETS`:** Add or edit wallets (after editing, re-run `setupWalletSheet`; existing starting balances are preserved).

## Technical & Security Notes

- **Spreadsheet Locale Separator:** `setupBudgetDashboard()` uses semicolon (`;`) separators for Indonesian-locale Sheets (`id_ID`). If your spreadsheet uses an English locale (`en_US`), change `const sep = ';'` to `const sep = ','`.
- **Telegram `200 OK` Webhook Response:** The webhook handler returns `HtmlService.createHtmlOutput('OK')` (instead of `ContentService`) to avoid `302` redirects that cause Telegram retry loops, paired with `update_id` deduplication via `CacheService`.
- **Privacy:** No tokens, email addresses, or spreadsheet IDs are hardcoded in `code.gs`. Remove or mask personal account details and balances before sharing screenshots publicly.