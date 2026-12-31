Wishbloom Ledger — Multi-Platform Creator Bookkeeping & Tax Suite

Open-source Google Apps Script source code for the Wishbloom Ledger Google Sheets template.
This repository publishes the complete, unminified script files (Code.gs and Helpers.gs) used inside Wishbloom Ledger so creators can independently verify how their API keys, webhooks, and sales records are handled before connecting any storefront.

🔒 Security & Privacy Architecture

• 100% Self-Hosted (Zero External Servers): All scripts run directly inside your own Google Drive account. No API keys, customer emails, or financial figures are ever transmitted to Wishbloom or any third-party middleware.
• Zero-Cell Private Credential Vault (UserProperties & ScriptProperties): API keys are entered via Google Apps Script's native ui.prompt() dialog (Set API Keys (Private Vault)) and written directly into hidden property storage. Plaintext API keys never touch a spreadsheet cell, PDF/CSV export, or Google Sheets Version History.
• Header-Based Authentication & Host Pinning:
	• Gumroad API: Sends read-only tokens via Authorization: Bearer <token> headers rather than URL query parameters, and strictly pins pagination URLs to api.gumroad.com.
	• Jinxxy API: Authenticates via x-api-key headers against api.creators.jinxxy.com.
• Authenticated Webhooks Only (doPost): Incoming Ko-fi and Payhip webhook events are rejected unless a matching KOFI_VERIFY_TOKEN or PAYHIP_API_KEY (verified via SHA-256 HMAC signature) is stored in the private vault.
• Formula-Injection Sanitization (sanitizeFormulaText_): All untrusted external strings (product titles, buyer emails, order IDs, and log messages) are sanitized to escape leading =, +, -, and @ characters before being written to any sheet.

📂 Repository Contents

• Code.gs: Custom Creator Sync menu (onOpen), zero-cell credential vault dialogs, Gumroad & Jinxxy API syncers, daily 6:00 AM background trigger controls, BOOTH / Ko-fi / Payhip / Sellfy CSV normalizers, Ko-fi & Payhip live webhook receiver (doPost), multi-region tax schedule updater, non-destructive SKU mapper, and full-sheet Dark/Light theme switcher.
• Helpers.gs: Currency symbol detector, formula-injection sanitizer, ledger row helpers, Payhip refund updater, SHA-256 signature helper, Gumroad license verification (verifyLicenseKey_), and audit logger (logSyncEvent_).

🛍️ Supported Storefronts & Tax Regions

• Storefronts: BOOTH (booth.pm — Japanese & English CSV exports), Gumroad (API + daily auto-sync), Jinxxy (API + daily auto-sync), Ko-fi (Live Webhook + CSV), Payhip (Live Webhook + CSV), and Sellfy (CSV).
• Tax Schedules: US (IRS Quarterly), UK (HMRC Self-Assessment), Canada (CRA Quarterly), Australia (ATO BAS), and Standard Calendar Quarters.
Note: This repository contains the open-source Apps Script codebase for public security auditing. The pre-configured Google Sheets workbook, formulas, charts, and 3-minute setup walkthrough are available via Wishbloom on Gumroad.
