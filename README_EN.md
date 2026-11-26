# Outlook Gemini Email Assistant (Chrome Extension · Manifest V3)

**[简体中文](README.md) | [English](README_EN.md)**

An open-source Chrome Extension (Manifest V3) built for **Outlook on the Web** (`outlook.office.com`, `outlook.office365.com`, `outlook.live.com`, `outlook.cloud.microsoft`). It delivers **4-color inbox classification**, **silent below-the-fold pre-scanning**, **`Alt+G` keyboard-triggered reply drafting & polishing**, **chronological multi-turn thread disambiguation**, **independent Chinese & English templates**, and **direct-at-caret rich-text HTML injection**.

Supports **Google Gemini API**, **DeepSeek Official API**, and any **OpenAI-compatible API** (including proxies and local servers such as Ollama / vLLM).

---

## Key Features

1. **4-Color Inbox Badges & VIP Contact Highlighting (with Multi-Badge Stacking)**
   - 🔴 **Urgent (`⚡ 紧急重要`)**: Deadlines, approvals, incidents, or time-sensitive academic/administrative emails.
   - 🟡 **To-Do (`📌 待办`)**: Routine tasks requiring replies, form submissions, meetings, or follow-ups.
   - 🟣 **VIP Contacts (`★ <Name>`)**: Senders or mentions matching your custom VIP list; stacks seamlessly with Urgent/To-Do badges when both apply.
   - 🟢 **Orders & Invoices (`🧾 购物发票`)**: Shopping receipts, shipping updates, e-invoices, and billing notices.
2. **High-Speed Scanning & Below-the-Fold Pre-Scanning**
   - **0ms Local Rule Engine**: Instantly tags VIPs and skips LLM calls for clear shopping receipts or OTP verification codes.
   - **Concurrent Micro-Batches & Fast Model Routing**: 180ms debounce, 6-item first batch, 3x concurrent 12-item batches, compact index-based JSON schema, and automatic routing from heavy/reasoning models to fast lightweight models for list scanning.
   - **600-Item Persistent Cache & Silent Pre-Scan**: Silently harvests up to 60 items below the fold after initial load and immediately restores your scroll position (aborts instantly on user scroll/click/keypress), so badges appear instantaneously as you scroll down.
3. **Chronological Thread Reconstruction & Recipient Disambiguation**
   - Reads real **To / Cc** recipient chips from the compose form and detects your own identity to avoid mistaking your own past replies for incoming messages.
   - Handles top-posted chains, `>` bottom-posted replies, and both newest-first / oldest-first reading-pane layouts, sorting turns chronologically and isolating the latest incoming message to answer.
4. **Independent Bilingual Templates & Direct-at-Caret Rich-Text Injection**
   - Automatically detects Chinese or English from the latest target email (with a quick `[Auto / 中文 / English]` toggle inside the `Alt+G` floating palette).
   - Separate tone, salutation, body template, sign-off, font stack, font size, and line height settings for Chinese and English; automatically avoids duplicating sign-offs when an Outlook signature block (`#Signature` / `-----------`) is already present.
   - Press **`Alt+G`** anywhere inside the compose body (bypassing Outlook Web's right-click menu hijacking) to insert or polish content **directly at the current cursor or selection position** using Outlook-safe flat `<div>` blocks.

---

## Installation & Setup

1. Clone or download this repository.
2. Open Chrome and navigate to `chrome://extensions/`, then enable **Developer mode** (top-right).
3. Click **Load unpacked** and select the `outlook-gemini-assistant` folder.
4. Click the extension icon in the Chrome toolbar:
   - **Model & API**: Choose Gemini, DeepSeek, or OpenAI-compatible API, enter your own API Key, click **Test Connection**, and save.
   - **List Scanning**: Configure VIP contacts, category toggles, invoice keywords, and below-the-fold pre-scan options.
   - **Reply & Formatting**: Optionally enter your name/email for thread disambiguation, and customize Chinese and English templates & typography independently.

---

## Project Structure

```text
outlook-gemini-assistant/
├── manifest.json          # MV3 manifest (permissions, commands, content_scripts)
├── thread-parser.js       # Multi-turn chain parser, timestamp sorting & recipient detection
├── llm-utils.js           # Multi-provider adapters, 0ms local rules & bilingual prompts
├── background.js          # Service Worker (shortcut commands, API proxy & model fallback)
├── formatter.js           # Rich-text normalization, caret bookmarks & safe HTML injection
├── content.js             # List observer, concurrent scanner, pre-scanner, Alt+G palette & Toast
├── styles.css             # 4-color badges, tooltip & floating palette styles (light/dark mode)
├── popup.html / popup.js  # Extension configuration popup
├── icons/                 # Extension icons (16 / 48 / 128 px)
└── tests/
    ├── extension.test.mjs # Zero-dependency Node.js unit test suite
    └── outlook-mock.html  # Local Outlook DOM mock for interactive testing
```

## Running Tests

Requires Node.js 18+ (zero external dependencies):

```bash
node --check thread-parser.js llm-utils.js background.js formatter.js content.js popup.js
node --test tests/extension.test.mjs
```

## Privacy & Security

- This extension runs 100% locally in your browser with zero telemetry or external tracking.
- Your API keys are stored only in `chrome.storage.local` and are sent directly from `background.js` to your configured LLM API endpoint only when you trigger scanning, reply generation, or draft polishing.
