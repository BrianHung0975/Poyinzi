[繁體中文](README.md) | English

# Poyinzi

Zhuyin Typography, Heteronym Correction & Pure Hanzi Toggle for Google Docs™ (v2.0.0)

- **Official Website**: <https://toobuzy.dev/Poyinzi/>
- **Google Workspace Marketplace**: [Install Poyinzi Free on Marketplace](https://workspace.google.com/marketplace/app/%E7%A0%B4%E9%9F%B3%E5%AD%97%E6%A8%99%E6%B3%A8_poyinzi/619911617707)
- **Privacy Policy**: [privacy.html](privacy.html) (Live: <https://toobuzy.dev/Poyinzi/privacy.html>)

![Poyinzi Banner Preview](images/banner.jpg)

## Project Overview

This repository hosts the official GitHub Pages website for **Poyinzi (破音字標注 Poyinzi)**. Poyinzi is a free Google Docs™ add-on built for educators and Traditional Chinese teaching material creators, combining one-click Bpmf Zhuyin fonts, 4-tier heteronym scanning, zero-reflow Pure Hanzi toggling, a personal dictionary, and optional Taiwan MOE-standard Gemini AI context disambiguation.

## Key Features

- **One-Click Bpmf Zhuyin Fonts**: Apply `Bpmf Zihi Kai Std` (Kai), `Bpmf Huninn` (Huninn), or `Bpmf Iansui` (Iansui) to a selection—or automatically to the full document when nothing is selected—while preserving original font sizes.
- **Zhuyin / Pure Hanzi Toggle & Per-Char Hide**: Uses the `U+E01E0` (`.ss00`) variation selector built into Bpmf fonts to hide Zhuyin without swapping fonts or shifting lines (quick Pure Kai / Pure Huninn / Pure Iansui actions are available on both the welcome screen and Docs menu). Click **Bpmf** or reapply a font to restore Zhuyin. Every heteronym card also includes a **Pure Hanzi** option for selective quiz items.
- **4-Tier Heteronym Scan Scopes & Local Phrase Hints**:
  - **Disputed (163 chars)**: Disputed characters from the 2024 Taiwan MOE survey report
  - **MOE 101 (578 chars)**: Characters from the 2012 MOE Heteronym Draft
  - **Common (668 chars, default)**: Core everyday heteronyms
  - **All (3,235 chars)**: Complete database, including **531 characters** with built-in local phrase-matching suggestions
- **Two-Way Locate & Format-Preserving Batch Apply**: Click any sidebar card to highlight that exact character in Google Docs, or click the toolbar crosshair to scroll to the card matching your cursor or selection. Batch edits apply back-to-front while keeping bold, text color, and highlight formatting intact.
- **Personal Dictionary & Two Hide Modes**:
  - Click `+` on any card to save or remove default readings, with instant Undo in the status bar
  - Dedicated manager supporting Hanzi and toneless Zhuyin search, 4–8 column zoom, and multi-select or mouse drag-select deletion
  - JSON export/import (anonymous ID filename) with a visual diff preview (add / change / same / overwrite-remove) and Merge or Overwrite choices
  - Two hide modes: **Dashed Line** (inline) or **Capsule** (top or bottom)
- **9 Custom Shortcuts & Compact Home Mode**: Record bindings for Up, Down, Left, Right, Confirm, Load/Apply, AI, Add Dict, and Show Hidden (works with Chinese and English IMEs), plus `1–9` digit quick-select. Enable compact mode in Settings to hide the bottom links bar and tuck Bpmf/Pure/Locate/Settings beside the Apply button.
- **Local-First Privacy + Optional BYOK Gemini AI**: Core scanning and phrase matching run inside your Google Apps Script environment with zero developer servers and only two minimal scopes (`documents.currentonly` and `script.container.ui`). Optional Gemini AI (`gemini-3.5-flash-lite`) is disabled by default; when enabled with your own API key and consent, it sends full paragraphs with neighbor context (up to 40 targets / 2,200 chars per batch) directly from your browser using Taiwan MOE dictionary standards while skipping dictionary and manually set items (see [Privacy Policy](privacy.html)).

## Screenshots

![Poyinzi Brand Overview and 1-Click Zhuyin Typography](images/showcase/en/01-hero-zhuyin.webp)

| Pure Hanzi Toggle (Kai-ti, Huninn & Iansui) | Smart Heteronym Detection |
| :---: | :---: |
| ![Pure Hanzi Toggle with Kai-ti, Huninn and Iansui](images/showcase/en/02-pure-hanzi.webp) | ![Smart Heteronym Detection in Context](images/showcase/en/03-heteronym-scan.webp) |

| 1-Click Reading Selection & Update | Personal Dictionary, Preferences & More |
| :---: | :---: |
| ![Pick Readings and Update Instantly](images/showcase/en/04-reading-select.webp) | ![Personal Dictionary and Font or Scan Preferences](images/showcase/en/05-personal-dict.webp) |

## Installation & Usage

### Installation
1. Open the [Google Workspace Marketplace listing](https://workspace.google.com/marketplace/app/%E7%A0%B4%E9%9F%B3%E5%AD%97%E6%A8%99%E6%B3%A8_poyinzi/619911617707).
2. Click **Install** and authorize with your Google account.
3. Open any Google Docs™ document and find **破音字標注 Poyinzi** under **Extensions**.

### How to Use
1. **Apply a Zhuyin Font (Selection or Full Doc)**: Pick Kai, Huninn, or Iansui from the sidebar welcome screen or `Extensions → 破音字標注 Poyinzi → Apply Zhuyin Font`. You can also run `Convert to Pure Hanzi (No Zhuyin)`.
2. **Scan Heteronyms**: Open the sidebar, highlight text or click **Load** to scan the full document, and switch between the 4 scan scopes in Settings.
3. **Review, Batch Apply & Toggle Pure**: Click cards to locate in the doc, save frequent items with `+`, use shortcuts or optional Gemini AI, and click **Apply All**. Use **Pure** to hide Zhuyin and **Bpmf** to restore it anytime.

### FAQ (Can't Find the Add-on?)
- **Why can't I find Poyinzi in Chrome extensions?**  
  Poyinzi is a **Google Docs™ Editor Add-on**, not a Chrome browser extension, so it will not appear in Chrome's extension bar or extensions list.
- **Where do I open it after installing?**  
  **Refresh** any already-open Google Docs™ tab, then open the top menu **Extensions → 破音字標注 Poyinzi**.
- **I installed it on my personal account, why isn't it showing up?**  
  If you are signed into multiple Google accounts in your browser, verify that the active account on the Google Doc matches the account used to install Poyinzi. Note that school or work accounts may also be restricted by Google Workspace IT admin policies.

## Repository Structure

```text
.
├── index.html                  # Official landing page (Logo Hero, native demo playground, interactive cards, SEO)
├── privacy.html                # Privacy Policy page
├── README.md                   # Traditional Chinese README
├── README.en.md                # English README
├── images/                     # Bilingual website & Marketplace showcase screenshots and Logo covers
│   ├── showcase/
│   │   ├── zh-tw/              # Traditional Chinese 5-slide 1280×800 showcase (PNG + WebP)
│   │   └── en/                 # English 5-slide 1280×800 showcase (PNG + WebP)
│   ├── hero-workspace.{png,webp}
│   ├── feature-pure-hanzi-zoom.webp
│   ├── feature-personal-dict.webp
│   ├── feature-settings-ai.webp
│   ├── og-cover.jpg
│   ├── banner.jpg
│   ├── logo-mark.png
│   └── logo.jpg
```

### Regenerating Visual Assets

```bash
cd scripts/render-assets
npm install
npx playwright install chromium
node render.mjs
```

## Support & Feedback

If you have any questions, suggestions, or bug reports, please reach out:

- **Support Form**: [Google Forms](https://forms.gle/PdeWb9z8v6pLjBLv7)
- **Email**: [brianhung0975@gmail.com](mailto:brianhung0975@gmail.com)

## Data Sources & Attribution

Fonts and heteronym data used in this add-on are attributed under their respective upstream licenses:

- **Zhuyin Fonts**: `Bpmf Zihi Kai Std`, `Bpmf Huninn`, and `Bpmf Iansui`, derived from But Ko's (ButTaiwan) [ButTaiwan/bpmfvs](https://github.com/ButTaiwan/bpmfvs) project (**SIL OFL 1.1**). "字嗨" is a registered trademark of ButTaiwan.
- **Heteronym & Phrase Data**: Derived from `phonic_table_Z.txt` and `poyin_db.txt` in [ButTaiwan/bpmfvs](https://github.com/ButTaiwan/bpmfvs) (Copyright 2020 But Ko, licensed under the [Apache License, Version 2.0](https://www.apache.org/licenses/LICENSE-2.0)).
- **Modifications**: Converted into compact JSON for client-side scanning and annotated with scope levels using the Taiwan MOE references below.
- **MOE Reading References**: Taiwan Ministry of Education's 2012 *Dictionary of Heteronyms* draft, 2024 Common Pronunciation Survey Report, and dictionary difference table.

## License & Trademark

© 2026 Poyinzi. All rights reserved.

Google Docs™ and Google Drive™ are trademarks of Google LLC. This add-on is not affiliated with or endorsed by Google LLC.
