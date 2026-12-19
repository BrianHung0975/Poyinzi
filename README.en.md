[繁體中文](README.md) | English

# Poyinzi — Zhuyin & Heteronym Tool

A Google Docs™ add-on designed for educators to apply Bpmf Zhuyin phonetic fonts in one click and intelligently correct Chinese heteronym pronunciations.

- **Official Website**: <https://toobuzy.dev/Poyinzi/>
- **Google Workspace Marketplace**: [Install Poyinzi on Marketplace](https://workspace.google.com/marketplace/app/%E7%A0%B4%E9%9F%B3%E5%AD%97%E6%A8%99%E6%B3%A8_poyinzi/619911617707)
- **Privacy Policy**: [privacy.html](privacy.html) (Live: <https://toobuzy.dev/Poyinzi/privacy.html>)

![Poyinzi Overview Preview](images/banner.jpg)

## Project Overview

This repository hosts the official GitHub Pages website for **Poyinzi (破音字標注 Poyinzi)**. Poyinzi is a Google Docs™ add-on built for educators and Traditional Chinese teaching material creators, solving the challenge of applying Zhuyin phonetic fonts and accurately adjusting heteronym readings inside Google Docs™.

## Key Features

- **Three Bpmf Zhuyin Fonts**: Apply `Bpmf Zihi Kai Std`, `Bpmf Huninn`, or `Bpmf Iansui` in one click while preserving your original font size.
- **Smart Heteronym Detection**: Highlight a single Chinese character to automatically detect all supported Zhuyin pronunciation variants without manually entering IVS codes.
- **WYSIWYG Correction Sidebar**: Preview every pronunciation in your selected font inside the sidebar and apply it while preserving bold, text color, and highlight formatting.
- **100% Local Privacy**: All text scanning and phonetic conversion run locally within your Google Apps Script environment; no document content is collected or sent to external servers.

## Installation & Usage

### Installation
1. Open the [Google Workspace Marketplace listing](https://workspace.google.com/marketplace/app/%E7%A0%B4%E9%9F%B3%E5%AD%97%E6%A8%99%E6%B3%A8_poyinzi/619911617707).
2. Click **Install** and authorize with your Google account.
3. Open any Google Docs™ document and find **破音字標注 Poyinzi** under **Extensions**.

### How to Use
1. **Apply a Zhuyin Font**: Highlight text and select `Extensions → 破音字標注 Poyinzi → 一鍵套用注音字型`.
2. **Open the Sidebar**: Select `Extensions → 破音字標注 Poyinzi → 開啟破音字校正側邊欄`.
3. **Correct Heteronyms**: Highlight a single heteronym character, click **讀取** in the sidebar, and choose the correct pronunciation.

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
├── index.html          # Official landing page (Traditional Chinese / English toggle)
├── privacy.html        # Privacy Policy page
├── README.md           # Traditional Chinese README
├── README.en.md        # English README
└── images/             # Logo, banner, and step-by-step screenshots (with responsive WebP / JPEG variants)
    ├── logo-mark.png
    ├── logo-transparent.png
    ├── logo.jpg
    ├── 1-overview.png
    ├── 2-step1-font*
    ├── 3-step2-sidebar*
    ├── 4-step3-heteronym*
    └── banner*
```

## Support & Feedback

If you have any questions, suggestions, or bug reports, please reach out:

- **Support Form**: [Google Forms](https://forms.gle/PdeWb9z8v6pLjBLv7)
- **Email**: [brianhung0975@gmail.com](mailto:brianhung0975@gmail.com)

## License & Trademark

© 2026 Poyinzi. All rights reserved.

Google Docs™ is a trademark of Google LLC. This add-on is not affiliated with or endorsed by Google LLC.
