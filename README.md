繁體中文 | [English](README.en.md)

# 破音字標注 Poyinzi

專為教育工作者設計的 Google Docs™ 擴充功能，一鍵套用注音字型並智慧校正破音字讀音。

- **官方網站**：<https://toobuzy.dev/Poyinzi/>
- **Google Workspace Marketplace**：[前往安裝 破音字標注 Poyinzi](https://workspace.google.com/marketplace/app/%E7%A0%B4%E9%9F%B3%E5%AD%97%E6%A8%99%E6%B3%A8_poyinzi/619911617707)
- **隱私權政策**：[privacy.html](privacy.html)（線上版：<https://toobuzy.dev/Poyinzi/privacy.html>）

![破音字標注 Poyinzi 預覽](images/banner.jpg)

## 專案簡介

本儲存庫為 **破音字標注 Poyinzi** 的官方網站（GitHub Pages）。Poyinzi 是一款專為繁體中文教材製作與教育工作者打造的 Google Docs™ 擴充功能，旨在解決 Google 文件™中無法直接套用注音字型並校正破音字讀音的問題。

## 主要功能

- **一鍵套用三種注音字型**：快速套用 `Bpmf Zihi Kai Std`（字嗨注音標楷）、`Bpmf Huninn`（粉圓）與 `Bpmf Iansui`（芫荽），並保留原本的字體大小。
- **智慧掃描破音字與詞庫推薦**：支援反白範圍或掃描全文，自動偵測常用（668 字）與全部破音字，並以內建詞庫推薦預設讀音，免手動輸入 IVS 變體碼。
- **雙語即時校正與批次套用**：支援繁體中文／英文介面、鍵盤快捷操作與字型預覽，可一鍵批次套用並保留粗體、顏色與底色格式。
- **預設本地運算＋選用 Gemini AI 判讀**：核心掃描與詞庫比對完全在 Google Apps Script 內完成，不外傳文件內容；亦可選用自備 Gemini API Key 進行上下文判讀（預設關閉，詳見[隱私權政策](privacy.html)）。

## 安裝與使用方式

### 安裝步驟
1. 前往 [Google Workspace Marketplace 頁面](https://workspace.google.com/marketplace/app/%E7%A0%B4%E9%9F%B3%E5%AD%97%E6%A8%99%E6%B3%A8_poyinzi/619911617707)。
2. 點擊「安裝」並選擇您的 Google 帳號完成授權。
3. 開啟任一份 Google 文件™，於上方「擴充功能 (Extensions)」選單即可找到「破音字標注 Poyinzi」。

### 使用流程
1. **套用注音字型**：反白文字後，點擊 `擴充功能 → 破音字標注 Poyinzi → 一鍵套用注音字型`。
2. **開啟側邊欄**：點擊 `擴充功能 → 破音字標注 Poyinzi → 開啟破音字校正側邊欄`。
3. **校正破音字**：反白文字或直接點擊側邊欄的「讀取」（掃描全文），確認各處讀音（可搭配常用字篩選、鍵盤快捷鍵或選用 AI 判讀）後點擊「一鍵套用」。

### 常見問題（找不到外掛？）
- **為什麼在 Chrome 擴充功能裡找不到破音字標注 Poyinzi？**  
  本工具是 **Google 文件™（Google Docs™）專屬外掛**，不是 Chrome 瀏覽器擴充功能，因此不會出現在 Chrome 網址列右側的擴充功能列或擴充功能清單中。
- **安裝完成後要從哪裡開啟？**  
  請先**重新整理**已開啟的 Google 文件™分頁，再從文件上方選單點擊 **擴充功能（Extensions）→ 破音字標注 Poyinzi**。
- **我已經用個人帳號安裝了，為什麼還是看不到？**  
  若瀏覽器同時登入多個 Google 帳號，請確認開啟文件的帳號與安裝外掛的帳號一致；若使用學校或公司帳號，外掛可能受 Google Workspace 管理員政策限制。

## 儲存庫結構

```text
.
├── index.html          # 官方網站主頁（繁體中文 / 英文切換）
├── privacy.html        # 隱私權政策頁面
├── README.md           # 繁體中文說明文件
├── README.en.md        # 英文說明文件
└── images/             # 網站 Logo、橫幅與使用步驟截圖（含響應式 WebP / JPEG）
    ├── logo-mark.png
    ├── logo.jpg
    ├── 1-overview.png
    ├── 2-step1-font-960/1920.{jpg,webp}
    ├── 3-step2-sidebar-960/1920.{jpg,webp}
    ├── 4-step3-heteronym-960/1920.{jpg,webp}
    └── banner.jpg
```

## 支援與回饋

如果您有任何問題、建議或回報，歡迎透過以下方式聯絡：

- **支援表單**：[Google 表單](https://forms.gle/PdeWb9z8v6pLjBLv7)
- **聯絡信箱**：[brianhung0975@gmail.com](mailto:brianhung0975@gmail.com)

## 授權與聲明

© 2026 破音字標注 Poyinzi. 版權所有。

Google Docs™ is a trademark of Google LLC. 本外掛與 Google LLC 無隸屬或背書關係。
