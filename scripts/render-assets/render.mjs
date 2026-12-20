import http from 'node:http';
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';
import { execFileSync } from 'node:child_process';
import { chromium } from 'playwright';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const SITE_ROOT = path.resolve(__dirname, '../..');
const CODE_ROOT = path.resolve(SITE_ROOT, '../PoyinziCode');
const IMAGES_DIR = path.join(SITE_ROOT, 'images');
const TMP_DIR = path.join(__dirname, 'tmp');

fs.mkdirSync(IMAGES_DIR, { recursive: true });
fs.mkdirSync(TMP_DIR, { recursive: true });

// 6 paragraphs provided by the user (IVS selectors stripped so demo/playground start uncorrected)
const DOC_PARAGRAPHS = [
  '昨天去銀行辦完事，覺得很累，卻還得重新調整行程。走在人行道上，我聽著音樂、數著零錢，發現有間餐廳便宜又方便。坐下來吃飽後，原本想還書並找間教室自習，但真的太睏，只好先回家睡覺。難得一覺醒來，精神好多了，快樂得忘了長途出差的煩惱。',
  '清早，我一覺醒來，覺得精神好多了。昨晚差點忘了把書歸還給學校圖書館，還好出門前看見書包背後的便條紙，才趕緊背起背包往外走。',
  '經過街角銀行時，遇見一位愛彈琴的行家，他正朝著朝陽哼著快樂的音樂，神情格外從容。我和他打聲招呼，順便到對面市場買些便宜的水果，老闆手腳俐落，不但幫我把重量重新秤過，還挑了幾顆果皮乾淨、外表漂亮的蓮霧。',
  '回到教室，校長正在講臺上勉勵大家要好好成長，別因為功課繁重就感到著急，也別在細節上馬虎。同學們聽得聚精會神，我也連忙打開筆記本，把重點記載下來，避免日後重複犯錯，省得臨時抱佛腳。',
  '中午大家一起盛飯吃，順便商量下午該如何處理社團帳目。這批物資數量不少，為了方便搬運，我們決定分批載運，免得推車承載過重而翻倒，到時候還得花時間收拾。',
  '傍晚放學前，老師要我們在走廊花圃種下幾種花草，期待春天盛開。走在回家的路上，我反省自己過去總是太容易分心，今後非得更加專注，才對得起這段充實的學習時光。'
];

function buildPlaygroundSidebarHtml() {
  const sidebarRaw = fs.readFileSync(path.join(CODE_ROOT, 'Sidebar.html'), 'utf8');
  const poyinDataRaw = fs.readFileSync(path.join(CODE_ROOT, 'PoyinData.html'), 'utf8');

  const shim = `<script>
(function () {
  function callParent(method, args) {
    return new Promise(function (resolve, reject) {
      if (window.parent && typeof window.parent.__POYINZI_MOCK__ === 'object' && typeof window.parent.__POYINZI_MOCK__[method] === 'function') {
        try {
          var result = window.parent.__POYINZI_MOCK__[method].apply(window.parent.__POYINZI_MOCK__, args);
          Promise.resolve(result).then(resolve, reject);
        } catch (err) {
          reject(err);
        }
      } else {
        resolve({});
      }
    });
  }

  function makeRunner(successCb, failureCb) {
    var api = {
      withSuccessHandler: function (cb) { return makeRunner(cb, failureCb); },
      withFailureHandler: function (cb) { return makeRunner(successCb, cb); }
    };
    var methods = [
      'getGeminiSettings',
      'saveUserLocale',
      'saveUserPreferences',
      'saveGeminiSettings',
      'clearGeminiSettings',
      'savePersonalDict',
      'applyFontByName',
      'convertToPlainHanzi',
      'scanDocumentText',
      'focusCharacter',
      'getSelectionAnchor',
      'applyBatchPhonetics'
    ];
    methods.forEach(function (name) {
      api[name] = function () {
        var args = Array.prototype.slice.call(arguments);
        callParent(name, args).then(function (res) {
          if (typeof successCb === 'function') successCb(res);
        }, function (err) {
          if (typeof failureCb === 'function') failureCb(err);
        });
        return api;
      };
    });
    return api;
  }

  window.google = { script: { run: makeRunner(null, null) } };

  window.addEventListener('message', function (ev) {
    if (!ev || !ev.data || ev.data.type !== 'poyinzi-set-lang') return;
    if (typeof window.onLanguageChange === 'function') {
      window.onLanguageChange(ev.data.lang === 'en' ? 'en' : 'zh-TW');
    }
  });
})();
</script>`;

  let html = sidebarRaw
    .replace("<?!= HtmlService.createHtmlOutputFromFile('PoyinData').getContent(); ?>", poyinDataRaw)
    .replace("'<?= initialLocale ?>'", "'zh-TW'");

  html = html.replace('</head>', shim + '\n</head>');
  return html;
}

function buildPlaygroundHtml() {
  const paragraphsJson = JSON.stringify(DOC_PARAGRAPHS);

  return `<!DOCTYPE html>
<html lang="zh-TW">
<head>
  <meta charset="UTF-8">
  <meta name="viewport" content="width=device-width, initial-scale=1.0">
  <title>Poyinzi Playground</title>
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Bpmf+Zihi+Kai+Std&family=Bpmf+Huninn&family=Bpmf+Iansui&family=Noto+Sans+TC:wght@400;500;600;700&display=swap" rel="stylesheet">
  <style>
    * { box-sizing: border-box; }
    html, body {
      margin: 0;
      padding: 0;
      width: 100%;
      height: 100%;
      overflow: hidden;
      font-family: "Segoe UI", Roboto, "Noto Sans TC", -apple-system, BlinkMacSystemFont, sans-serif;
      background: #F0F4F9;
      color: #1F1F1F;
    }
    .app-shell {
      display: flex;
      width: 100%;
      height: 100%;
      overflow: hidden;
    }
    /* Left Docs Shell (matches screenshots 1-4: single toolbar + rulers + page) */
    .docs-col {
      flex: 1;
      min-width: 0;
      display: flex;
      flex-direction: column;
      background: #F0F4F9;
      position: relative;
      overflow: hidden;
    }
    .docs-toolbar {
      height: 40px;
      margin: 8px 10px 6px;
      padding: 0 12px;
      background: #EDF2FA;
      border-radius: 999px;
      display: flex;
      align-items: center;
      gap: 4px;
      font-size: 13px;
      color: #444746;
      flex-shrink: 0;
      overflow: hidden;
      white-space: nowrap;
    }
    .tb-icon {
      width: 28px;
      height: 28px;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      border-radius: 4px;
      color: #444746;
      flex-shrink: 0;
    }
    .tb-icon svg {
      width: 16px;
      height: 16px;
      display: block;
    }
    .tb-sep {
      width: 1px;
      height: 18px;
      background: #C7C7C7;
      margin: 0 4px;
      flex-shrink: 0;
    }
    .tb-dd {
      display: inline-flex;
      align-items: center;
      gap: 4px;
      height: 26px;
      padding: 0 6px;
      font-size: 12.5px;
      font-weight: 500;
      color: #1F1F1F;
      border-radius: 4px;
      flex-shrink: 0;
    }
    .tb-dd-font {
      max-width: 82px;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      display: inline-block;
    }
    .tb-size-group {
      display: inline-flex;
      align-items: center;
      gap: 2px;
      flex-shrink: 0;
    }
    .tb-size-box {
      min-width: 28px;
      height: 22px;
      border: 1px solid #747775;
      border-radius: 4px;
      background: #FFFFFF;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      font-size: 12px;
      font-weight: 500;
      color: #1F1F1F;
    }
    .tb-text-btn {
      min-width: 24px;
      height: 26px;
      padding: 0 4px;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      font-size: 13.5px;
      color: #1F1F1F;
      flex-shrink: 0;
    }
    .tb-color-a {
      display: inline-flex;
      flex-direction: column;
      align-items: center;
      line-height: 1;
      font-weight: 600;
      font-size: 13px;
    }
    .tb-color-a::after {
      content: "";
      width: 14px;
      height: 3px;
      background: #000000;
      margin-top: 1px;
    }
    .tb-transform {
      display: inline-flex;
      align-items: center;
      gap: 4px;
      padding: 0 6px;
      font-size: 12.5px;
      color: #444746;
      flex-shrink: 0;
    }
    .tb-right {
      margin-left: auto;
      display: inline-flex;
      align-items: center;
      gap: 4px;
      flex-shrink: 0;
    }
    /* Ruler top */
    .ruler-row {
      height: 18px;
      display: flex;
      align-items: stretch;
      border-bottom: 1px solid #E1E3E6;
      background: #F8FAFD;
      flex-shrink: 0;
    }
    .ruler-corner {
      width: 20px;
      flex-shrink: 0;
      border-right: 1px solid #E1E3E6;
      background: #F8FAFD;
    }
    .ruler-top-track {
      flex: 1;
      position: relative;
      display: flex;
      justify-content: center;
      overflow: hidden;
    }
    .ruler-top-inner {
      width: 100%;
      max-width: 780px;
      height: 100%;
      background: linear-gradient(90deg, #E8EAED 0 88px, #FFFFFF 88px calc(100% - 88px), #E8EAED calc(100% - 88px) 100%);
      position: relative;
      font-size: 9px;
      color: #5F6368;
      display: flex;
      align-items: center;
      justify-content: space-between;
      padding: 0 6px;
    }
    .ruler-ticks {
      position: absolute;
      inset: 0;
      background-image: repeating-linear-gradient(
        90deg,
        rgba(95, 99, 104, 0.35) 0,
        rgba(95, 99, 104, 0.35) 1px,
        transparent 1px,
        transparent 11px
      );
      background-size: 100% 6px;
      background-position: bottom;
      background-repeat: no-repeat;
      pointer-events: none;
    }
    .ruler-marker-left {
      position: absolute;
      left: 82px;
      top: 1px;
      width: 0;
      height: 0;
      border-left: 5px solid transparent;
      border-right: 5px solid transparent;
      border-top: 7px solid #1A73E8;
    }
    .ruler-marker-right {
      position: absolute;
      right: 82px;
      bottom: 1px;
      width: 0;
      height: 0;
      border-left: 5px solid transparent;
      border-right: 5px solid transparent;
      border-bottom: 7px solid #1A73E8;
    }
    .ruler-num {
      position: relative;
      z-index: 2;
      font-variant-numeric: tabular-nums;
      background: rgba(255, 255, 255, 0.72);
      padding: 0 2px;
    }
    /* Canvas area with left vertical ruler */
    .canvas-row {
      flex: 1;
      min-height: 0;
      display: flex;
      overflow: hidden;
      position: relative;
    }
    .ruler-left {
      width: 20px;
      flex-shrink: 0;
      background: #F8FAFD;
      border-right: 1px solid #E1E3E6;
      display: flex;
      flex-direction: column;
      align-items: center;
      justify-content: space-between;
      padding: 20px 0 36px;
      font-size: 9px;
      color: #5F6368;
      position: relative;
    }
    .outline-btn {
      position: absolute;
      left: 28px;
      top: 14px;
      width: 30px;
      height: 30px;
      border-radius: 50%;
      background: #E8EEF5;
      display: flex;
      align-items: center;
      justify-content: center;
      color: #444746;
      z-index: 5;
      pointer-events: none;
    }
    .canvas-scroll {
      flex: 1;
      min-width: 0;
      overflow-y: auto;
      padding: 0 24px 28px;
      display: flex;
      justify-content: center;
      align-items: flex-start;
      background: #F0F4F9;
    }
    .canvas-scroll::-webkit-scrollbar { width: 10px; }
    .canvas-scroll::-webkit-scrollbar-thumb {
      background: #C1C6CC;
      border-radius: 999px;
      border: 2px solid #F0F4F9;
    }
    .doc-page {
      width: 100%;
      max-width: 780px;
      min-height: 820px;
      background: #FFFFFF;
      border: 1px solid #E0E3E7;
      border-top: none;
      box-shadow: 0 1px 4px rgba(19, 43, 76, 0.06);
      padding: 18px 82px 48px;
    }
    .doc-para {
      font-family: 'Bpmf Iansui', 'Noto Sans TC', serif;
      font-size: 19px;
      line-height: 1.9;
      letter-spacing: 0.02em;
      margin: 0 0 16px;
      color: #000000;
      word-break: break-word;
    }
    .doc-para:last-child {
      margin-bottom: 0;
    }
    /* Match screenshot 4 gray selection highlight */
    .doc-char-hl {
      background: #C2C7CE;
      color: #000000;
      border-radius: 2px;
      padding: 0 1px;
    }
    .doc-char-updated {
      background: #E6F4EA;
      color: #0D5C2B;
      border-radius: 2px;
      box-shadow: inset 0 -2px 0 #34A853;
    }
    /* Right Sidebar dock (matches screenshots 1-4) */
    .sidebar-dock {
      width: 300px;
      flex-shrink: 0;
      background: #FFFFFF;
      border-left: 1px solid #E0E3E7;
      display: flex;
      flex-direction: column;
      overflow: hidden;
    }
    .sidebar-chrome-header {
      height: 52px;
      padding: 0 16px;
      display: flex;
      align-items: center;
      justify-content: space-between;
      background: #FFFFFF;
      flex-shrink: 0;
    }
    .sidebar-title {
      font-size: 17px;
      font-weight: 500;
      color: #1F1F1F;
    }
    .sidebar-close {
      color: #444746;
      font-size: 22px;
      line-height: 1;
      font-weight: 400;
      user-select: none;
    }
    #sidebar-frame {
      flex: 1;
      width: 100%;
      border: 0;
      background: #FFFFFF;
    }
    /* Fake cursor & caption for demo recording */
    #demo-cursor {
      position: fixed;
      width: 22px;
      height: 22px;
      pointer-events: none;
      z-index: 99999;
      transform: translate(-4px, -2px);
      transition: left 0.4s cubic-bezier(0.22, 1, 0.36, 1), top 0.4s cubic-bezier(0.22, 1, 0.36, 1), transform 0.12s ease;
      display: none;
      filter: drop-shadow(0 2px 4px rgba(0, 0, 0, 0.35));
    }
    #demo-cursor.clicking {
      transform: translate(-4px, -2px) scale(0.84);
    }
    #demo-caption {
      position: fixed;
      left: 34px;
      bottom: 20px;
      background: rgba(19, 43, 76, 0.93);
      color: #FFFFFF;
      font-size: 14.5px;
      font-weight: 600;
      padding: 9px 16px;
      border-radius: 10px;
      box-shadow: 0 8px 24px rgba(19, 43, 76, 0.28);
      border-left: 4px solid #F59B00;
      z-index: 99990;
      display: none;
      max-width: 680px;
      letter-spacing: 0.02em;
    }
    @media (max-width: 820px) {
      .ruler-left, .outline-btn, .tb-hide-sm { display: none; }
      .doc-page { padding: 16px 22px 32px; }
      .sidebar-dock { width: 280px; }
    }
    @media (max-width: 640px) {
      .app-shell { flex-direction: column; overflow-y: auto; }
      .docs-col { min-height: 290px; max-height: 46%; }
      .sidebar-dock { width: 100%; height: 54%; border-left: none; border-top: 1px solid #DADCE0; }
    }
  </style>
</head>
<body>
  <div class="app-shell">
    <div class="docs-col">
      <div class="docs-toolbar" aria-hidden="true">
        <span class="tb-icon">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><circle cx="11" cy="11" r="7"/><line x1="20" y1="20" x2="16.2" y2="16.2"/></svg>
        </span>
        <span class="tb-icon">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M9 14L4 9l5-5"/><path d="M20 20v-7a4 4 0 0 0-4-4H4"/></svg>
        </span>
        <span class="tb-icon">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M15 14l5-5-5-5"/><path d="M4 20v-7a4 4 0 0 1 4-4h12"/></svg>
        </span>
        <span class="tb-icon tb-hide-sm">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><polyline points="6 9 6 2 18 2 18 9"/><path d="M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2"/><rect x="6" y="14" width="12" height="8"/></svg>
        </span>
        <span class="tb-icon tb-hide-sm">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M19 11l-8-8-8.6 8.6a2 2 0 0 0 0 2.8l5.2 5.2c.8.8 2 .8 2.8 0L19 11z"/></svg>
        </span>
        <span class="tb-dd tb-hide-sm">Fit <span style="font-size:9px">▾</span></span>
        <span class="tb-sep tb-hide-sm"></span>
        <span class="tb-dd tb-hide-sm">Normal text <span style="font-size:9px">▾</span></span>
        <span class="tb-sep tb-hide-sm"></span>
        <span class="tb-dd"><span class="tb-dd-font" id="tb-font-name">Bpmf Iansui</span> <span style="font-size:9px">▾</span></span>
        <span class="tb-sep"></span>
        <span class="tb-size-group">
          <span class="tb-text-btn">−</span>
          <span class="tb-size-box">14</span>
          <span class="tb-text-btn">+</span>
        </span>
        <span class="tb-sep"></span>
        <span class="tb-text-btn"><strong>B</strong></span>
        <span class="tb-text-btn"><em>I</em></span>
        <span class="tb-text-btn"><u>U</u></span>
        <span class="tb-text-btn"><span class="tb-color-a">A</span></span>
        <span class="tb-icon tb-hide-sm">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M12 20h9"/><path d="M16.5 3.5a2.1 2.1 0 0 1 3 3L7 19l-4 1 1-4L16.5 3.5z"/></svg>
        </span>
        <span class="tb-sep tb-hide-sm"></span>
        <span class="tb-transform tb-hide-sm">
          <svg viewBox="0 0 24 24" width="14" height="14" fill="none" stroke="currentColor" stroke-width="2"><path d="M21 12a9 9 0 1 1-3-6.7L21 8"/><polyline points="21 3 21 8 16 8"/></svg>
          Transform
        </span>
        <span class="tb-right tb-hide-sm">
          <span class="tb-icon">
            <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="M17 3a2.8 2.8 0 1 1 4 4L7.5 20.5 2 22l1.5-5.5L17 3z"/></svg>
          </span>
          <span style="font-size:10px;color:#444746">▾</span>
        </span>
      </div>

      <div class="ruler-row" aria-hidden="true">
        <div class="ruler-corner"></div>
        <div class="ruler-top-track">
          <div class="ruler-top-inner">
            <div class="ruler-ticks"></div>
            <div class="ruler-marker-left"></div>
            <div class="ruler-marker-right"></div>
            <span class="ruler-num">1</span>
            <span class="ruler-num">1</span>
            <span class="ruler-num">2</span>
            <span class="ruler-num">3</span>
            <span class="ruler-num">4</span>
            <span class="ruler-num">5</span>
            <span class="ruler-num">6</span>
            <span class="ruler-num">7</span>
          </div>
        </div>
      </div>

      <div class="canvas-row">
        <div class="ruler-left" aria-hidden="true">
          <span>1</span><span>2</span><span>3</span><span>4</span><span>5</span><span>6</span>
        </div>
        <div class="outline-btn" aria-hidden="true">
          <svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2">
            <line x1="8" y1="7" x2="20" y2="7"/><line x1="8" y1="12" x2="20" y2="12"/><line x1="8" y1="17" x2="20" y2="17"/>
            <circle cx="4.5" cy="7" r="1" fill="currentColor"/><circle cx="4.5" cy="12" r="1" fill="currentColor"/><circle cx="4.5" cy="17" r="1" fill="currentColor"/>
          </svg>
        </div>
        <div class="canvas-scroll" id="canvas-scroll">
          <article class="doc-page" id="doc-page">
            <div id="doc-body"></div>
          </article>
        </div>
      </div>
    </div>

    <aside class="sidebar-dock">
      <div class="sidebar-chrome-header">
        <span class="sidebar-title">Poyinzi</span>
        <span class="sidebar-close" aria-hidden="true">×</span>
      </div>
      <iframe id="sidebar-frame" src="about:blank" title="Poyinzi Sidebar"></iframe>
    </aside>
  </div>

  <div id="demo-cursor">
    <svg viewBox="0 0 24 24" width="22" height="22">
      <path d="M4 2 L4 20 L8.8 15.6 L12.2 22 L15 20.6 L11.6 14.3 L18 14.3 Z" fill="#132B4C" stroke="#FFFFFF" stroke-width="1.6" stroke-linejoin="round"/>
    </svg>
  </div>
  <div id="demo-caption"></div>

  <script>
    const PLAIN_IVS = String.fromCodePoint(0xE01E0);
    const BASE_PARAGRAPHS = ${paragraphsJson};
    const ALLOWED_FONTS = ['Bpmf Zihi Kai Std', 'Bpmf Huninn', 'Bpmf Iansui'];
    const urlParams = new URLSearchParams(window.location.search);
    const initLocale = urlParams.get('lang') === 'en' ? 'en' : 'zh-TW';

    const state = {
      fontFamily: 'Bpmf Iansui',
      isBpmf: true,
      isPlainMode: false,
      paragraphs: BASE_PARAGRAPHS.slice(),
      highlight: null,
      updatedKeys: new Set(),
      settings: {
        apiKey: '',
        consented: false,
        defaultFont: 'Bpmf Iansui',
        autoAi: false,
        coreOnly: true,
        scanScope: 'core',
        hideFooter: true,
        hideMode: 'inline',
        capsulePos: 'bottom',
        dictCols: 6,
        personalDict: {},
        exportUserId: 'demo01',
        locale: initLocale,
        shortcuts: {
          moveUp: 'ArrowUp',
          moveDown: 'ArrowDown',
          moveLeft: 'ArrowLeft',
          moveRight: 'ArrowRight',
          confirm: 'Space',
          readOrApply: 'Shift+Enter',
          aiDetect: '',
          addToDict: 'Shift+Equal',
          toggleHidden: 'Shift+H',
          quickDigits: true
        }
      },
      anchor: { hasAnchor: false, mode: 'none', ranges: [] }
    };

    function escapeHtml(s) {
      return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
    }

    function renderDoc() {
      const body = document.getElementById('doc-body');
      const fontCss = state.isBpmf
        ? ("'" + state.fontFamily + "', 'Noto Sans TC', serif")
        : "'Noto Sans TC', sans-serif";
      const tbFont = document.getElementById('tb-font-name');
      if (tbFont) {
        tbFont.textContent = state.isBpmf ? state.fontFamily : 'Noto Sans TC';
      }

      body.innerHTML = '';
      state.paragraphs.forEach(function (text, pIdx) {
        const p = document.createElement('p');
        p.className = 'doc-para';
        p.style.fontFamily = fontCss;

        let html = '';
        for (let i = 0; i < text.length; i++) {
          let cluster = text[i];
          let start = i;
          if (i + 1 < text.length) {
            const nextCp = text.codePointAt(i + 1);
            if (nextCp >= 0xE01E0 && nextCp <= 0xE01EF) {
              cluster = text.slice(i, i + 3);
              i += 2;
            }
          }
          const isHl = state.highlight && state.highlight.pIdx === pIdx && state.highlight.offset === start;
          const isUpdated = state.updatedKeys.has(pIdx + ':' + start);
          if (isHl) {
            html += '<span class="doc-char-hl" data-p="' + pIdx + '" data-o="' + start + '">' + escapeHtml(cluster) + '</span>';
          } else if (isUpdated) {
            html += '<span class="doc-char-updated" data-p="' + pIdx + '" data-o="' + start + '">' + escapeHtml(cluster) + '</span>';
          } else {
            html += escapeHtml(cluster);
          }
        }
        p.innerHTML = html;
        body.appendChild(p);
      });
    }

    function stripPlainIvs(text) {
      let out = '';
      for (let i = 0; i < text.length; i++) {
        if (i + 1 < text.length && text.codePointAt(i) === 0xE01E0) {
          i++;
          continue;
        }
        out += text[i];
      }
      return out;
    }

    function convertToPlainText(text) {
      let out = '';
      for (let i = 0; i < text.length; i++) {
        const ch = text[i];
        const code = text.charCodeAt(i);
        const isHanzi = (code >= 0x4E00 && code <= 0x9FFF) || (code >= 0x3400 && code <= 0x4DBF);
        if (!isHanzi) {
          out += ch;
          continue;
        }
        let ivsLen = 0;
        let ivsCode = 0;
        if (i + 2 < text.length) {
          const nextCp = text.codePointAt(i + 1);
          if (nextCp >= 0xE01E0 && nextCp <= 0xE01EF) {
            ivsLen = 2;
            ivsCode = nextCp;
          }
        }
        if (ivsLen === 2 && ivsCode === 0xE01E0) {
          out += text.slice(i, i + 3);
        } else {
          out += ch + PLAIN_IVS;
        }
        if (ivsLen === 2) i += 2;
      }
      return out;
    }

    window.__MOCK_CONTROL__ = {
      setState: function (patch) {
        Object.assign(state, patch);
        renderDoc();
      },
      setDict: function (d) {
        state.settings.personalDict = Object.assign({}, d || {});
      },
      showCaption: function (text) {
        const el = document.getElementById('demo-caption');
        if (!text) { el.style.display = 'none'; return; }
        el.textContent = text;
        el.style.display = 'block';
      },
      moveCursor: function (x, y, clicking) {
        const el = document.getElementById('demo-cursor');
        el.style.display = 'block';
        el.style.left = x + 'px';
        el.style.top = y + 'px';
        el.classList.toggle('clicking', !!clicking);
      },
      hideCursor: function () {
        document.getElementById('demo-cursor').style.display = 'none';
      },
      clearUpdated: function () {
        state.updatedKeys.clear();
        renderDoc();
      }
    };

    window.__POYINZI_MOCK__ = {
      getGeminiSettings: function () {
        return JSON.parse(JSON.stringify(state.settings));
      },
      saveUserLocale: function (locale) {
        state.settings.locale = locale;
        return { saved: true, locale: locale };
      },
      saveUserPreferences: function (payload) {
        Object.assign(state.settings, payload || {});
        if (payload && payload.scanScope) {
          state.settings.coreOnly = payload.scanScope !== 'all';
        }
        return Object.assign({ saved: true }, state.settings);
      },
      saveGeminiSettings: function () { return { saved: true }; },
      clearGeminiSettings: function () {
        state.settings.apiKey = '';
        state.settings.consented = false;
        state.settings.autoAi = false;
        return { cleared: true };
      },
      savePersonalDict: function (dictObj) {
        state.settings.personalDict = Object.assign({}, dictObj || {});
        return { saved: true, count: Object.keys(state.settings.personalDict).length };
      },
      applyFontByName: function (fontFamily) {
        if (ALLOWED_FONTS.indexOf(fontFamily) === -1) throw new Error('不支援的字型設定！');
        state.fontFamily = fontFamily;
        state.isBpmf = true;
        state.isPlainMode = false;
        state.paragraphs = state.paragraphs.map(stripPlainIvs);
        renderDoc();
        return '已套用 ' + fontFamily + '（全文）';
      },
      convertToPlainHanzi: function (fallbackFont, forceFont) {
        const target = ALLOWED_FONTS.indexOf(forceFont) !== -1
          ? forceFont
          : (state.isBpmf ? state.fontFamily : (fallbackFont || 'Bpmf Iansui'));
        state.fontFamily = target;
        state.isBpmf = true;
        state.isPlainMode = true;
        state.highlight = null;
        state.updatedKeys.clear();
        let count = 0;
        state.paragraphs = state.paragraphs.map(function (t) {
          const m = t.match(/[\u4e00-\u9fff\u3400-\u4dbf]/g);
          if (m) count += m.length;
          return convertToPlainText(t);
        });
        renderDoc();
        return '已轉換 ' + count + ' 字為純國字（全文）';
      },
      scanDocumentText: function () {
        const segments = state.paragraphs.map(function (text, pIdx) {
          return {
            path: [pIdx, 0],
            startOffset: 0,
            text: text,
            fontFamily: state.isBpmf ? state.fontFamily : '',
            isBpmfFont: state.isBpmf
          };
        });
        return { success: true, scope: 'document', segments: segments };
      },
      focusCharacter: function (payload) {
        const pIdx = payload.path[0];
        state.highlight = { pIdx: pIdx, offset: payload.offset };
        state.anchor = {
          hasAnchor: true,
          mode: 'selection',
          ranges: [{ path: payload.path, startOffset: payload.offset, endOffset: payload.offset }]
        };
        renderDoc();
        const hl = document.querySelector('.doc-char-hl');
        if (hl) hl.scrollIntoView({ block: 'center', behavior: 'smooth' });
        return { focused: true };
      },
      getSelectionAnchor: function () {
        return state.anchor;
      },
      applyBatchPhonetics: function (edits, defaultFont) {
        if (!state.isBpmf) {
          state.isBpmf = true;
          state.fontFamily = defaultFont || 'Bpmf Iansui';
        }
        const sorted = edits.slice().sort(function (a, b) {
          if (a.path[0] !== b.path[0]) return b.path[0] - a.path[0];
          return b.offset - a.offset;
        });
        sorted.forEach(function (edit) {
          const pIdx = edit.path[0];
          let txt = state.paragraphs[pIdx];
          if (txt.charAt(edit.offset) !== edit.baseChar) return;
          let ivsLen = 0;
          if (edit.offset + 1 < txt.length) {
            const nextCp = txt.codePointAt(edit.offset + 1);
            if (nextCp >= 0xE01E0 && nextCp <= 0xE01EF) ivsLen = 2;
          }
          let newText = edit.baseChar;
          if (edit.plainHanzi === true) {
            newText += PLAIN_IVS;
          } else if (edit.variantLevel > 0) {
            newText += String.fromCodePoint(0xE01E0 + edit.variantLevel);
          }
          state.paragraphs[pIdx] = txt.slice(0, edit.offset) + newText + txt.slice(edit.offset + 1 + ivsLen);
          state.updatedKeys.add(pIdx + ':' + edit.offset);
        });
        state.highlight = null;
        renderDoc();
        return { applied: sorted.length, skipped: 0 };
      }
    };

    window.addEventListener('message', function (ev) {
      if (!ev || !ev.data || ev.data.type !== 'poyinzi-set-lang') return;
      const frame = document.getElementById('sidebar-frame');
      if (frame && frame.contentWindow) {
        frame.contentWindow.postMessage(ev.data, '*');
      }
    });

    renderDoc();
    document.getElementById('sidebar-frame').src = 'playground-sidebar.html';
  </script>
</body>
</html>`;
}

function buildLogoCoverHtml(logoBase64, width, height, mode) {
  return `<!DOCTYPE html>
<html lang="zh-TW">
<head>
  <meta charset="UTF-8">
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+TC:wght@500;700;900&display=swap" rel="stylesheet">
  <style>
    * { box-sizing: border-box; }
    html, body {
      margin: 0;
      padding: 0;
      width: ${width}px;
      height: ${height}px;
      overflow: hidden;
      font-family: "Noto Sans TC", sans-serif;
    }
    .cover {
      width: ${width}px;
      height: ${height}px;
      background: linear-gradient(135deg, #0D1E36 0%, #132B4C 48%, #0D646B 100%);
      color: #FFFFFF;
      display: grid;
      grid-template-columns: 1.25fr 0.75fr;
      align-items: center;
      padding: 0 ${mode === 'og' ? '72px' : '80px'};
      gap: 40px;
      position: relative;
      overflow: hidden;
    }
    .glow {
      position: absolute;
      width: 560px;
      height: 560px;
      border-radius: 50%;
      background: radial-gradient(circle, rgba(245, 155, 0, 0.22) 0%, rgba(245, 155, 0, 0) 68%);
      top: -200px;
      right: -120px;
    }
    .copy { position: relative; z-index: 2; }
    .eyebrow {
      display: inline-block;
      font-size: 15px;
      font-weight: 700;
      color: #132B4C;
      background: #F59B00;
      padding: 6px 16px;
      border-radius: 999px;
      margin-bottom: 22px;
      letter-spacing: 0.03em;
    }
    h1 {
      margin: 0 0 18px;
      font-size: ${mode === 'og' ? '58px' : '62px'};
      line-height: 1.15;
      font-weight: 900;
      letter-spacing: -0.02em;
    }
    .sub {
      margin: 0 0 28px;
      font-size: ${mode === 'og' ? '24px' : '26px'};
      line-height: 1.5;
      color: #DCEEEF;
      font-weight: 500;
    }
    .pills {
      display: flex;
      flex-wrap: wrap;
      gap: 10px;
    }
    .pill {
      font-size: 15px;
      font-weight: 600;
      color: #FFFFFF;
      background: rgba(255, 255, 255, 0.14);
      border: 1px solid rgba(255, 255, 255, 0.28);
      padding: 8px 16px;
      border-radius: 10px;
    }
    .logo-wrap {
      position: relative;
      z-index: 2;
      display: flex;
      align-items: center;
      justify-content: center;
    }
    .logo-wrap img {
      width: ${mode === 'og' ? '340px' : '370px'};
      max-width: 100%;
      height: auto;
      filter: drop-shadow(0 18px 40px rgba(0, 0, 0, 0.35));
    }
  </style>
</head>
<body>
  <div class="cover">
    <div class="glow"></div>
    <div class="copy">
      <div class="eyebrow">Google Docs™ 免費擴充功能 · v2.0.0</div>
      <h1>破音字標注<br>Poyinzi</h1>
      <p class="sub">Google Docs 注音排版、破音字校正<br>與純國字切換工具</p>
      <div class="pills">
        <span class="pill">3 種 Bpmf 字型</span>
        <span class="pill">4 層掃描 / 3,235 字庫</span>
        <span class="pill">注／純切換</span>
        <span class="pill">本地優先隱私</span>
      </div>
    </div>
    <div class="logo-wrap">
      <img src="data:image/png;base64,${logoBase64}" alt="Poyinzi Logo Mark">
    </div>
  </div>
</body>
</html>`;
}

function buildPureHanziZoomHtml() {
  const PLAIN = String.fromCodePoint(0xE01E0);
  const plainSample = Array.from('昨天去銀行辦完事，覺得很累，卻還得重新調整行程。')
    .map(c => /[\u4e00-\u9fff]/.test(c) ? c + PLAIN : c).join('');
  const zhuyinSample = '昨天去銀' + '行' + String.fromCodePoint(0xE01E1) + '辦完事，覺得很累，卻還得重' + String.fromCodePoint(0xE01E1) + '新調整行程。';

  return `<!DOCTYPE html>
<html lang="zh-TW">
<head>
  <meta charset="UTF-8">
  <link rel="preconnect" href="https://fonts.googleapis.com">
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
  <link href="https://fonts.googleapis.com/css2?family=Bpmf+Iansui&family=Noto+Sans+TC:wght@500;600;700&display=swap" rel="stylesheet">
  <style>
    * { box-sizing: border-box; }
    html, body {
      margin: 0;
      padding: 0;
      width: 700px;
      height: 560px;
      overflow: hidden;
      font-family: "Noto Sans TC", "Segoe UI", sans-serif;
      background: #F4F7F8;
    }
    .canvas {
      width: 700px;
      height: 560px;
      padding: 20px;
      display: flex;
      flex-direction: column;
      gap: 14px;
      background: linear-gradient(180deg, #FFFFFF 0%, #F4F7F8 100%);
    }
    .compare-box {
      background: #FFFFFF;
      border: 1px solid #D9E4E8;
      border-radius: 14px;
      padding: 16px 20px;
      box-shadow: 0 4px 16px rgba(19, 43, 76, 0.06);
    }
    .compare-head {
      display: flex;
      align-items: center;
      justify-content: space-between;
      margin-bottom: 10px;
      font-size: 13px;
      font-weight: 700;
      color: #132B4C;
    }
    .tag {
      font-size: 11px;
      font-weight: 700;
      padding: 2px 10px;
      border-radius: 999px;
      background: #E6F2F3;
      color: #0D646B;
    }
    .tag.amber {
      background: #FFF7E6;
      color: #A05A00;
    }
    .sample-line {
      font-family: 'Bpmf Iansui', serif;
      font-size: 25px;
      line-height: 1.55;
      color: #111827;
      padding: 9px 14px;
      background: #FAFCFC;
      border: 1px dashed #CBD5E1;
      border-radius: 10px;
      letter-spacing: 0.03em;
    }
    .bottom-grid {
      display: grid;
      grid-template-columns: 1fr 1fr;
      gap: 16px;
      flex: 1;
      min-height: 0;
    }
    .zoom-card {
      background: #FFFFFF;
      border: 1px solid #D9E4E8;
      border-radius: 14px;
      padding: 16px;
      box-shadow: 0 4px 16px rgba(19, 43, 76, 0.06);
      display: flex;
      flex-direction: column;
      justify-content: space-between;
    }
    .zoom-label {
      font-size: 12.5px;
      font-weight: 700;
      color: #132B4C;
      margin-bottom: 10px;
    }
    /* Real sidebar compact footer recreation (zoomed) */
    .mock-bar {
      display: flex;
      align-items: stretch;
      gap: 8px;
      background: #FFFFFF;
      border: 1px solid #E8EDF2;
      border-radius: 12px;
      padding: 12px;
      box-shadow: 0 -2px 12px rgba(0, 0, 0, 0.06);
    }
    .mock-apply {
      flex: 1;
      background: #1A73E8;
      color: #FFFFFF;
      border-radius: 8px;
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 14px;
      font-weight: 700;
      padding: 10px 8px;
    }
    .mock-stack {
      display: flex;
      gap: 4px;
    }
    .mock-pair {
      display: flex;
      flex-direction: column;
      justify-content: space-between;
      gap: 4px;
    }
    .mock-mini {
      width: 28px;
      height: 24px;
      border-radius: 6px;
      display: flex;
      align-items: center;
      justify-content: center;
      font-size: 13px;
      font-weight: 700;
      color: #5F6368;
      background: #F1F3F5;
    }
    .mock-mini.focus {
      background: #E8F0FE;
      color: #1967D2;
      box-shadow: 0 0 0 2px #1A73E8;
    }
    /* Real sidebar single-card pure hanzi option recreation (zoomed) */
    .mock-card {
      border: 1px solid #DADCE0;
      border-radius: 10px;
      padding: 12px;
      background: #FFFFFF;
    }
    .mock-ctx {
      font-size: 13px;
      color: #3C4043;
      margin-bottom: 10px;
    }
    .mock-hl {
      background: #E8F0FE;
      color: #1967D2;
      font-weight: 700;
      padding: 0 4px;
      border-radius: 4px;
    }
    .mock-opts {
      display: grid;
      grid-template-columns: repeat(3, 1fr);
      gap: 8px;
    }
    .mock-opt {
      height: 60px;
      border-radius: 8px;
      border: 1px solid #DADCE0;
      background: #F8F9FA;
      display: flex;
      align-items: center;
      justify-content: center;
      font-family: 'Bpmf Iansui', serif;
      font-size: 38px;
      color: #000000;
    }
    .mock-opt.selected {
      border-color: #1A73E8;
      background: #E8F0FE;
      box-shadow: inset 0 0 0 1px #1A73E8;
    }
    .zoom-hint {
      font-size: 12px;
      color: #51616A;
      margin-top: 8px;
    }
    code {
      font-family: ui-monospace, Menlo, monospace;
      font-size: 11px;
      background: #EEF3F5;
      color: #132B4C;
      padding: 1px 5px;
      border-radius: 4px;
    }
  </style>
</head>
<body>
  <div class="canvas">
    <div class="compare-box">
      <div class="compare-head">
        <span>同字型・同寬度切換（Bpmf Iansui 芫荽）</span>
        <span class="tag">注音模式 → 還原注音</span>
      </div>
      <div class="sample-line">${zhuyinSample}</div>
      <div class="compare-head" style="margin-top:12px;">
        <span>套用 <code>U+E01E0</code>（.ss00）純國字變體碼</span>
        <span class="tag amber">純國字模式 · 零跑版</span>
      </div>
      <div class="sample-line">${plainSample}</div>
    </div>

    <div class="bottom-grid">
      <div class="zoom-card">
        <div>
          <div class="zoom-label">操作列右側精簡切換（放大特寫）</div>
          <div class="mock-bar">
            <div class="mock-apply">一鍵套用（183 處）</div>
            <div class="mock-stack">
              <div class="mock-pair">
                <div class="mock-mini focus">注</div>
                <div class="mock-mini focus">純</div>
              </div>
              <div class="mock-pair">
                <div class="mock-mini">◎</div>
                <div class="mock-mini">⚙</div>
              </div>
            </div>
          </div>
        </div>
        <p class="zoom-hint">點擊「純」全選或全文隱藏注音；點擊「注」立刻清除變體碼還原。</p>
      </div>

      <div class="zoom-card">
        <div>
          <div class="zoom-label">單字卡片去注音選項（放大特寫）</div>
          <div class="mock-card">
            <div class="mock-ctx">難得一 <span class="mock-hl">覺</span> 醒來，精神好多了</div>
            <div class="mock-opts">
              <div class="mock-opt">覺</div>
              <div class="mock-opt">覺&#xE01E1;</div>
              <div class="mock-opt selected">覺&#xE01E0;</div>
            </div>
          </div>
        </div>
        <p class="zoom-hint">每張破音字卡片末端皆附純國字，適合考卷局部遮蔽注音。</p>
      </div>
    </div>
  </div>
</body>
</html>`;
}

function startStaticServer() {
  const mime = {
    '.html': 'text/html; charset=utf-8',
    '.js': 'application/javascript; charset=utf-8',
    '.css': 'text/css; charset=utf-8',
    '.png': 'image/png',
    '.jpg': 'image/jpeg',
    '.webp': 'image/webp',
    '.mp4': 'video/mp4',
    '.webm': 'video/webm'
  };
  const server = http.createServer((req, res) => {
    const reqPath = (req.url || '/').split('?')[0];
    const rel = reqPath === '/' ? '/playground.html' : reqPath;
    let full = path.join(TMP_DIR, path.normalize(rel));
    if (!fs.existsSync(full)) {
      full = path.join(SITE_ROOT, path.normalize(rel));
    }
    if ((!full.startsWith(TMP_DIR) && !full.startsWith(SITE_ROOT)) || !fs.existsSync(full)) {
      res.writeHead(404);
      res.end('Not Found');
      return;
    }
    const ext = path.extname(full);
    res.writeHead(200, { 'Content-Type': mime[ext] || 'application/octet-stream' });
    fs.createReadStream(full).pipe(res);
  });
  return new Promise((resolve) => {
    server.listen(0, '127.0.0.1', () => {
      const addr = server.address();
      resolve({ server, url: `http://127.0.0.1:${addr.port}` });
    });
  });
}

function pngToWebp(pngPath, webpPath, quality = 86) {
  execFileSync('cwebp', [
    '-quiet', '-q', String(quality),
    pngPath, '-o', webpPath
  ], { stdio: 'ignore' });
}

function pngToJpg(pngPath, jpgPath, q = 2) {
  execFileSync('ffmpeg', [
    '-y', '-i', pngPath,
    '-q:v', String(q),
    jpgPath
  ], { stdio: 'ignore' });
}

async function waitForFonts(page) {
  await page.evaluate(async () => {
    await document.fonts.ready;
    const frame = document.getElementById('sidebar-frame');
    if (frame && frame.contentDocument) {
      await frame.contentDocument.fonts.ready;
    }
  });
  await page.waitForTimeout(800);
}

async function moveAndClick(page, frame, selector, caption) {
  if (caption) {
    await page.evaluate((c) => window.__MOCK_CONTROL__.showCaption(c), caption);
  }
  const frameBox = await page.locator('#sidebar-frame').boundingBox();
  const target = frame.locator(selector).first();
  await target.scrollIntoViewIfNeeded();
  const box = await target.boundingBox();
  if (box && frameBox) {
    const cx = frameBox.x + box.x + box.width / 2;
    const cy = frameBox.y + box.y + box.height / 2;
    await page.evaluate(({ x, y }) => window.__MOCK_CONTROL__.moveCursor(x, y, false), { x: cx, y: cy });
    await page.waitForTimeout(480);
    await page.evaluate(({ x, y }) => window.__MOCK_CONTROL__.moveCursor(x, y, true), { x: cx, y: cy });
    await page.waitForTimeout(140);
    await page.evaluate(({ x, y }) => window.__MOCK_CONTROL__.moveCursor(x, y, false), { x: cx, y: cy });
  }
  await target.click();
}

async function main() {
  const videoOnly = process.argv.includes('--video-only');
  console.log('[1/4] Generating temp mock playground HTML in tmp/ (gitignored)...');
  fs.writeFileSync(path.join(TMP_DIR, 'playground-sidebar.html'), buildPlaygroundSidebarHtml(), 'utf8');
  fs.writeFileSync(path.join(TMP_DIR, 'playground.html'), buildPlaygroundHtml(), 'utf8');

  // Generate tmp cover/zoom html
  const logoB64 = fs.readFileSync(path.join(IMAGES_DIR, 'logo-mark.png')).toString('base64');
  fs.writeFileSync(path.join(TMP_DIR, 'og-logo.html'), buildLogoCoverHtml(logoB64, 1200, 630, 'og'), 'utf8');
  fs.writeFileSync(path.join(TMP_DIR, 'banner-logo.html'), buildLogoCoverHtml(logoB64, 1280, 640, 'banner'), 'utf8');
  fs.writeFileSync(path.join(TMP_DIR, 'pure-zoom.html'), buildPureHanziZoomHtml(), 'utf8');

  const { server, url } = await startStaticServer();
  const browser = await chromium.launch({ headless: true });

  try {
    if (!videoOnly) {
      console.log('[2/4] Capturing 2x brand covers, pure-hanzi zoom, and workspace screenshots...');

      // A. Logo-based OG cover & Banner (matches screenshot 6 style)
      const coverCtx = await browser.newContext({ viewport: { width: 1200, height: 630 }, deviceScaleFactor: 1 });
      const coverPage = await coverCtx.newPage();
      await coverPage.goto(url + '/scripts/render-assets/tmp/og-logo.html', { waitUntil: 'networkidle' });
      await coverPage.evaluate(() => document.fonts.ready);
      await coverPage.waitForTimeout(400);
      await coverPage.screenshot({ path: path.join(TMP_DIR, 'og-cover.png') });
      pngToJpg(path.join(TMP_DIR, 'og-cover.png'), path.join(IMAGES_DIR, 'og-cover.jpg'), 2);

      await coverPage.setViewportSize({ width: 1280, height: 640 });
      await coverPage.goto(url + '/scripts/render-assets/tmp/banner-logo.html', { waitUntil: 'networkidle' });
      await coverPage.evaluate(() => document.fonts.ready);
      await coverPage.waitForTimeout(400);
      await coverPage.screenshot({ path: path.join(TMP_DIR, 'banner.png') });
      pngToJpg(path.join(TMP_DIR, 'banner.png'), path.join(IMAGES_DIR, 'banner.jpg'), 2);
      await coverCtx.close();

      // B. Pure Hanzi Zoom Focused Graphic (2x)
      const zoomCtx = await browser.newContext({ viewport: { width: 700, height: 560 }, deviceScaleFactor: 2 });
      const zoomPage = await zoomCtx.newPage();
      await zoomPage.goto(url + '/scripts/render-assets/tmp/pure-zoom.html', { waitUntil: 'networkidle' });
      await zoomPage.evaluate(() => document.fonts.ready);
      await zoomPage.waitForTimeout(600);
      const zoomPng = path.join(TMP_DIR, 'feature-pure-hanzi-zoom.png');
      await zoomPage.screenshot({ path: zoomPng });
      pngToWebp(zoomPng, path.join(IMAGES_DIR, 'feature-pure-hanzi-zoom.webp'), 88);
      await zoomCtx.close();

      // C. Updated workspace screenshots (matches screenshots 1-4: Bpmf Iansui + compact mode + 6 paragraphs)
      const ctx = await browser.newContext({ viewport: { width: 1280, height: 760 }, deviceScaleFactor: 2 });
      const page = await ctx.newPage();
      await page.goto(url + '/playground.html', { waitUntil: 'networkidle' });
      const frame = page.frameLocator('#sidebar-frame');
      await waitForFonts(page);
      await page.waitForTimeout(800);

      // Click Load -> shows 183 items
      await frame.locator('#btn-read').click();
      await page.mouse.move(10, 10);
      await page.waitForTimeout(1600);
      await waitForFonts(page);

      // Focus card 0 ("行" in 銀行)
      await frame.locator('.heteronym-card').first().click();
      await page.mouse.move(10, 10);
      await page.waitForTimeout(600);

      const heroPng = path.join(TMP_DIR, 'hero-workspace.png');
      await page.screenshot({ path: heroPng });
      fs.copyFileSync(heroPng, path.join(IMAGES_DIR, 'hero-workspace.png'));
      pngToWebp(heroPng, path.join(IMAGES_DIR, 'hero-workspace.webp'), 86);

      // Settings screenshot (compact mode inline settings button)
      await frame.locator('#btn-inline-settings').click();
      await page.mouse.move(10, 10);
      await page.waitForTimeout(500);
      await page.screenshot({ path: path.join(TMP_DIR, 'feature-settings-ai.png') });
      pngToWebp(path.join(TMP_DIR, 'feature-settings-ai.png'), path.join(IMAGES_DIR, 'feature-settings-ai.webp'), 86);

      // Populate 8 personal dict chars (same as screenshot 4) and expand "得"
      await page.evaluate(() => {
        window.__MOCK_CONTROL__.setDict({
          '行': 'ㄏㄤˊ', '得': '˙ㄉㄜ', '累': 'ㄌㄟˋ', '覺': 'ㄐㄩㄝˊ',
          '重': 'ㄔㄨㄥˊ', '調': 'ㄊㄧㄠˊ', '樂': 'ㄩㄝˋ', '著': '˙ㄓㄜ'
        });
      });
      await frame.locator('#btn-settings-back').click();
      await page.waitForTimeout(300);
      await frame.locator('#btn-inline-settings').click();
      await page.waitForTimeout(300);
      // Sync dict directly inside iframe by reloading settings cleanly via a fresh context
      await ctx.close();

      // Fresh context with 8 dict chars pre-seeded for screenshot 4 Personal Dictionary
      const dCtx = await browser.newContext({ viewport: { width: 1280, height: 760 }, deviceScaleFactor: 2 });
      const dPage = await dCtx.newPage();
      await dPage.goto(url + '/playground.html', { waitUntil: 'networkidle' });
      await dPage.evaluate(() => {
        window.__MOCK_CONTROL__.setDict({
          '行': 'ㄏㄤˊ', '得': '˙ㄉㄜ', '累': 'ㄌㄟˋ', '覺': 'ㄐㄩㄝˊ',
          '重': 'ㄔㄨㄥˊ', '調': 'ㄊㄧㄠˊ', '樂': 'ㄩㄝˋ', '著': '˙ㄓㄜ'
        });
        window.__MOCK_CONTROL__.setState({ highlight: { pIdx: 0, offset: 9 } }); // highlight "覺"
      });
      const dFrame = dPage.frameLocator('#sidebar-frame');
      // Reload sidebar frame so it reads the 8-char dictionary
      await dPage.evaluate(() => {
        document.getElementById('sidebar-frame').src = 'playground-sidebar.html?t=' + Date.now();
      });
      await dPage.waitForTimeout(1000);
      await waitForFonts(dPage);
      await dFrame.locator('#btn-inline-settings').click().catch(async () => {
        await dFrame.locator('#btn-toggle-settings').click();
      });
      await dPage.waitForTimeout(400);
      await dFrame.locator('#btn-open-dict').click();
      await dPage.mouse.move(10, 10);
      await dPage.waitForTimeout(700);
      await waitForFonts(dPage);
      await dFrame.locator('.dict-char-cell').nth(1).click(); // expand "得"
      await dPage.mouse.move(10, 10);
      await dPage.waitForTimeout(500);
      await dPage.screenshot({ path: path.join(TMP_DIR, 'feature-personal-dict.png') });
      pngToWebp(path.join(TMP_DIR, 'feature-personal-dict.png'), path.join(IMAGES_DIR, 'feature-personal-dict.webp'), 86);
      await dCtx.close();
    }

    // D. Record 25-35s demo video using the exact screenshot 1-4 playground page
    console.log('[3/4] Recording 25-35s demo video...');
    const videoDir = path.join(TMP_DIR, 'video');
    fs.mkdirSync(videoDir, { recursive: true });
    const vCtx = await browser.newContext({
      viewport: { width: 1280, height: 720 },
      recordVideo: { dir: videoDir, size: { width: 1280, height: 720 } }
    });
    const vPage = await vCtx.newPage();
    await vPage.goto(url + '/playground.html', { waitUntil: 'networkidle' });
    const vFrame = vPage.frameLocator('#sidebar-frame');
    await waitForFonts(vPage);
    await vPage.waitForTimeout(600);

    await vPage.evaluate(() => window.__MOCK_CONTROL__.showCaption('預設 芫荽（Bpmf Iansui）與精簡側邊欄介面'));
    await vPage.waitForTimeout(1000);

    // 1. Click Load -> scans 183 items
    await moveAndClick(vPage, vFrame, '#btn-read', '1. 點擊「讀取」，掃描 6 段文本（共 183 處破音字）');
    await vPage.waitForTimeout(1900);

    // 2. Click first card ("行" in 銀行) -> gray highlight sync
    await moveAndClick(vPage, vFrame, '.heteronym-card >> nth=0', '2. 點選「銀行」卡片，左側文件同步反白定位');
    await vPage.waitForTimeout(1200);

    // 3. Pick ㄏㄤˊ (2nd option) on card 0
    await moveAndClick(vPage, vFrame, '.heteronym-card >> nth=0 >> .btn-reading >> nth=1', '3. 點選正確讀音（支援鍵盤 ↑↓←→ 與 1–9 快選）');
    await vPage.waitForTimeout(1100);

    // 4. Add card 0 to personal dict
    await moveAndClick(vPage, vFrame, '.heteronym-card >> nth=0 >> .btn-card-dict', '4. 按「+」加入個人字典，後續掃描自動定音');
    await vPage.waitForTimeout(1200);

    // 5. Batch apply
    await moveAndClick(vPage, vFrame, '#btn-apply-batch', '5. 點擊「一鍵套用」，批次寫回並保留原有格式');
    await vPage.waitForTimeout(1400);

    // 6. Toggle Pure Hanzi via compact button
    await moveAndClick(vPage, vFrame, '#btn-inline-plain-hanzi', '6. 點「純」切換為純國字（同字型不跑版）');
    await vPage.waitForTimeout(1800);

    // 7. Restore Zhuyin
    await moveAndClick(vPage, vFrame, '#btn-inline-zhuyin', '7. 點「注」立即還原注音顯示');
    await vPage.waitForTimeout(1200);

    // 8. Open Settings
    await moveAndClick(vPage, vFrame, '#btn-inline-settings', '8. 設定頁：4 層掃描範圍、隱藏模式與自訂快捷鍵');
    await vPage.waitForTimeout(1600);

    // 9. Open Personal Dictionary
    await moveAndClick(vPage, vFrame, '#btn-open-dict', '9. 個人字典：免聲調搜尋、拖曳刪除與 JSON 匯出入');
    await vPage.waitForTimeout(1000);
    await moveAndClick(vPage, vFrame, '.dict-char-cell >> nth=0', '9. 點擊字格展開切換預設讀音');
    await vPage.waitForTimeout(1600);

    await vPage.evaluate(() => {
      window.__MOCK_CONTROL__.hideCursor();
      window.__MOCK_CONTROL__.showCaption('破音字標注 Poyinzi — 免費安裝於 Google Workspace Marketplace');
    });
    await vPage.waitForTimeout(1200);

    const videoObj = vPage.video();
    await vCtx.close();
    const rawVideoPath = await videoObj.path();

    console.log('[4/4] Transcoding video with ffmpeg...');
    const mp4Path = path.join(IMAGES_DIR, 'demo.mp4');
    const webmPath = path.join(IMAGES_DIR, 'demo.webm');
    const posterPath = path.join(IMAGES_DIR, 'demo-poster.webp');

    execFileSync('ffmpeg', [
      '-y', '-i', rawVideoPath,
      '-c:v', 'libx264', '-pix_fmt', 'yuv420p',
      '-preset', 'medium', '-crf', '26',
      '-movflags', '+faststart',
      '-an', mp4Path
    ], { stdio: 'ignore' });

    execFileSync('ffmpeg', [
      '-y', '-i', rawVideoPath,
      '-c:v', 'libvpx-vp9', '-crf', '34', '-b:v', '0',
      '-deadline', 'good', '-cpu-used', '2',
      '-an', webmPath
    ], { stdio: 'ignore' });

    const posterPng = path.join(TMP_DIR, 'demo-poster.png');
    execFileSync('ffmpeg', [
      '-y', '-ss', '00:00:05', '-i', mp4Path,
      '-frames:v', '1', posterPng
    ], { stdio: 'ignore' });
    pngToWebp(posterPng, posterPath, 84);

    console.log('Done! Generated playground.html, playground-sidebar.html, and all images/videos.');
  } finally {
    await browser.close();
    server.close();
  }
}

main().catch((err) => {
  console.error(err);
  process.exit(1);
});
