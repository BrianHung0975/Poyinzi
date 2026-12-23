let languageChangeCallback = null;

function setLanguageChangeCallback(callback) {
    languageChangeCallback = typeof callback === 'function' ? callback : null;
}

function setLanguage(lang) {
    const isEn = lang === 'en';
    document.body.className = isEn ? 'lang-en' : 'lang-zh';
    document.documentElement.lang = isEn ? 'en' : 'zh-TW';
    const title = document.body.getAttribute(isEn ? 'data-title-en' : 'data-title-zh');
    if (title) document.title = title;
    try {
        localStorage.setItem('poyinzi-lang', isEn ? 'en' : 'zh');
    } catch (e) { }
    if (languageChangeCallback) languageChangeCallback(isEn ? 'en' : 'zh');
}

function toggleLanguage() {
    const next = document.body.classList.contains('lang-en') ? 'zh' : 'en';
    setLanguage(next);
}

function initLanguage() {
    const params = new URLSearchParams(window.location.search);
    const urlLang = params.get('lang');
    if (urlLang === 'en' || urlLang === 'zh') {
        setLanguage(urlLang);
        return;
    }
    try {
        const saved = localStorage.getItem('poyinzi-lang');
        if (saved === 'en' || saved === 'zh') {
            setLanguage(saved);
        }
    } catch (e) { }
}

initLanguage();
