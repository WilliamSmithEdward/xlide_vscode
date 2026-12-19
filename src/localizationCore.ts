// Pure, host-agnostic language metadata and UI copy for XLIDE localization.
// Kept free of `vscode` imports so settings schemas, sidebar models, and unit
// tests can import it directly.

import { escapeAttr, escapeHtml, randomNonce } from './webview/html';
import { webviewHeadHtml } from './webview/page';
import { WEBVIEW_BODY_CSS, xlideAccentPaletteCss } from './webview/styles';
import { textDirectionForLanguage } from './uiI18n';

export const XLIDE_LANGUAGE_VALUES = [
    'bn',
    'arz',
    'en',
    'fr',
    'de',
    'ha',
    'he',
    'hi',
    'id',
    'it',
    'ja',
    'ko',
    'zh-cn',
    'zh-tw',
    'mr',
    'pcm',
    'pt-br',
    'ru',
    'es',
    'ar',
    'sw',
    'te',
    'ur',
    'vi',
] as const;
export type XlideLanguage = (typeof XLIDE_LANGUAGE_VALUES)[number];

export interface XlideLanguageOption {
    readonly code: XlideLanguage;
    readonly label: string;
    readonly nativeLabel: string;
    readonly enumDescription: string;
    readonly dir: 'ltr' | 'rtl';
}

export const XLIDE_LANGUAGE_OPTIONS: readonly XlideLanguageOption[] = [
    { code: 'bn', label: 'Bengali', nativeLabel: 'বাংলা (Bengali)', enumDescription: 'বাংলা (Bengali) - AI generated', dir: 'ltr' },
    { code: 'arz', label: 'Egyptian Arabic', nativeLabel: 'العربية المصرية (Egyptian Arabic)', enumDescription: 'العربية المصرية (Egyptian Arabic) - AI generated', dir: 'rtl' },
    { code: 'en', label: 'English', nativeLabel: 'English', enumDescription: 'English', dir: 'ltr' },
    { code: 'fr', label: 'French', nativeLabel: 'Français (French)', enumDescription: 'Français (French) - AI generated', dir: 'ltr' },
    { code: 'de', label: 'German', nativeLabel: 'Deutsch (German)', enumDescription: 'Deutsch (German) - AI generated', dir: 'ltr' },
    { code: 'ha', label: 'Hausa', nativeLabel: 'Hausa', enumDescription: 'Hausa - AI generated', dir: 'ltr' },
    { code: 'he', label: 'Hebrew', nativeLabel: 'עברית (Hebrew)', enumDescription: 'עברית (Hebrew) - AI generated', dir: 'rtl' },
    { code: 'hi', label: 'Hindi', nativeLabel: 'हिन्दी (Hindi)', enumDescription: 'हिन्दी (Hindi) - AI generated', dir: 'ltr' },
    { code: 'id', label: 'Indonesian', nativeLabel: 'Bahasa Indonesia (Indonesian)', enumDescription: 'Bahasa Indonesia (Indonesian) - AI generated', dir: 'ltr' },
    { code: 'it', label: 'Italian', nativeLabel: 'Italiano (Italian)', enumDescription: 'Italiano (Italian) - AI generated', dir: 'ltr' },
    { code: 'ja', label: 'Japanese', nativeLabel: '日本語 (Japanese)', enumDescription: '日本語 (Japanese) - AI generated', dir: 'ltr' },
    { code: 'ko', label: 'Korean', nativeLabel: '한국어 (Korean)', enumDescription: '한국어 (Korean) - AI generated', dir: 'ltr' },
    { code: 'zh-cn', label: 'Mandarin Chinese (Simplified)', nativeLabel: '简体中文 (Mandarin Chinese, Simplified)', enumDescription: '简体中文 (Mandarin Chinese, Simplified) - AI generated', dir: 'ltr' },
    { code: 'zh-tw', label: 'Mandarin Chinese (Traditional)', nativeLabel: '繁體中文 (Mandarin Chinese, Traditional)', enumDescription: '繁體中文 (Mandarin Chinese, Traditional) - AI generated', dir: 'ltr' },
    { code: 'mr', label: 'Marathi', nativeLabel: 'मराठी (Marathi)', enumDescription: 'मराठी (Marathi) - AI generated', dir: 'ltr' },
    { code: 'pcm', label: 'Nigerian Pidgin', nativeLabel: 'Naijá (Nigerian Pidgin)', enumDescription: 'Naijá (Nigerian Pidgin) - AI generated', dir: 'ltr' },
    { code: 'pt-br', label: 'Portuguese', nativeLabel: 'Português (Brasil)', enumDescription: 'Português (Brasil) - AI generated', dir: 'ltr' },
    { code: 'ru', label: 'Russian', nativeLabel: 'Русский (Russian)', enumDescription: 'Русский (Russian) - AI generated', dir: 'ltr' },
    { code: 'es', label: 'Spanish', nativeLabel: 'Español (Spanish)', enumDescription: 'Español (Spanish) - AI generated', dir: 'ltr' },
    { code: 'ar', label: 'Standard Arabic', nativeLabel: 'العربية الفصحى (Standard Arabic)', enumDescription: 'العربية الفصحى (Standard Arabic) - AI generated', dir: 'rtl' },
    { code: 'sw', label: 'Swahili', nativeLabel: 'Kiswahili (Swahili)', enumDescription: 'Kiswahili (Swahili) - AI generated', dir: 'ltr' },
    { code: 'te', label: 'Telugu', nativeLabel: 'తెలుగు (Telugu)', enumDescription: 'తెలుగు (Telugu) - AI generated', dir: 'ltr' },
    { code: 'ur', label: 'Urdu', nativeLabel: 'اردو (Urdu)', enumDescription: 'اردو (Urdu) - AI generated', dir: 'rtl' },
    { code: 'vi', label: 'Vietnamese', nativeLabel: 'Tiếng Việt (Vietnamese)', enumDescription: 'Tiếng Việt (Vietnamese) - AI generated', dir: 'ltr' },
];

export const XLIDE_LANGUAGE_ENUM_DESCRIPTIONS: readonly string[] = XLIDE_LANGUAGE_OPTIONS.map((o) => o.enumDescription);

export const DEFAULT_XLIDE_LANGUAGE: XlideLanguage = 'en';

export const LOCALIZATION_README_URL =
    'https://github.com/WilliamSmithEdward/xlide_vscode/blob/main/locales/README.md';
export const LOCALIZATION_ISSUES_URL =
    'https://github.com/WilliamSmithEdward/xlide_vscode/issues';

export const LOCALIZATION_WELCOME_DISMISSED_KEY = 'xlide.localization.welcomeDismissed';

export interface LocalizationPopupCopy {
    readonly title: string;
    readonly bannerBefore: string;
    readonly bannerLinkText: string;
    readonly bannerAfter: string;
    readonly languageLabel: string;
    readonly dontShowAgain: string;
    readonly applyButton: string;
    readonly closeButton: string;
    readonly disclaimerBefore: string;
    readonly disclaimerLinkText: string;
    readonly disclaimerAfter: string;
}

export const LOCALIZATION_POPUP_COPY: Readonly<Record<XlideLanguage, LocalizationPopupCopy>> = {
    en: {
        title: 'XLIDE Language',
        bannerBefore: 'XLIDE is now actively developing localization support! If you would like to contribute, please see ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Language',
        dontShowAgain: "Don't show this again",
        applyButton: 'Apply',
        closeButton: 'Close',
        disclaimerBefore: 'Non-English language has been fully AI generated. If you see something that is not correct please file an issue at ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    ja: {
        title: 'XLIDE の言語設定',
        bannerBefore: 'XLIDE では多言語対応を積極的に開発しています。翻訳へのご協力については ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: ' をご覧ください。',
        languageLabel: '言語',
        dontShowAgain: '次回から表示しない',
        applyButton: '適用',
        closeButton: '閉じる',
        disclaimerBefore: '英語以外の言語はすべて AI によって生成されています。誤りや不自然な表現を見つけた場合は、',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: ' に Issue を起票してください。',
    },
    de: {
        title: 'XLIDE-Sprache',
        bannerBefore: 'XLIDE entwickelt aktiv Unterstützung für mehrere Sprachen! Wenn Sie mitwirken möchten, lesen Sie bitte ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Sprache',
        dontShowAgain: 'Nicht mehr anzeigen',
        applyButton: 'Übernehmen',
        closeButton: 'Schließen',
        disclaimerBefore: 'Nicht-englische Übersetzungen wurden vollständig KI-generiert. Wenn Ihnen ein Fehler auffällt, melden Sie bitte ein Issue unter ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    es: {
        title: 'Idioma de XLIDE',
        bannerBefore: '¡XLIDE está desarrollando activamente soporte de localización! Si deseas contribuir, consulta ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Idioma',
        dontShowAgain: 'No volver a mostrar esto',
        applyButton: 'Aplicar',
        closeButton: 'Cerrar',
        disclaimerBefore: 'Los idiomas distintos del inglés han sido generados íntegramente por IA. Si observas algo incorrecto, abre un issue en ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    fr: {
        title: 'Langue de XLIDE',
        bannerBefore: 'XLIDE développe activement la prise en charge multilingue ! Si vous souhaitez contribuer, veuillez consulter ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Langue',
        dontShowAgain: 'Ne plus afficher ce message',
        applyButton: 'Appliquer',
        closeButton: 'Fermer',
        disclaimerBefore: 'Les traductions hors anglais ont été entièrement générées par IA. Si vous remarquez une erreur, veuillez ouvrir un ticket sur ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    'pt-br': {
        title: 'Idioma do XLIDE',
        bannerBefore: 'O XLIDE está desenvolvendo ativamente suporte a localização! Se você quiser contribuir, consulte ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Idioma',
        dontShowAgain: 'Não mostrar novamente',
        applyButton: 'Aplicar',
        closeButton: 'Fechar',
        disclaimerBefore: 'Os idiomas diferentes do inglês foram totalmente gerados por IA. Se você encontrar algo incorreto, abra uma issue em ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    'zh-cn': {
        title: 'XLIDE 语言设置',
        bannerBefore: 'XLIDE 正在积极开发多语言本地化支持！如果您愿意参与贡献，请参阅 ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '。',
        languageLabel: '语言',
        dontShowAgain: '不再显示此提示',
        applyButton: '应用',
        closeButton: '关闭',
        disclaimerBefore: '非英语语言包均由 AI 自动生成。如果您发现任何不准确之处，请在 ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: ' 提交 Issue。',
    },
    'zh-tw': {
        title: 'XLIDE 語言設定',
        bannerBefore: 'XLIDE 正在積極開發多語言在地化支援！如果您願意參與貢獻，請參閱 ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '。',
        languageLabel: '語言',
        dontShowAgain: '不再顯示此提示',
        applyButton: '套用',
        closeButton: '關閉',
        disclaimerBefore: '非英語語言包均由 AI 自動產生。如果您發現任何不準確之處，請在 ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: ' 提交 Issue。',
    },
    ko: {
        title: 'XLIDE 언어 설정',
        bannerBefore: 'XLIDE는 현재 다국어 현지화 지원을 활발히 개발하고 있습니다! 기여에 관심이 있으시다면 ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: ' 문서를 참고해 주세요.',
        languageLabel: '언어',
        dontShowAgain: '다시 표시하지 않음',
        applyButton: '적용',
        closeButton: '닫기',
        disclaimerBefore: '영어 이외의 언어는 모두 AI로 생성되었습니다. 어색하거나 잘못된 번역을 발견하시면 ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: ' 저장소에 Issue를 등록해 주세요.',
    },
    it: {
        title: 'Lingua di XLIDE',
        bannerBefore: 'XLIDE sta sviluppando attivamente il supporto per la localizzazione! Se desideri contribuire, consulta ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Lingua',
        dontShowAgain: 'Non mostrare più',
        applyButton: 'Applica',
        closeButton: 'Chiudi',
        disclaimerBefore: 'Le traduzioni non in inglese sono state interamente generate tramite IA. Se noti qualcosa di non corretto, apri una issue su ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    hi: {
        title: 'XLIDE भाषा सेटिंग',
        bannerBefore: 'XLIDE सक्रिय रूप से स्थानीयकरण (localization) सहायता विकसित कर रहा है! यदि आप योगदान देना चाहते हैं, तो कृपया ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: ' देखें।',
        languageLabel: 'भाषा',
        dontShowAgain: 'इसे दोबारा न दिखाएँ',
        applyButton: 'लागू करें',
        closeButton: 'बंद करें',
        disclaimerBefore: 'अंग्रेज़ी के अलावा अन्य भाषाएँ पूरी तरह से AI द्वारा जनरेट की गई हैं। यदि आपको कोई त्रुटि दिखे, तो कृपया यहाँ Issue दर्ज करें: ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '।',
    },
    ar: {
        title: 'لغة XLIDE',
        bannerBefore: 'تعمل XLIDE حاليًا على تطوير دعم الترجمة وتعدد اللغات! إذا كنت ترغب في المساهمة، يرجى الاطلاع على ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'اللغة',
        dontShowAgain: 'عدم إظهار هذه الرسالة مرة أخرى',
        applyButton: 'تطبيق',
        closeButton: 'إغلاق',
        disclaimerBefore: 'تم إنشاء اللغات غير الإنجليزية بالكامل بواسطة الذكاء الاصطناعي. إذا لاحظت أي خطأ، يرجى فتح بلاغ (Issue) في ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    bn: {
        title: 'XLIDE ভাষা নির্বাচন',
        bannerBefore: 'XLIDE সক্রিয়ভাবে বহুভাষিক সহায়তা তৈরি করছে! আপনি অবদান রাখতে চাইলে অনুগ্রহ করে দেখুন ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '।',
        languageLabel: 'ভাষা',
        dontShowAgain: 'এটি আর দেখাবেন না',
        applyButton: 'প্রয়োগ করুন',
        closeButton: 'বন্ধ করুন',
        disclaimerBefore: 'ইংরেজি ব্যতীত অন্যান্য ভাষা সম্পূর্ণরূপে AI দ্বারা তৈরি করা হয়েছে। কোনো ভুল চোখে পড়লে অনুগ্রহ করে Issue খুলুন: ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '।',
    },
    id: {
        title: 'Bahasa XLIDE',
        bannerBefore: 'XLIDE sedang aktif mengembangkan dukungan pelokalan! Jika Anda ingin berkontribusi, silakan lihat ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Bahasa',
        dontShowAgain: 'Jangan tampilkan ini lagi',
        applyButton: 'Terapkan',
        closeButton: 'Tutup',
        disclaimerBefore: 'Bahasa selain bahasa Inggris sepenuhnya dibuat oleh AI. Jika Anda menemukan sesuatu yang kurang tepat, silakan buat issue di ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    ur: {
        title: 'XLIDE زبان کی ترتیبات',
        bannerBefore: 'XLIDE میں کثیر لسانی معاونت پر تیزی سے کام جاری ہے! اگر آپ حصہ ڈالنا چاہتے ہیں تو براہ کرم دیکھیں ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '۔',
        languageLabel: 'زبان',
        dontShowAgain: 'یہ دوبارہ نہ دکھائیں',
        applyButton: 'لاگو کریں',
        closeButton: 'بند کریں',
        disclaimerBefore: 'انگریزی کے علاوہ دیگر تمام زبانیں مکمل طور پر AI سے تیار کی گئی ہیں۔ اگر آپ کو کوئی غلطی نظر آئے تو براہ کرم یہاں Issue درج کریں: ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '۔',
    },
    ru: {
        title: 'Язык XLIDE',
        bannerBefore: 'XLIDE активно развивает поддержку локализации! Если вы хотите помочь с переводом, загляните в ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Язык',
        dontShowAgain: 'Больше не показывать',
        applyButton: 'Применить',
        closeButton: 'Закрыть',
        disclaimerBefore: 'Переводы на все языки, кроме английского, полностью сгенерированы ИИ. Если вы заметили неточность, пожалуйста, создайте issue в ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    he: {
        title: 'שפת הממשק של XLIDE',
        bannerBefore: 'ב-XLIDE מפתחים כעת תמיכה בריבוי שפות! אם ברצונכם לתרום לתרגום, אנא עיינו ב-',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'שפה',
        dontShowAgain: 'אל תציג הודעה זו שוב',
        applyButton: 'החל',
        closeButton: 'סגור',
        disclaimerBefore: 'כל השפות מלבד אנגלית תורגמו במלואן באמצעות בינה מלאכותית (AI). אם נתקלתם באי-דיוק, אנא פתחו Issue ב-',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    pcm: {
        title: 'XLIDE Language',
        bannerBefore: 'XLIDE dey actively build support for different languages! If you wan join hand contribute, abeg check ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Language',
        dontShowAgain: 'No show dis message again',
        applyButton: 'Apply',
        closeButton: 'Close',
        disclaimerBefore: 'Every language wey no be English na AI generate am complete. If you see anything wey no correct, abeg open issue for ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    arz: {
        title: 'لغة XLIDE',
        bannerBefore: 'XLIDE بيطور دلوقتي دعم اللغات والترجمة! لو حابب تشارك معانا، شوف ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'اللغة',
        dontShowAgain: 'ماتظهرش الرسالة دي تاني',
        applyButton: 'تطبيق',
        closeButton: 'قفل',
        disclaimerBefore: 'كل اللغات غير الإنجليزي متولدة بالكامل بالذكاء الاصطناعي. لو لقيت أي حاجة مش مظبوطة، ياريت تفتح Issue على ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    mr: {
        title: 'XLIDE भाषा सेटिंग',
        bannerBefore: 'XLIDE सध्या स्थानिकीकरण (localization) सुविधा सक्रियपणे विकसित करत आहे! तुम्हाला योगदान द्यायचे असल्यास कृपया पहा ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'भाषा',
        dontShowAgain: 'हे पुन्हा दाखवू नका',
        applyButton: 'लागू करा',
        closeButton: 'बंद करा',
        disclaimerBefore: 'इंग्रजीव्यतिरिक्त इतर भाषा पूर्णपणे AI द्वारे तयार केल्या गेल्या आहेत. काही चूक आढळल्यास कृपया येथे Issue नोंदवा: ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    vi: {
        title: 'Ngôn ngữ XLIDE',
        bannerBefore: 'XLIDE đang tích cực phát triển hỗ trợ đa ngôn ngữ! Nếu bạn muốn đóng góp, vui lòng xem ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Ngôn ngữ',
        dontShowAgain: 'Không hiển thị lại thông báo này',
        applyButton: 'Áp dụng',
        closeButton: 'Đóng',
        disclaimerBefore: 'Các ngôn ngữ ngoài tiếng Anh được tạo hoàn toàn bằng AI. Nếu bạn phát hiện nội dung chưa chính xác, vui lòng tạo issue tại ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    te: {
        title: 'XLIDE భాషా ఎంపిక',
        bannerBefore: 'XLIDE ప్రస్తుతం బహుళ భాషా మద్దతును చురుకుగా అభివృద్ధి చేస్తోంది! మీరు తోడ్పడాలనుకుంటే దయచేసి చూడండి ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'భాష',
        dontShowAgain: 'దీన్ని మళ్లీ చూపవద్దు',
        applyButton: 'వర్తింపజేయి',
        closeButton: 'మూసివేయి',
        disclaimerBefore: 'ఇంగ్లీష్ మినహా ఇతర భాషలన్నీ పూర్తిగా AI ద్వారా రూపొందించబడ్డాయి. ఏదైనా తప్పు కనిపిస్తే దయచేసి ఇక్కడ Issue తెరవండి: ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    sw: {
        title: 'Lugha ya XLIDE',
        bannerBefore: 'XLIDE inaendelea kutengeneza usaidizi wa lugha mbalimbali! Ikiwa ungependa kuchangia, tafadhali angalia ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Lugha',
        dontShowAgain: 'Usionyeshe tena ujumbe huu',
        applyButton: 'Tumia',
        closeButton: 'Funga',
        disclaimerBefore: 'Lugha zisizo za Kiingereza zimetafsiriwa kikamilifu na AI. Ukiona kitu ambacho si sahihi, tafadhali fungua suala (issue) kwenye ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
    ha: {
        title: 'Harshen XLIDE',
        bannerBefore: 'XLIDE yana ci gaba da haɓaka tallafin harsuna daban-daban! Idan kuna son bayar da gudummawa, don Allah a duba ',
        bannerLinkText: 'locales/README.md',
        bannerAfter: '.',
        languageLabel: 'Harshe',
        dontShowAgain: 'Kada a sake nuna wannan',
        applyButton: 'Aiwatar',
        closeButton: 'Rufe',
        disclaimerBefore: 'Dukkan harsunan da ba Turanci ba an samar da su ne gaba ɗaya ta hanyar AI. Idan kun ga wani kuskure, don Allah a buɗe Issue a ',
        disclaimerLinkText: 'WilliamSmithEdward/xlide_vscode',
        disclaimerAfter: '.',
    },
};

export function normalizeXlideLanguage(value: unknown): XlideLanguage {
    if (typeof value === 'string') {
        const lower = value.trim().toLowerCase().replace(/_/g, '-');
        if ((XLIDE_LANGUAGE_VALUES as readonly string[]).includes(lower)) {
            return lower as XlideLanguage;
        }
    }
    return DEFAULT_XLIDE_LANGUAGE;
}

const REGIONAL_LANGUAGE_ALIASES: Readonly<Record<string, string>> = {
    'zh': 'zh-cn',
    'zh-hans': 'zh-cn',
    'zh-sg': 'zh-cn',
    'zh-hant': 'zh-tw',
    'zh-hk': 'zh-tw',
    'zh-mo': 'zh-tw',
    'pt': 'pt-br',
    'pt-pt': 'pt-br',
    'ar-eg': 'arz',
    'arz-eg': 'arz',
    'in': 'id',
    'in-id': 'id',
    'iw': 'he',
    'iw-il': 'he',
    'pcm-ng': 'pcm',
};

/**
 * Detects the best available XLIDE language matching a VS Code / OS BCP-47
 * locale tag (such as `vscode.env.language`), falling back to `'en'` when no
 * shipped language pack matches.
 */
export function detectPreferredXlideLanguage(vscodeEnvLanguage: string | undefined): XlideLanguage {
    if (typeof vscodeEnvLanguage !== 'string') {
        return DEFAULT_XLIDE_LANGUAGE;
    }
    const normalized = vscodeEnvLanguage.trim().toLowerCase().replace(/_/g, '-');
    if (normalized.length === 0) {
        return DEFAULT_XLIDE_LANGUAGE;
    }
    const available = XLIDE_LANGUAGE_VALUES as readonly string[];
    if (available.includes(normalized)) {
        return normalized as XlideLanguage;
    }
    const aliased = REGIONAL_LANGUAGE_ALIASES[normalized];
    if (aliased && available.includes(aliased)) {
        return aliased as XlideLanguage;
    }
    const primary = normalized.split('-')[0];
    if (primary && available.includes(primary)) {
        return primary as XlideLanguage;
    }
    const primaryAliased = primary ? REGIONAL_LANGUAGE_ALIASES[primary] : undefined;
    if (primaryAliased && available.includes(primaryAliased)) {
        return primaryAliased as XlideLanguage;
    }
    return DEFAULT_XLIDE_LANGUAGE;
}

/**
 * Resolves the initial dropdown language for the startup language picker:
 * uses the user's explicitly configured `xlide.language` value when present,
 * otherwise detects `vscode.env.language`, falling back to `'en'`.
 */
export function resolveInitialPopupLanguage(
    explicitConfigured: unknown,
    vscodeEnvLanguage: string | undefined,
): XlideLanguage {
    if (typeof explicitConfigured === 'string' && explicitConfigured.trim().length > 0) {
        const lower = explicitConfigured.trim().toLowerCase().replace(/_/g, '-');
        if ((XLIDE_LANGUAGE_VALUES as readonly string[]).includes(lower)) {
            return lower as XlideLanguage;
        }
    }
    return detectPreferredXlideLanguage(vscodeEnvLanguage);
}

export function xlideLanguageOptionFor(code: XlideLanguage): XlideLanguageOption {
    return XLIDE_LANGUAGE_OPTIONS.find((option) => option.code === code)
        ?? XLIDE_LANGUAGE_OPTIONS.find((option) => option.code === DEFAULT_XLIDE_LANGUAGE)!;
}

export function renderLanguagePickerHtml(
    initialLanguage: XlideLanguage,
    showDontShowAgain: boolean,
    initialDismissed: boolean,
): string {
    const nonce = randomNonce();
    const initialDir = textDirectionForLanguage(initialLanguage);
    const copy = LOCALIZATION_POPUP_COPY[initialLanguage];
    const copyJson = JSON.stringify(LOCALIZATION_POPUP_COPY).replace(/</g, '\\u003c');
    const rtlCodesJson = JSON.stringify(
        XLIDE_LANGUAGE_OPTIONS.filter((o) => o.dir === 'rtl').map((o) => o.code),
    );
    const optionsHtml = XLIDE_LANGUAGE_OPTIONS.map((option) => (
        `<option value="${escapeAttr(option.code)}" lang="${escapeAttr(option.code)}"${option.code === initialLanguage ? ' selected' : ''}>${escapeHtml(option.nativeLabel)}</option>`
    )).join('');

    return `<!DOCTYPE html>
<html lang="${escapeAttr(initialLanguage)}" dir="${initialDir}">
<head>
    ${webviewHeadHtml(nonce, copy.title)}
    <style nonce="${nonce}">
        :root {
            ${xlideAccentPaletteCss()}
        }
        *, *::before, *::after {
            box-sizing: border-box;
        }
        ${WEBVIEW_BODY_CSS}
        body {
            margin: 0;
            padding: 20px 24px;
            max-width: 600px;
            color: var(--vscode-foreground);
            background: var(--vscode-editor-background);
            font-family: var(--vscode-font-family);
            font-size: var(--vscode-font-size);
            line-height: 1.55;
        }
        h1 {
            margin: 0 0 12px;
            font-size: 1.35em;
            font-weight: 600;
            line-height: 1.4;
        }
        .banner {
            margin: 0 0 18px;
            padding: 10px 12px;
            border-inline-start: 3px solid var(--xlide-accent-border, var(--vscode-focusBorder));
            background: var(--vscode-textBlockQuote-background, rgba(127, 127, 127, 0.1));
            border-radius: 3px;
            overflow-wrap: anywhere;
        }
        .field {
            margin: 0 0 16px;
        }
        .field label {
            display: block;
            margin-bottom: 6px;
            font-weight: 600;
        }
        select {
            width: 100%;
            max-width: 400px;
            min-width: 0;
            min-height: 34px;
            line-height: 1.55;
            padding: 6px 8px;
            border: 1px solid var(--vscode-dropdown-border, var(--vscode-input-border));
            border-radius: 3px;
            background: var(--vscode-dropdown-background);
            color: var(--vscode-dropdown-foreground);
            font: inherit;
        }
        select:focus {
            outline: 1px solid var(--vscode-focusBorder);
        }
        .checkboxRow {
            display: flex;
            align-items: flex-start;
            gap: 8px;
            margin: 0 0 18px;
            cursor: pointer;
        }
        .checkboxRow input {
            flex-shrink: 0;
            margin: 3px 0 0;
            width: 15px;
            height: 15px;
        }
        .actions {
            display: flex;
            flex-wrap: wrap;
            gap: 8px;
            margin: 0 0 22px;
        }
        button {
            flex-shrink: 0;
            white-space: nowrap;
            min-height: 32px;
            line-height: 1.45;
            padding: 6px 14px;
            border: 1px solid transparent;
            border-radius: 3px;
            font: inherit;
            cursor: pointer;
        }
        button.primary {
            background: var(--vscode-button-background);
            color: var(--vscode-button-foreground);
        }
        button.primary:hover {
            background: var(--vscode-button-hoverBackground);
        }
        button.secondary {
            background: var(--vscode-button-secondaryBackground);
            color: var(--vscode-button-secondaryForeground);
        }
        button.secondary:hover {
            background: var(--vscode-button-secondaryHoverBackground);
        }
        .disclaimer {
            margin-top: 16px;
            padding-top: 12px;
            border-top: 1px solid var(--vscode-panel-border, rgba(127, 127, 127, 0.25));
            font-size: 0.9em;
            color: var(--vscode-descriptionForeground);
            overflow-wrap: anywhere;
        }
        a {
            color: var(--vscode-textLink-foreground);
            text-decoration: none;
            direction: ltr;
            unicode-bidi: isolate;
            display: inline-block;
            overflow-wrap: anywhere;
        }
        a:hover {
            text-decoration: underline;
        }
    </style>
</head>
<body>
    <h1 id="title">${escapeHtml(copy.title)}</h1>
    <div class="banner">
        <span id="bannerBefore">${escapeHtml(copy.bannerBefore)}</span><a id="bannerLink" dir="ltr" href="${escapeAttr(LOCALIZATION_README_URL)}">${escapeHtml(copy.bannerLinkText)}</a><span id="bannerAfter">${escapeHtml(copy.bannerAfter)}</span>
    </div>
    <div class="field">
        <label id="languageLabel" for="languageSelect">${escapeHtml(copy.languageLabel)}</label>
        <select id="languageSelect" dir="ltr">${optionsHtml}</select>
    </div>
    ${showDontShowAgain ? `
    <label class="checkboxRow">
        <input id="dontShowAgain" type="checkbox"${initialDismissed ? ' checked' : ''}>
        <span id="dontShowAgainLabel">${escapeHtml(copy.dontShowAgain)}</span>
    </label>` : ''}
    <div class="actions">
        <button id="applyBtn" class="primary" type="button">${escapeHtml(copy.applyButton)}</button>
        <button id="closeBtn" class="secondary" type="button">${escapeHtml(copy.closeButton)}</button>
    </div>
    <p class="disclaimer">
        <span id="disclaimerBefore">${escapeHtml(copy.disclaimerBefore)}</span><a id="disclaimerLink" dir="ltr" href="${escapeAttr(LOCALIZATION_ISSUES_URL)}">${escapeHtml(copy.disclaimerLinkText)}</a><span id="disclaimerAfter">${escapeHtml(copy.disclaimerAfter)}</span>
    </p>
    <script nonce="${nonce}">
        const vscode = acquireVsCodeApi();
        const COPY = ${copyJson};
        const RTL_CODES = ${rtlCodesJson};
        const select = document.getElementById('languageSelect');
        const dontShowCheckbox = document.getElementById('dontShowAgain');

        function applyCopy(lang) {
            const c = COPY[lang] || COPY.en;
            document.documentElement.lang = lang;
            document.documentElement.dir = RTL_CODES.indexOf(lang) !== -1 ? 'rtl' : 'ltr';
            document.title = c.title;
            document.getElementById('title').textContent = c.title;
            document.getElementById('bannerBefore').textContent = c.bannerBefore;
            document.getElementById('bannerLink').textContent = c.bannerLinkText;
            document.getElementById('bannerAfter').textContent = c.bannerAfter;
            document.getElementById('languageLabel').textContent = c.languageLabel;
            const dontShowLabel = document.getElementById('dontShowAgainLabel');
            if (dontShowLabel) {
                dontShowLabel.textContent = c.dontShowAgain;
            }
            document.getElementById('applyBtn').textContent = c.applyButton;
            document.getElementById('closeBtn').textContent = c.closeButton;
            document.getElementById('disclaimerBefore').textContent = c.disclaimerBefore;
            document.getElementById('disclaimerLink').textContent = c.disclaimerLinkText;
            document.getElementById('disclaimerAfter').textContent = c.disclaimerAfter;
        }

        select.addEventListener('change', () => {
            applyCopy(select.value);
        });

        if (dontShowCheckbox) {
            dontShowCheckbox.addEventListener('change', () => {
                vscode.postMessage({
                    type: 'dontShowChanged',
                    dontShowAgain: dontShowCheckbox.checked,
                });
            });
        }

        window.addEventListener('message', (event) => {
            const msg = event && event.data;
            if (!msg || typeof msg !== 'object') {
                return;
            }
            if (msg.type === 'setLanguage' && typeof msg.language === 'string' && COPY[msg.language]) {
                select.value = msg.language;
                applyCopy(msg.language);
            }
        });

        document.getElementById('applyBtn').addEventListener('click', () => {
            vscode.postMessage({
                type: 'apply',
                language: select.value,
                dontShowAgain: dontShowCheckbox ? dontShowCheckbox.checked : undefined,
            });
        });

        document.getElementById('closeBtn').addEventListener('click', () => {
            vscode.postMessage({
                type: 'close',
                dontShowAgain: dontShowCheckbox ? dontShowCheckbox.checked : undefined,
            });
        });

        document.getElementById('bannerLink').addEventListener('click', (event) => {
            event.preventDefault();
            vscode.postMessage({ type: 'openExternal', url: ${JSON.stringify(LOCALIZATION_README_URL)} });
        });

        document.getElementById('disclaimerLink').addEventListener('click', (event) => {
            event.preventDefault();
            vscode.postMessage({ type: 'openExternal', url: ${JSON.stringify(LOCALIZATION_ISSUES_URL)} });
        });
    </script>
</body>
</html>`;
}
