// Pure, host-agnostic localization runtime, language metadata, and startup popup copy
// for the XLIDE WebView2 editor and Object Browser surfaces.
//
// All enumerated lists of languages are strictly sorted A to Z by the English spelling
// of the language name (Bengali .. Vietnamese).

export const XLIDE_LANGUAGE_VALUES = [
  "bn",
  "arz",
  "en",
  "fr",
  "de",
  "ha",
  "he",
  "hi",
  "id",
  "it",
  "ja",
  "ko",
  "zh-cn",
  "zh-tw",
  "mr",
  "pcm",
  "pt-br",
  "ru",
  "es",
  "ar",
  "sw",
  "te",
  "ur",
  "vi",
] as const;

export type XlideLanguage = (typeof XLIDE_LANGUAGE_VALUES)[number];

export interface XlideLanguageOption {
  readonly code: XlideLanguage;
  /** English spelling of the language name (strictly A to Z across XLIDE_LANGUAGE_OPTIONS). */
  readonly label: string;
  /** Native + English display label shown in language dropdowns. */
  readonly nativeLabel: string;
  readonly dir: "ltr" | "rtl";
}

export const XLIDE_LANGUAGE_OPTIONS: readonly XlideLanguageOption[] = [
  { code: "bn", label: "Bengali", nativeLabel: "বাংলা (Bengali)", dir: "ltr" },
  {
    code: "arz",
    label: "Egyptian Arabic",
    nativeLabel: "العربية المصرية · Egyptian Arabic",
    dir: "rtl",
  },
  { code: "en", label: "English", nativeLabel: "English", dir: "ltr" },
  { code: "fr", label: "French", nativeLabel: "Français (French)", dir: "ltr" },
  { code: "de", label: "German", nativeLabel: "Deutsch (German)", dir: "ltr" },
  { code: "ha", label: "Hausa", nativeLabel: "Hausa", dir: "ltr" },
  { code: "he", label: "Hebrew", nativeLabel: "עברית · Hebrew", dir: "rtl" },
  { code: "hi", label: "Hindi", nativeLabel: "हिन्दी (Hindi)", dir: "ltr" },
  { code: "id", label: "Indonesian", nativeLabel: "Bahasa Indonesia (Indonesian)", dir: "ltr" },
  { code: "it", label: "Italian", nativeLabel: "Italiano (Italian)", dir: "ltr" },
  { code: "ja", label: "Japanese", nativeLabel: "日本語 (Japanese)", dir: "ltr" },
  { code: "ko", label: "Korean", nativeLabel: "한국어 (Korean)", dir: "ltr" },
  {
    code: "zh-cn",
    label: "Mandarin Chinese (Simplified)",
    nativeLabel: "简体中文 (Mandarin Chinese, Simplified)",
    dir: "ltr",
  },
  {
    code: "zh-tw",
    label: "Mandarin Chinese (Traditional)",
    nativeLabel: "繁體中文 (Mandarin Chinese, Traditional)",
    dir: "ltr",
  },
  { code: "mr", label: "Marathi", nativeLabel: "मराठी (Marathi)", dir: "ltr" },
  { code: "pcm", label: "Nigerian Pidgin", nativeLabel: "Naijá (Nigerian Pidgin)", dir: "ltr" },
  { code: "pt-br", label: "Portuguese", nativeLabel: "Português, Brasil (Portuguese)", dir: "ltr" },
  { code: "ru", label: "Russian", nativeLabel: "Русский (Russian)", dir: "ltr" },
  { code: "es", label: "Spanish", nativeLabel: "Español (Spanish)", dir: "ltr" },
  {
    code: "ar",
    label: "Standard Arabic",
    nativeLabel: "العربية الفصحى · Standard Arabic",
    dir: "rtl",
  },
  { code: "sw", label: "Swahili", nativeLabel: "Kiswahili (Swahili)", dir: "ltr" },
  { code: "te", label: "Telugu", nativeLabel: "తెలుగు (Telugu)", dir: "ltr" },
  { code: "ur", label: "Urdu", nativeLabel: "اردو · Urdu", dir: "rtl" },
  { code: "vi", label: "Vietnamese", nativeLabel: "Tiếng Việt (Vietnamese)", dir: "ltr" },
];

export const DEFAULT_XLIDE_LANGUAGE: XlideLanguage = "en";

export const LOCALIZATION_README_URL =
  "https://github.com/WilliamSmithEdward/xlide_vbide/blob/main/locales/README.md";
export const LOCALIZATION_ISSUES_URL = "https://github.com/WilliamSmithEdward/xlide_vbide/issues";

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
  bn: {
    title: "XLIDE ভাষা নির্বাচন",
    bannerBefore:
      "XLIDE সক্রিয়ভাবে বহুভাষিক সহায়তা তৈরি করছে! আপনি অবদান রাখতে চাইলে অনুগ্রহ করে দেখুন ",
    bannerLinkText: "locales/README.md",
    bannerAfter: "।",
    languageLabel: "ভাষা",
    dontShowAgain: "এটি আর দেখাবেন না",
    applyButton: "প্রয়োগ করুন",
    closeButton: "বন্ধ করুন",
    disclaimerBefore:
      "ইংরেজি ব্যতীত অন্যান্য ভাষা সম্পূর্ণরূপে AI দ্বারা তৈরি করা হয়েছে। কোনো ভুল চোখে পড়লে অনুগ্রহ করে Issue খুলুন: ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: "।",
  },
  arz: {
    title: "لغة XLIDE",
    bannerBefore: "XLIDE بيطور دلوقتي دعم اللغات والترجمة! لو حابب تشارك معانا، شوف ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "اللغة",
    dontShowAgain: "ماتظهرش الرسالة دي تاني",
    applyButton: "تطبيق",
    closeButton: "قفل",
    disclaimerBefore:
      "كل اللغات غير الإنجليزي متولدة بالكامل بالذكاء الاصطناعي. لو لقيت أي حاجة مش مظبوطة، ياريت تفتح Issue على ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  en: {
    title: "XLIDE Language",
    bannerBefore:
      "XLIDE is now actively developing localization support! If you would like to contribute, please see ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "Language",
    dontShowAgain: "Don't show this again",
    applyButton: "Apply",
    closeButton: "Close",
    disclaimerBefore:
      "Non-English language has been fully AI generated. If you see something that is not correct please file an issue at ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  fr: {
    title: "Langue de XLIDE",
    bannerBefore:
      "XLIDE développe activement la prise en charge multilingue ! Si vous souhaitez contribuer, veuillez consulter ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "Langue",
    dontShowAgain: "Ne plus afficher ce message",
    applyButton: "Appliquer",
    closeButton: "Fermer",
    disclaimerBefore:
      "Les traductions hors anglais ont été entièrement générées par IA. Si vous remarquez une erreur, veuillez ouvrir un ticket sur ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  de: {
    title: "XLIDE-Sprache",
    bannerBefore:
      "XLIDE entwickelt aktiv Unterstützung für mehrere Sprachen! Wenn Sie mitwirken möchten, lesen Sie bitte ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "Sprache",
    dontShowAgain: "Nicht mehr anzeigen",
    applyButton: "Übernehmen",
    closeButton: "Schließen",
    disclaimerBefore:
      "Nicht-englische Übersetzungen wurden vollständig KI-generiert. Wenn Ihnen ein Fehler auffällt, melden Sie bitte ein Issue unter ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  ha: {
    title: "Harshen XLIDE",
    bannerBefore:
      "XLIDE yana ci gaba da haɓaka tallafin harsuna daban-daban! Idan kuna son bayar da gudummawa, don Allah a duba ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "Harshe",
    dontShowAgain: "Kada a sake nuna wannan",
    applyButton: "Aiwatar",
    closeButton: "Rufe",
    disclaimerBefore:
      "Dukkan harsunan da ba Turanci ba an samar da su ne gaba ɗaya ta hanyar AI. Idan kun ga wani kuskure, don Allah a buɗe Issue a ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  he: {
    title: "שפת הממשק של XLIDE",
    bannerBefore: "ב-XLIDE מפתחים כעת תמיכה בריבוי שפות! אם ברצונכם לתרום לתרגום, אנא עיינו ב-",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "שפה",
    dontShowAgain: "אל תציג הודעה זו שוב",
    applyButton: "החל",
    closeButton: "סגור",
    disclaimerBefore:
      "כל השפות מלבד אנגלית תורגמו במלואן באמצעות בינה מלאכותית (AI). אם נתקלתם באי-דיוק, אנא פתחו Issue ב-",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  hi: {
    title: "XLIDE भाषा सेटिंग",
    bannerBefore:
      "XLIDE सक्रिय रूप से स्थानीयकरण (localization) सहायता विकसित कर रहा है! यदि आप योगदान देना चाहते हैं, तो कृपया ",
    bannerLinkText: "locales/README.md",
    bannerAfter: " देखें।",
    languageLabel: "भाषा",
    dontShowAgain: "इसे दोबारा न दिखाएँ",
    applyButton: "लागू करें",
    closeButton: "बंद करें",
    disclaimerBefore:
      "अंग्रेज़ी के अलावा अन्य भाषाएँ पूरी तरह से AI द्वारा जनरेट की गई हैं। यदि आपको कोई त्रुटि दिखे, तो कृपया यहाँ Issue दर्ज करें: ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: "।",
  },
  id: {
    title: "Bahasa XLIDE",
    bannerBefore:
      "XLIDE sedang aktif mengembangkan dukungan pelokalan! Jika Anda ingin berkontribusi, silakan lihat ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "Bahasa",
    dontShowAgain: "Jangan tampilkan ini lagi",
    applyButton: "Terapkan",
    closeButton: "Tutup",
    disclaimerBefore:
      "Bahasa selain bahasa Inggris sepenuhnya dibuat oleh AI. Jika Anda menemukan sesuatu yang kurang tepat, silakan buat issue di ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  it: {
    title: "Lingua di XLIDE",
    bannerBefore:
      "XLIDE sta sviluppando attivamente il supporto per la localizzazione! Se desideri contribuire, consulta ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "Lingua",
    dontShowAgain: "Non mostrare più",
    applyButton: "Applica",
    closeButton: "Chiudi",
    disclaimerBefore:
      "Le traduzioni non in inglese sono state interamente generate tramite IA. Se noti qualcosa di non corretto, apri una issue su ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  ja: {
    title: "XLIDE の言語設定",
    bannerBefore: "XLIDE では多言語対応を積極的に開発しています。翻訳へのご協力については ",
    bannerLinkText: "locales/README.md",
    bannerAfter: " をご覧ください。",
    languageLabel: "言語",
    dontShowAgain: "次回から表示しない",
    applyButton: "適用",
    closeButton: "閉じる",
    disclaimerBefore:
      "英語以外の翻訳は AI により生成されています (日本語はレビュー済みです)。誤りや不自然な表現を見つけた場合は、",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: " に Issue を起票してください。",
  },
  ko: {
    title: "XLIDE 언어 설정",
    bannerBefore:
      "XLIDE는 현재 다국어 현지화 지원을 활발히 개발하고 있습니다! 기여에 관심이 있으시다면 ",
    bannerLinkText: "locales/README.md",
    bannerAfter: " 문서를 참고해 주세요.",
    languageLabel: "언어",
    dontShowAgain: "다시 표시하지 않음",
    applyButton: "적용",
    closeButton: "닫기",
    disclaimerBefore:
      "영어 이외의 언어는 모두 AI로 생성되었습니다. 어색하거나 잘못된 번역을 발견하시면 ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: " 저장소에 Issue를 등록해 주세요.",
  },
  "zh-cn": {
    title: "XLIDE 语言设置",
    bannerBefore: "XLIDE 正在积极开发多语言本地化支持！如果您愿意参与贡献，请参阅 ",
    bannerLinkText: "locales/README.md",
    bannerAfter: "。",
    languageLabel: "语言",
    dontShowAgain: "不再显示此提示",
    applyButton: "应用",
    closeButton: "关闭",
    disclaimerBefore: "非英语语言包均由 AI 自动生成。如果您发现任何不准确之处，请在 ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: " 提交 Issue。",
  },
  "zh-tw": {
    title: "XLIDE 語言設定",
    bannerBefore: "XLIDE 正在積極開發多語言在地化支援！如果您願意參與貢獻，請參閱 ",
    bannerLinkText: "locales/README.md",
    bannerAfter: "。",
    languageLabel: "語言",
    dontShowAgain: "不再顯示此提示",
    applyButton: "套用",
    closeButton: "關閉",
    disclaimerBefore: "非英語語言包均由 AI 自動產生。如果您發現任何不準確之處，請在 ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: " 提交 Issue。",
  },
  mr: {
    title: "XLIDE भाषा सेटिंग",
    bannerBefore:
      "XLIDE सध्या स्थानिकीकरण (localization) सुविधा सक्रियपणे विकसित करत आहे! तुम्हाला योगदान द्यायचे असल्यास कृपया पहा ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "भाषा",
    dontShowAgain: "हे पुन्हा दाखवू नका",
    applyButton: "लागू करा",
    closeButton: "बंद करा",
    disclaimerBefore:
      "इंग्रजीव्यतिरिक्त इतर भाषा पूर्णपणे AI द्वारे तयार केल्या गेल्या आहेत. काही चूक आढळल्यास कृपया येथे Issue नोंदवा: ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  pcm: {
    title: "XLIDE Language",
    bannerBefore:
      "XLIDE dey actively build support for different languages! If you wan join hand contribute, abeg check ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "Language",
    dontShowAgain: "No show dis message again",
    applyButton: "Apply",
    closeButton: "Close",
    disclaimerBefore:
      "Every language wey no be English na AI generate am complete. If you see anything wey no correct, abeg open issue for ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  "pt-br": {
    title: "Idioma do XLIDE",
    bannerBefore:
      "O XLIDE está desenvolvendo ativamente suporte a localização! Se você quiser contribuir, consulte ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "Idioma",
    dontShowAgain: "Não mostrar novamente",
    applyButton: "Aplicar",
    closeButton: "Fechar",
    disclaimerBefore:
      "Os idiomas diferentes do inglês foram totalmente gerados por IA. Se você encontrar algo incorreto, abra uma issue em ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  ru: {
    title: "Язык XLIDE",
    bannerBefore:
      "XLIDE активно развивает поддержку локализации! Если вы хотите помочь с переводом, загляните в ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "Язык",
    dontShowAgain: "Больше не показывать",
    applyButton: "Применить",
    closeButton: "Закрыть",
    disclaimerBefore:
      "Переводы на все языки, кроме английского, полностью сгенерированы ИИ. Если вы заметили неточность, пожалуйста, создайте issue в ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  es: {
    title: "Idioma de XLIDE",
    bannerBefore:
      "¡XLIDE está desarrollando activamente soporte de localización! Si deseas contribuir, consulta ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "Idioma",
    dontShowAgain: "No volver a mostrar esto",
    applyButton: "Aplicar",
    closeButton: "Cerrar",
    disclaimerBefore:
      "Los idiomas distintos del inglés han sido generados íntegramente por IA. Si observas algo incorrecto, abre un issue en ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  ar: {
    title: "لغة XLIDE",
    bannerBefore:
      "تعمل XLIDE حاليًا على تطوير دعم الترجمة وتعدد اللغات! إذا كنت ترغب في المساهمة، يرجى الاطلاع على ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "اللغة",
    dontShowAgain: "عدم إظهار هذه الرسالة مرة أخرى",
    applyButton: "تطبيق",
    closeButton: "إغلاق",
    disclaimerBefore:
      "تم إنشاء اللغات غير الإنجليزية بالكامل بواسطة الذكاء الاصطناعي. إذا لاحظت أي خطأ، يرجى فتح بلاغ (Issue) في ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  sw: {
    title: "Lugha ya XLIDE",
    bannerBefore:
      "XLIDE inaendelea kutengeneza usaidizi wa lugha mbalimbali! Ikiwa ungependa kuchangia, tafadhali angalia ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "Lugha",
    dontShowAgain: "Usionyeshe tena ujumbe huu",
    applyButton: "Tumia",
    closeButton: "Funga",
    disclaimerBefore:
      "Lugha zisizo za Kiingereza zimetafsiriwa kikamilifu na AI. Ukiona kitu ambacho si sahihi, tafadhali fungua suala (issue) kwenye ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  te: {
    title: "XLIDE భాషా ఎంపిక",
    bannerBefore: "XLIDE ప్రస్తుతం బహుళ భాషా మద్దతును చురుకుగా అభివృద్ధి చేస్తోంది! మీరు తోడ్పడాలనుకుంటే దయచేసి చూడండి ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "భాష",
    dontShowAgain: "దీన్ని మళ్లీ చూపవద్దు",
    applyButton: "వర్తింపజేయి",
    closeButton: "మూసివేయి",
    disclaimerBefore:
      "ఇంగ్లీష్ మినహా ఇతర భాషలన్నీ పూర్తిగా AI ద్వారా రూపొందించబడ్డాయి. ఏదైనా తప్పు కనిపిస్తే దయచేసి ఇక్కడ Issue తెరవండి: ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
  ur: {
    title: "XLIDE زبان کی ترتیبات",
    bannerBefore:
      "XLIDE میں کثیر لسانی معاونت پر تیزی سے کام جاری ہے! اگر آپ حصہ ڈالنا چاہتے ہیں تو براہ کرم دیکھیں ",
    bannerLinkText: "locales/README.md",
    bannerAfter: "۔",
    languageLabel: "زبان",
    dontShowAgain: "یہ دوبارہ نہ دکھائیں",
    applyButton: "لاگو کریں",
    closeButton: "بند کریں",
    disclaimerBefore:
      "انگریزی کے علاوہ دیگر تمام زبانیں مکمل طور پر AI سے تیار کی گئی ہیں۔ اگر آپ کو کوئی غلطی نظر آئے تو براہ کرم یہاں Issue درج کریں: ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: "۔",
  },
  vi: {
    title: "Ngôn ngữ XLIDE",
    bannerBefore:
      "XLIDE đang tích cực phát triển hỗ trợ đa ngôn ngữ! Nếu bạn muốn đóng góp, vui lòng xem ",
    bannerLinkText: "locales/README.md",
    bannerAfter: ".",
    languageLabel: "Ngôn ngữ",
    dontShowAgain: "Không hiển thị lại thông báo này",
    applyButton: "Áp dụng",
    closeButton: "Đóng",
    disclaimerBefore:
      "Các ngôn ngữ ngoài tiếng Anh được tạo hoàn toàn bằng AI. Nếu bạn phát hiện nội dung chưa chính xác, vui lòng tạo issue tại ",
    disclaimerLinkText: "WilliamSmithEdward/xlide_vbide",
    disclaimerAfter: ".",
  },
};

const REGIONAL_LANGUAGE_ALIASES: Readonly<Record<string, XlideLanguage>> = Object.freeze(
  Object.assign(Object.create(null) as Record<string, XlideLanguage>, {
    zh: "zh-cn",
    "zh-hans": "zh-cn",
    "zh-sg": "zh-cn",
    "zh-hant": "zh-tw",
    "zh-hk": "zh-tw",
    "zh-mo": "zh-tw",
    pt: "pt-br",
    "pt-pt": "pt-br",
    "ar-eg": "arz",
    "arz-eg": "arz",
    in: "id",
    "in-id": "id",
    iw: "he",
    "iw-il": "he",
    "pcm-ng": "pcm",
  }),
);

const RTL_PRIMARY_SUBTAGS = new Set(["ar", "arz", "ur", "fa", "he"]);

/** Returns `'rtl'` for right-to-left BCP-47 language codes (`ar`, `arz`, `he`, `ur`) and `'ltr'` otherwise. */
export function textDirectionForLanguage(code: string | undefined): "ltr" | "rtl" {
  if (typeof code !== "string") {
    return "ltr";
  }
  const normalized = code.trim().toLowerCase().replace(/_/g, "-");
  const primary = normalized.split("-")[0];
  return RTL_PRIMARY_SUBTAGS.has(normalized) ||
    (primary !== undefined && RTL_PRIMARY_SUBTAGS.has(primary))
    ? "rtl"
    : "ltr";
}

/** Normalizes any raw value to one of the 24 XLIDE language codes, falling back to `'en'`. */
export function normalizeXlideLanguage(value: unknown): XlideLanguage {
  const configured = normalizeConfiguredLanguage(value);
  return configured || DEFAULT_XLIDE_LANGUAGE;
}

/**
 * Normalizes a stored `settings.language` value: returns `""` when unset/unsupported so
 * "not explicitly chosen yet" stays distinct from an explicit `"en"` choice.
 */
export function normalizeConfiguredLanguage(value: unknown): XlideLanguage | "" {
  if (typeof value !== "string") {
    return "";
  }
  const lower = value.trim().toLowerCase().replace(/_/g, "-");
  if (!lower) {
    return "";
  }
  const available = XLIDE_LANGUAGE_VALUES as readonly string[];
  if (available.includes(lower)) {
    return lower as XlideLanguage;
  }
  if (Object.hasOwn(REGIONAL_LANGUAGE_ALIASES, lower)) {
    return REGIONAL_LANGUAGE_ALIASES[lower]!;
  }
  if (lower.startsWith("zh-hans-") || lower.startsWith("zh-cn") || lower.startsWith("zh-sg")) {
    return "zh-cn";
  }
  if (
    lower.startsWith("zh-hant-") ||
    lower.startsWith("zh-tw") ||
    lower.startsWith("zh-hk") ||
    lower.startsWith("zh-mo")
  ) {
    return "zh-tw";
  }
  if (lower.startsWith("ar-eg-") || lower.startsWith("arz-")) {
    return "arz";
  }
  if (lower.startsWith("pt-")) {
    return "pt-br";
  }
  const primary = lower.split("-")[0];
  if (primary && available.includes(primary)) {
    return primary as XlideLanguage;
  }
  if (primary && Object.hasOwn(REGIONAL_LANGUAGE_ALIASES, primary)) {
    return REGIONAL_LANGUAGE_ALIASES[primary]!;
  }
  return "";
}

/**
 * Detects the best available XLIDE language matching an Office or OS BCP-47 locale tag,
 * falling back to `'en'` when no shipped language pack matches.
 */
export function detectPreferredXlideLanguage(hostOrOsLanguage: string | undefined): XlideLanguage {
  return normalizeConfiguredLanguage(hostOrOsLanguage) || DEFAULT_XLIDE_LANGUAGE;
}

/**
 * Resolves the initial dropdown language for the startup language picker:
 * uses the user's explicitly configured `language` setting when present,
 * otherwise detects the Office / OS language, falling back to `'en'`.
 */
export function resolveInitialPopupLanguage(
  explicitConfigured: unknown,
  detectedHostLanguage: string | undefined,
): XlideLanguage {
  const explicit = normalizeConfiguredLanguage(explicitConfigured);
  if (explicit) {
    return explicit;
  }
  return detectPreferredXlideLanguage(detectedHostLanguage);
}

type UiMessageParams = Readonly<Record<string, string | number | boolean | null | undefined>>;

interface UiLocaleCatalogValidationIssue {
  kind: "unknown-key" | "placeholder-mismatch" | "malformed-placeholder" | "empty-template";
  key: string;
  missingPlaceholders?: string[];
  extraPlaceholders?: string[];
}

const PLACEHOLDER_RE = /\{([A-Za-z_][A-Za-z0-9_]*)\}/g;

const canonicalUiMessages = new Map<string, string>();
let activeUiOverrides: Map<string, string> | null = null;
let activeUiLanguage: XlideLanguage = DEFAULT_XLIDE_LANGUAGE;
let pseudolocaleEnabled = false;
let cachedLocaleCollator: { lang: XlideLanguage; collator: Intl.Collator } | null = null;
let cachedPluralRules: { lang: XlideLanguage; rules: Intl.PluralRules } | null = null;

/**
 * Toggles test-only pseudolocalization (`⟪...⟫` wrapping around every `uiT(...)` return)
 * and fires `onDidChangeUiLanguage` so the live DOM re-renders for completeness auditing.
 */
export function setPseudolocaleEnabled(enabled: boolean): void {
  if (pseudolocaleEnabled === enabled) {
    return;
  }
  pseudolocaleEnabled = enabled;
  notifyUiLanguageChanged();
}

export function isPseudolocaleEnabled(): boolean {
  return pseudolocaleEnabled;
}

type UiLanguageChangeListener = (language: XlideLanguage) => void;
const uiLanguageChangeListeners = new Set<UiLanguageChangeListener>();

/** Subscribes to post-catalog-apply UI language changes. */
export function onDidChangeUiLanguage(listener: UiLanguageChangeListener): () => void {
  uiLanguageChangeListeners.add(listener);
  return () => {
    uiLanguageChangeListeners.delete(listener);
  };
}

/** Fires all registered `onDidChangeUiLanguage` listeners for the active language. */
function notifyUiLanguageChanged(): void {
  const lang = activeUiLanguage;
  for (const listener of [...uiLanguageChangeListeners]) {
    listener(lang);
  }
}

/** Registers canonical English (`en`) UI templates. */
export function registerCanonicalUiMessages(entries: Readonly<Record<string, string>>): void {
  for (const [key, template] of Object.entries(entries)) {
    canonicalUiMessages.set(key, template);
  }
}

/** Injects a localized UI message catalog (or `null` to restore canonical English). */
export function setUiMessages(
  catalog: Readonly<Record<string, string>> | null,
  language: XlideLanguage = DEFAULT_XLIDE_LANGUAGE,
): void {
  if (!catalog || language === DEFAULT_XLIDE_LANGUAGE) {
    activeUiOverrides = null;
    activeUiLanguage = DEFAULT_XLIDE_LANGUAGE;
    return;
  }
  const map = new Map<string, string>();
  for (const [key, value] of Object.entries(catalog)) {
    if (typeof value === "string" && value.length > 0) {
      map.set(key, value);
    }
  }
  activeUiOverrides = map;
  activeUiLanguage = language;
}

/** Restores the default canonical English (`en`) UI catalog. */
export function resetUiMessages(): void {
  activeUiOverrides = null;
  activeUiLanguage = DEFAULT_XLIDE_LANGUAGE;
}

export function getActiveUiLanguage(): XlideLanguage {
  return activeUiLanguage;
}

export function extractUiPlaceholders(template: string): Set<string> {
  const found = new Set<string>();
  PLACEHOLDER_RE.lastIndex = 0;
  let match: RegExpExecArray | null;
  while ((match = PLACEHOLDER_RE.exec(template)) !== null) {
    found.add(match[1]!);
  }
  return found;
}

/**
 * Returns the canonical English template for a UI key without pseudolocale wrapping.
 * Useful for cross-locale search indexes so users can search by English command names too.
 */
export function uiEn(key: string): string {
  return canonicalUiMessages.get(key) ?? "";
}

/**
 * Translates a UI message key using the active UI locale catalog with per-key
 * `en` fallback and named `{placeholder}` interpolation.
 */
export function uiT(key: string, params?: UiMessageParams): string {
  const template = activeUiOverrides?.get(key) ?? canonicalUiMessages.get(key) ?? key;
  const formatted = !params
    ? template
    : template.replace(PLACEHOLDER_RE, (whole, name: string) =>
        Object.prototype.hasOwnProperty.call(params, name) &&
        params[name] !== undefined &&
        params[name] !== null
          ? String(params[name])
          : whole,
      );
  if (!pseudolocaleEnabled) {
    return formatted;
  }
  // Strip any inner markers from nested uiT(...) params so every translated span is a clean
  // flat `⟪...⟫` marker; any text left outside `⟪...⟫` in the DOM is immediately detectable.
  return `⟪${formatted.replace(/[⟪⟫]/g, "")}⟫`;
}

export function validateUiLocaleCatalog(
  catalog: Readonly<Record<string, string>>,
): UiLocaleCatalogValidationIssue[] {
  const issues: UiLocaleCatalogValidationIssue[] = [];
  for (const [key, value] of Object.entries(catalog)) {
    const canonical = canonicalUiMessages.get(key);
    if (canonical === undefined) {
      issues.push({ kind: "unknown-key", key });
      continue;
    }
    if (typeof value !== "string" || value.trim().length === 0) {
      issues.push({ kind: "empty-template", key });
      continue;
    }
    const stripped = value.replace(/\$\{\d+:[^}]+\}/g, "").replace(PLACEHOLDER_RE, "");
    if (stripped.includes("{") || stripped.includes("}")) {
      issues.push({ kind: "malformed-placeholder", key });
    }
    const expected = extractUiPlaceholders(canonical);
    const actual = extractUiPlaceholders(value);
    const missing = [...expected].filter((name) => !actual.has(name)).sort();
    const extra = [...actual].filter((name) => !expected.has(name)).sort();
    if (missing.length > 0 || extra.length > 0) {
      issues.push({
        kind: "placeholder-mismatch",
        key,
        ...(missing.length > 0 ? { missingPlaceholders: missing } : {}),
        ...(extra.length > 0 ? { extraPlaceholders: extra } : {}),
      });
    }
  }
  return issues;
}

/** Updates `<html lang="..." dir="ltr|rtl">` when running inside a browser document. */
export function applyDocumentLanguageDirection(language: XlideLanguage): void {
  if (typeof document === "undefined" || !document.documentElement) {
    return;
  }
  document.documentElement.lang = language;
  document.documentElement.dir = textDirectionForLanguage(language);
}

const fetchedCatalogCache = new Map<XlideLanguage, Readonly<Record<string, string>>>();
const inFlightCatalogFetches = new Map<
  XlideLanguage,
  Promise<Readonly<Record<string, string>> | null>
>();
let loadSequence = 0;

/**
 * Loads `./locales/ui.<lang>.json` (when non-English), applies it to the UI runtime,
 * updates `<html lang dir>`, and notifies all `onDidChangeUiLanguage` listeners.
 */
export async function loadAndApplyUiLanguage(rawLanguage: unknown): Promise<XlideLanguage> {
  const target = normalizeXlideLanguage(rawLanguage);

  // Fast-path no-op when repeated settings echoes (for example Ctrl+Wheel zoom) arrive while
  // the requested language is already loaded and no later language switch is in flight.
  if (
    inFlightCatalogFetches.size === 0 &&
    target === activeUiLanguage &&
    (target === DEFAULT_XLIDE_LANGUAGE
      ? activeUiOverrides === null
      : activeUiOverrides !== null && activeUiOverrides.size > 0)
  ) {
    applyDocumentLanguageDirection(target);
    return target;
  }

  const seq = ++loadSequence;

  if (target === DEFAULT_XLIDE_LANGUAGE) {
    const changed = activeUiLanguage !== DEFAULT_XLIDE_LANGUAGE || activeUiOverrides !== null;
    setUiMessages(null, DEFAULT_XLIDE_LANGUAGE);
    applyDocumentLanguageDirection(DEFAULT_XLIDE_LANGUAGE);
    if (changed) {
      notifyUiLanguageChanged();
    }
    return DEFAULT_XLIDE_LANGUAGE;
  }

  let catalog = fetchedCatalogCache.get(target) ?? null;
  if (!catalog && typeof fetch === "function" && typeof document !== "undefined") {
    let pending = inFlightCatalogFetches.get(target);
    if (!pending) {
      pending = (async () => {
        try {
          const url = new URL(`./locales/ui.${target}.json`, document.baseURI).toString();
          const response = await fetch(url);
          if (response.ok) {
            const parsed = (await response.json()) as unknown;
            if (parsed && typeof parsed === "object" && !Array.isArray(parsed)) {
              const clean = Object.create(null) as Record<string, string>;
              for (const [key, val] of Object.entries(parsed as Record<string, unknown>)) {
                if (typeof val === "string" && val.length > 0) {
                  clean[key] = val;
                }
              }
              fetchedCatalogCache.set(target, clean);
              return clean;
            }
          }
        } catch {
          // Fall back cleanly to canonical English templates if the pack cannot be fetched.
        } finally {
          inFlightCatalogFetches.delete(target);
        }
        return null;
      })();
      inFlightCatalogFetches.set(target, pending);
    }
    catalog = await pending;
  }

  if (seq !== loadSequence) {
    return activeUiLanguage;
  }

  if (!catalog) {
    // Keep activeUiOverrides null and document direction LTR when a non-English catalog could
    // not be loaded, so English fallback copy never renders RTL and a subsequent retry fires
    // notifyUiLanguageChanged().
    const changed = activeUiLanguage !== DEFAULT_XLIDE_LANGUAGE || activeUiOverrides !== null;
    setUiMessages(null, DEFAULT_XLIDE_LANGUAGE);
    applyDocumentLanguageDirection(DEFAULT_XLIDE_LANGUAGE);
    if (changed) {
      notifyUiLanguageChanged();
    }
    return DEFAULT_XLIDE_LANGUAGE;
  }

  const changed =
    activeUiLanguage !== target || activeUiOverrides === null || activeUiOverrides.size === 0;
  setUiMessages(catalog, target);
  applyDocumentLanguageDirection(target);
  if (changed) {
    notifyUiLanguageChanged();
  }
  return target;
}

/**
 * True while a CJK or dead-key IME composition is active so custom `keydown` handlers let the
 * IME own Enter, Escape, arrows, and shortcut keys instead of prematurely committing or closing UI.
 */
export function isImeComposing(event: KeyboardEvent): boolean {
  return event.isComposing || event.keyCode === 229;
}

/** Formats a number using XLIDE's active UI language rather than the host OS locale. */
export function formatLocaleNumber(value: number): string {
  try {
    return value.toLocaleString(activeUiLanguage);
  } catch {
    return value.toLocaleString();
  }
}

/** Formats a time using XLIDE's active UI language rather than the host OS locale. */
export function formatLocaleTime(date: Date, options?: Intl.DateTimeFormatOptions): string {
  try {
    return date.toLocaleTimeString(activeUiLanguage, options);
  } catch {
    return date.toLocaleTimeString(undefined, options);
  }
}

/** Formats a date using XLIDE's active UI language rather than the host OS locale. */
export function formatLocaleDate(date: Date, options?: Intl.DateTimeFormatOptions): string {
  try {
    return date.toLocaleDateString(activeUiLanguage, options);
  } catch {
    return date.toLocaleDateString(undefined, options);
  }
}

/** Formats a date and time using XLIDE's active UI language rather than the host OS locale. */
export function formatLocaleDateTime(date: Date, options?: Intl.DateTimeFormatOptions): string {
  try {
    return date.toLocaleString(activeUiLanguage, options);
  } catch {
    return date.toLocaleString(undefined, options);
  }
}

/** Returns a cached base-sensitivity `Intl.Collator` bound to XLIDE's active UI language. */
export function getLocaleCollator(): Intl.Collator {
  if (!cachedLocaleCollator || cachedLocaleCollator.lang !== activeUiLanguage) {
    let collator: Intl.Collator;
    try {
      collator = new Intl.Collator(activeUiLanguage, { sensitivity: "base" });
    } catch {
      collator = new Intl.Collator(undefined, { sensitivity: "base" });
    }
    cachedLocaleCollator = { lang: activeUiLanguage, collator };
  }
  return cachedLocaleCollator.collator;
}

/** Case-insensitive string comparison using XLIDE's active UI language collator. */
export function compareLocaleStrings(left: string, right: string): number {
  return getLocaleCollator().compare(left, right);
}

let cachedNumericCollator: { lang: XlideLanguage; collator: Intl.Collator } | null = null;

/** Case-insensitive numeric string comparison using XLIDE's active UI language collator. */
export function compareLocaleStringsNumeric(left: string, right: string): number {
  if (!cachedNumericCollator || cachedNumericCollator.lang !== activeUiLanguage) {
    let collator: Intl.Collator;
    try {
      collator = new Intl.Collator(activeUiLanguage, { numeric: true, sensitivity: "base" });
    } catch {
      collator = new Intl.Collator(undefined, { numeric: true, sensitivity: "base" });
    }
    cachedNumericCollator = { lang: activeUiLanguage, collator };
  }
  return cachedNumericCollator.collator.compare(left, right);
}

/**
 * Selects singular (`oneKey`) or plural (`otherKey`) according to `Intl.PluralRules` for
 * XLIDE's active UI language, interpolating `{count}` plus any extra params.
 */
export function uiTPlural(
  oneKey: string,
  otherKey: string,
  count: number,
  params?: UiMessageParams,
): string {
  let category: Intl.LDMLPluralRule;
  try {
    if (!cachedPluralRules || cachedPluralRules.lang !== activeUiLanguage) {
      cachedPluralRules = {
        lang: activeUiLanguage,
        rules: new Intl.PluralRules(activeUiLanguage),
      };
    }
    category = cachedPluralRules.rules.select(Math.abs(count));
  } catch {
    category = Math.abs(count) === 1 ? "one" : "other";
  }
  return uiT(category === "one" ? oneKey : otherKey, { count, ...params });
}
