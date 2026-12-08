/**
 * TranslateFlow languages: the languages Google Translate supports, with their codes, and helpers
 * that accept a code or an English name ("es", "Spanish", "zh", "iw"...).
 */

const LANGUAGES = [
  ['af', 'Afrikaans'], ['sq', 'Albanian'], ['am', 'Amharic'], ['ar', 'Arabic'], ['hy', 'Armenian'],
  ['as', 'Assamese'], ['ay', 'Aymara'], ['az', 'Azerbaijani'], ['bm', 'Bambara'], ['eu', 'Basque'],
  ['be', 'Belarusian'], ['bn', 'Bengali'], ['bho', 'Bhojpuri'], ['bs', 'Bosnian'], ['bg', 'Bulgarian'],
  ['ca', 'Catalan'], ['ceb', 'Cebuano'], ['ny', 'Chichewa'], ['zh-CN', 'Chinese (Simplified)'],
  ['zh-TW', 'Chinese (Traditional)'], ['co', 'Corsican'], ['hr', 'Croatian'], ['cs', 'Czech'], ['da', 'Danish'],
  ['dv', 'Dhivehi'], ['doi', 'Dogri'], ['nl', 'Dutch'], ['en', 'English'], ['eo', 'Esperanto'], ['et', 'Estonian'],
  ['ee', 'Ewe'], ['tl', 'Filipino'], ['fi', 'Finnish'], ['fr', 'French'], ['fy', 'Frisian'], ['gl', 'Galician'],
  ['ka', 'Georgian'], ['de', 'German'], ['el', 'Greek'], ['gn', 'Guarani'], ['gu', 'Gujarati'],
  ['ht', 'Haitian Creole'], ['ha', 'Hausa'], ['haw', 'Hawaiian'], ['he', 'Hebrew'], ['hi', 'Hindi'],
  ['hmn', 'Hmong'], ['hu', 'Hungarian'], ['is', 'Icelandic'], ['ig', 'Igbo'], ['ilo', 'Ilocano'],
  ['id', 'Indonesian'], ['ga', 'Irish'], ['it', 'Italian'], ['ja', 'Japanese'], ['jv', 'Javanese'],
  ['kn', 'Kannada'], ['kk', 'Kazakh'], ['km', 'Khmer'], ['rw', 'Kinyarwanda'], ['gom', 'Konkani'],
  ['ko', 'Korean'], ['kri', 'Krio'], ['ku', 'Kurdish (Kurmanji)'], ['ckb', 'Kurdish (Sorani)'], ['ky', 'Kyrgyz'],
  ['lo', 'Lao'], ['la', 'Latin'], ['lv', 'Latvian'], ['ln', 'Lingala'], ['lt', 'Lithuanian'], ['lg', 'Luganda'],
  ['lb', 'Luxembourgish'], ['mk', 'Macedonian'], ['mai', 'Maithili'], ['mg', 'Malagasy'], ['ms', 'Malay'],
  ['ml', 'Malayalam'], ['mt', 'Maltese'], ['mi', 'Maori'], ['mr', 'Marathi'], ['mni-Mtei', 'Meiteilon (Manipuri)'],
  ['lus', 'Mizo'], ['mn', 'Mongolian'], ['my', 'Myanmar (Burmese)'], ['ne', 'Nepali'], ['no', 'Norwegian'],
  ['or', 'Odia (Oriya)'], ['om', 'Oromo'], ['ps', 'Pashto'], ['fa', 'Persian'], ['pl', 'Polish'],
  ['pt', 'Portuguese'], ['pa', 'Punjabi'], ['qu', 'Quechua'], ['ro', 'Romanian'], ['ru', 'Russian'],
  ['sm', 'Samoan'], ['sa', 'Sanskrit'], ['gd', 'Scots Gaelic'], ['nso', 'Sepedi'], ['sr', 'Serbian'],
  ['st', 'Sesotho'], ['sn', 'Shona'], ['sd', 'Sindhi'], ['si', 'Sinhala'], ['sk', 'Slovak'], ['sl', 'Slovenian'],
  ['so', 'Somali'], ['es', 'Spanish'], ['su', 'Sundanese'], ['sw', 'Swahili'], ['sv', 'Swedish'], ['tg', 'Tajik'],
  ['ta', 'Tamil'], ['tt', 'Tatar'], ['te', 'Telugu'], ['th', 'Thai'], ['ti', 'Tigrinya'], ['ts', 'Tsonga'],
  ['tr', 'Turkish'], ['tk', 'Turkmen'], ['ak', 'Twi'], ['uk', 'Ukrainian'], ['ur', 'Urdu'], ['ug', 'Uyghur'],
  ['uz', 'Uzbek'], ['vi', 'Vietnamese'], ['cy', 'Welsh'], ['xh', 'Xhosa'], ['yi', 'Yiddish'], ['yo', 'Yoruba'],
  ['zu', 'Zulu']
];

/** Other codes and names people use for the same languages. */
const LANGUAGE_ALIASES = {
  zh: 'zh-CN', 'zh-hans': 'zh-CN', 'zh-hant': 'zh-TW', chinese: 'zh-CN', iw: 'he', jw: 'jv', fil: 'tl',
  tagalog: 'tl', nb: 'no', 'pt-br': 'pt', 'pt-pt': 'pt', burmese: 'my', farsi: 'fa', mni: 'mni-Mtei'
};

/**
 * Lists the languages TranslateFlow offers as {code: name}: "Auto-detect" first (a source
 * language only), then every language sorted by name.
 */
function getSupportedLanguages() {
  const languages = { auto: 'Auto-detect' };
  LANGUAGES.forEach(language => {
    languages[language[0]] = language[1];
  });
  return { success: true, languages: languages };
}

/** A canonical language code for a code or English name, 'auto' when allowed, or null. */
function normalizeLanguage_(value, allowAuto) {
  const text = String(value === null || value === undefined ? '' : value).trim();
  if (!text) return null;
  const lower = text.toLowerCase();
  if (lower === 'auto' || lower === 'auto-detect' || lower === 'detect') return allowAuto ? 'auto' : null;
  for (let i = 0; i < LANGUAGES.length; i++) {
    if (LANGUAGES[i][0].toLowerCase() === lower || LANGUAGES[i][1].toLowerCase() === lower) return LANGUAGES[i][0];
  }
  if (Object.prototype.hasOwnProperty.call(LANGUAGE_ALIASES, lower)) return LANGUAGE_ALIASES[lower];
  const base = lower.split(/[-_]/)[0];
  if (base !== lower) return normalizeLanguage_(base, allowAuto);
  return null;
}

/** The English name of a language code ("Auto-detect" for 'auto'). */
function languageName_(code) {
  if (code === 'auto') return 'Auto-detect';
  for (let i = 0; i < LANGUAGES.length; i++) {
    if (LANGUAGES[i][0] === code) return LANGUAGES[i][1];
  }
  return String(code);
}
