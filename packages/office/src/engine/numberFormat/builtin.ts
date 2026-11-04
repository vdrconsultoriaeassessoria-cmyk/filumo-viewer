import { getCurrencyAffix, normalizeNumberLocale } from './locale';

/** Excel 内置数字格式编号到格式代码的映射（ECMA-376 18.8.30）。 */
export const BUILTIN_NUMBER_FORMATS: Readonly<Record<number, string>> = {
  0: 'General',
  1: '0',
  2: '0.00',
  3: '#,##0',
  4: '#,##0.00',
  5: '$#,##0_);($#,##0)',
  6: '$#,##0_);[Red]($#,##0)',
  7: '$#,##0.00_);($#,##0.00)',
  8: '$#,##0.00_);[Red]($#,##0.00)',
  9: '0%',
  10: '0.00%',
  11: '0.00E+00',
  12: '# ?/?',
  13: '# ??/??',
  14: 'm/d/yy',
  15: 'd-mmm-yy',
  16: 'd-mmm',
  17: 'mmm-yy',
  18: 'h:mm AM/PM',
  19: 'h:mm:ss AM/PM',
  20: 'h:mm',
  21: 'h:mm:ss',
  22: 'm/d/yy h:mm',
  37: '#,##0_);(#,##0)',
  38: '#,##0_);[Red](#,##0)',
  39: '#,##0.00_);(#,##0.00)',
  40: '#,##0.00_);[Red](#,##0.00)',
  41: '_(* #,##0_);_(* (#,##0);_(* "-"_);_(@_)',
  42: '_("$"* #,##0_);_("$"* (#,##0);_("$"* "-"_);_(@_)',
  43: '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)',
  44: '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)',
  45: 'mm:ss',
  46: '[h]:mm:ss',
  47: 'mmss.0',
  48: '##0.0E+0',
  49: '@',
};

/** 需要按宿主语言替换货币符号的内置格式编号。 */
const LOCALIZED_CURRENCY_FORMATS = new Set([5, 6, 7, 8, 42, 44]);

/** 内置短日期按语言使用不同的字段顺序，和 Excel/LibreOffice 的本地化一致。 */
const LOCALIZED_SHORT_DATE_FORMATS: Readonly<Record<string, string>> = {
  'pt-BR': 'd/m/yyyy',
  'pt-PT': 'd/m/yyyy',
  'en-US': 'm/d/yyyy',
  'en-GB': 'dd/mm/yyyy',
  'de-DE': 'd.m.yyyy',
  'fr-FR': 'd/m/yyyy',
  'es-ES': 'd/m/yyyy',
  'it-IT': 'd/m/yyyy',
};

function quoteFormatLiteral(value: string) {
  return `"${value.replace(/"/g, '""')}"`;
}

/** 把内置货币格式里的 `$` 替换为当前语言的货币符号。 */
function localizeCurrencyFormat(code: string, locale: string) {
  const affix = getCurrencyAffix(locale);
  // 内置货币段只把符号放在数字前；后缀式语言也使用前置形式，
  // 避免为了一个逗号/空格重写整个正负零分段。
  const replacement = quoteFormatLiteral(
    `${affix.symbol}${affix.space ? ' ' : ''}`,
  );
  return code.replace(/"\$"|\$/g, replacement);
}

const builtinFormatCache = new Map<string, string>();

/** 解析内置格式编号，并按宿主语言本地化货币和短日期。 */
export function resolveBuiltinNumberFormat(id: number, locale?: string) {
  const code = BUILTIN_NUMBER_FORMATS[id];
  if (!code) return undefined;
  const normalized = normalizeNumberLocale(locale);
  const cacheKey = `${id}:${normalized}`;
  const cached = builtinFormatCache.get(cacheKey);
  if (cached) return cached;
  let resolved = code;
  if (id === 14) {
    resolved =
      LOCALIZED_SHORT_DATE_FORMATS[normalized] ??
      LOCALIZED_SHORT_DATE_FORMATS['en-US'];
  } else if (LOCALIZED_CURRENCY_FORMATS.has(id)) {
    resolved = localizeCurrencyFormat(code, normalized);
  }
  builtinFormatCache.set(cacheKey, resolved);
  return resolved;
}
