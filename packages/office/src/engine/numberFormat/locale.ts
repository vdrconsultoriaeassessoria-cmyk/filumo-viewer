/** 数字格式使用的十进制和千位分隔符。 */
export type NumberSeparators = {
  /** 小数分隔符。 */
  decimal: string;
  /** 千位分组分隔符。 */
  group: string;
};

/** 货币符号在数字前后的位置。 */
export type CurrencyAffix = {
  /** 货币符号。 */
  symbol: string;
  /** 符号与数字之间是否保留一个空格。 */
  space: boolean;
  /** 符号位于数字之前还是之后。 */
  position: 'prefix' | 'suffix';
};

const separatorCache = new Map<string, NumberSeparators>();
const currencyCache = new Map<string, CurrencyAffix>();

/** 常见 Windows LCID（十六进制写法）到 BCP 47 语言的映射。 */
const LCID_LOCALES: Readonly<Record<number, string>> = {
  0x0401: 'ar-SA',
  0x0404: 'zh-TW',
  0x0405: 'cs-CZ',
  0x0407: 'de-DE',
  0x0409: 'en-US',
  0x040a: 'es-ES',
  0x040b: 'fi-FI',
  0x040c: 'fr-FR',
  0x040e: 'hu-HU',
  0x0410: 'it-IT',
  0x0411: 'ja-JP',
  0x0412: 'ko-KR',
  0x0413: 'nl-NL',
  0x0414: 'nb-NO',
  0x0415: 'pl-PL',
  0x0416: 'pt-BR',
  0x0419: 'ru-RU',
  0x041d: 'sv-SE',
  0x041f: 'tr-TR',
  0x0804: 'zh-CN',
  0x0809: 'en-GB',
  0x0816: 'pt-PT',
};

/** 语言到默认货币的映射，用于内置货币格式的本地化。 */
const LOCALE_CURRENCIES: Readonly<Record<string, string>> = {
  'ar-SA': 'SAR',
  'cs-CZ': 'CZK',
  'de-DE': 'EUR',
  'en-GB': 'GBP',
  'en-US': 'USD',
  'es-ES': 'EUR',
  'fi-FI': 'EUR',
  'fr-FR': 'EUR',
  'hu-HU': 'HUF',
  'it-IT': 'EUR',
  'ja-JP': 'JPY',
  'ko-KR': 'KRW',
  'nb-NO': 'NOK',
  'nl-NL': 'EUR',
  'pl-PL': 'PLN',
  'pt-BR': 'BRL',
  'pt-PT': 'EUR',
  'ru-RU': 'RUB',
  'sv-SE': 'SEK',
  'tr-TR': 'TRY',
  'zh-CN': 'CNY',
  'zh-TW': 'TWD',
};

const normalizedLocaleCache = new Map<string, string>();

/** 校验并规范化语言标签；无法识别时回退到 en-US。 */
export function normalizeNumberLocale(locale?: string) {
  if (!locale) return 'en-US';
  const cached = normalizedLocaleCache.get(locale);
  if (cached) return cached;
  let normalized = 'en-US';
  try {
    normalized = Intl.NumberFormat.supportedLocalesOf([locale])[0] ?? 'en-US';
  } catch {
    normalized = 'en-US';
  }
  normalizedLocaleCache.set(locale, normalized);
  return normalized;
}

/** 从 BCP 47 语言标签取得默认货币代码。 */
export function currencyForLocale(locale: string) {
  const normalized = normalizeNumberLocale(locale);
  return LOCALE_CURRENCIES[normalized] ?? 'USD';
}

/** 取得当前语言的小数点和千位分隔符。 */
export function getNumberSeparators(locale?: string): NumberSeparators {
  const normalized = normalizeNumberLocale(locale);
  const cached = separatorCache.get(normalized);
  if (cached) return cached;
  const parts = new Intl.NumberFormat(normalized).formatToParts(12345.6);
  const separators = {
    decimal: parts.find((part) => part.type === 'decimal')?.value ?? '.',
    group: parts.find((part) => part.type === 'group')?.value ?? ',',
  };
  separatorCache.set(normalized, separators);
  return separators;
}

/** 取得当前语言的货币符号、空格和前后位置。 */
export function getCurrencyAffix(locale?: string): CurrencyAffix {
  const normalized = normalizeNumberLocale(locale);
  const cached = currencyCache.get(normalized);
  if (cached) return cached;
  const parts = new Intl.NumberFormat(normalized, {
    style: 'currency',
    currency: currencyForLocale(normalized),
    currencyDisplay: 'symbol',
  }).formatToParts(1234.5);
  const currencyIndex = parts.findIndex((part) => part.type === 'currency');
  const currency = parts[currencyIndex]?.value ?? '$';
  const before = parts.slice(0, Math.max(0, currencyIndex));
  const after = parts.slice(currencyIndex + 1);
  const literalSpace = (items: typeof parts) =>
    items.some(
      (part) =>
        part.type === 'literal' &&
        (part.value.includes('\u00a0') || part.value.includes(' ')),
    );
  const numberIndex = parts.findIndex(
    (part) => part.type === 'integer' || part.type === 'decimal',
  );
  const prefix =
    currencyIndex !== -1 && (numberIndex === -1 || currencyIndex < numberIndex);
  const affix: CurrencyAffix = {
    symbol: currency,
    space: literalSpace(prefix ? after : before),
    position: prefix ? 'prefix' : 'suffix',
  };
  currencyCache.set(normalized, affix);
  return affix;
}

/** 把格式代码里的十六进制 LCID 转换为 BCP 47 语言标签。 */
export function localeFromLcid(lcid?: number) {
  if (lcid === undefined || !Number.isFinite(lcid)) return undefined;
  return LCID_LOCALES[lcid];
}
