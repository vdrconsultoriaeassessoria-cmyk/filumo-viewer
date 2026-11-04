import { resolveBuiltinNumberFormat } from './builtin';
import {
  getNumberSeparators,
  localeFromLcid,
  normalizeNumberLocale,
  type NumberSeparators,
} from './locale';

/** 数字格式函数的可选上下文。 */
export type NumberFormatOptions = {
  /** 未由 LCID 指定时使用的 BCP 47 语言，默认 en-US。 */
  locale?: string;
  /** 工作簿是否使用 1904 日期系统。 */
  date1904?: boolean;
  /** 源文件使用的内置格式编号；用于本地化货币和短日期。 */
  builtinId?: number;
};

type ComparisonOperator = '<' | '>' | '=' | '<=' | '>=' | '<>';

type Condition = {
  operator: ComparisonOperator;
  value: number;
};

type DateToken = {
  kind: 'date';
  token: string;
  /** 区分月份和分钟：格式中的 m 只有紧邻小时或秒时才是分钟。 */
  minute?: boolean;
};

type Token =
  | { kind: 'literal'; text: string }
  | { kind: 'number'; pattern: string }
  | { kind: 'fraction'; pattern: string }
  | { kind: 'scientific'; pattern: string }
  | DateToken
  | { kind: 'text' };

type SectionKind =
  | 'general'
  | 'date'
  | 'number'
  | 'fraction'
  | 'scientific'
  | 'text';

type ParsedSection = {
  kind: SectionKind;
  tokens: Token[];
  condition?: Condition;
  currency?: { symbol: string; locale?: string };
  percentCount: number;
};

/** 按 Excel 的 15 位有效数字上限清理二进制浮点尾差。 */
export function formatGeneralNumber(value: number) {
  if (!Number.isFinite(value) || Number.isInteger(value)) return String(value);
  return String(Number(value.toPrecision(15)));
}

/** 去掉引号、转义、填充和方括号后的纯格式代码，用于判断格式类型。 */
function stripNonFormat(code: string) {
  return code
    .replace(/"[^"]*"/g, '')
    .replace(/\\./g, '')
    .replace(/_.|\*./g, '')
    .replace(/\[[^\]]*\]/g, '');
}

function detectSectionKind(code: string): SectionKind {
  // [h]/[m]/[s] 是累计时间标记，不能被 stripNonFormat 当成普通方括号删掉。
  if (/\[(?:h+|m+|s+)\]/i.test(code)) return 'date';
  const stripped = stripNonFormat(code).trim();
  if (!stripped) return 'number';
  if (/^general$/i.test(stripped)) return 'general';
  if (/[eE][+-]/.test(stripped) && /[0#?]/.test(stripped)) return 'scientific';
  if (/[#0?]\s*\/\s*[#0?0-9]/.test(stripped)) return 'fraction';
  if (/[ymdhs]/i.test(stripped)) return 'date';
  if (stripped.includes('@')) return 'text';
  return 'number';
}

/** 在引号和方括号之外按分号拆分正、负、零和文本段。 */
function splitSections(code: string) {
  const sections: string[] = [];
  let current = '';
  let quoted = false;
  let bracketDepth = 0;
  for (let index = 0; index < code.length; index += 1) {
    const char = code[index];
    if (quoted) {
      current += char;
      if (char === '"') quoted = false;
      continue;
    }
    if (char === '"') {
      quoted = true;
      current += char;
      continue;
    }
    if (char === '\\') {
      current += char;
      if (index + 1 < code.length) {
        current += code[index + 1];
        index += 1;
      }
      continue;
    }
    if (char === '[') {
      bracketDepth += 1;
      current += char;
      continue;
    }
    if (char === ']') {
      bracketDepth = Math.max(0, bracketDepth - 1);
      current += char;
      continue;
    }
    if (char === ';' && bracketDepth === 0) {
      sections.push(current);
      current = '';
      continue;
    }
    current += char;
  }
  sections.push(current);
  return sections;
}

function parseCondition(value: string): Condition | undefined {
  const match = /^(<=|>=|<>|<|>|=)\s*(-?\d+(?:\.\d+)?)$/.exec(value.trim());
  if (!match) return undefined;
  return {
    operator: match[1] as ComparisonOperator,
    value: Number(match[2]),
  };
}

function testCondition(condition: Condition, value: number) {
  switch (condition.operator) {
    case '<':
      return value < condition.value;
    case '>':
      return value > condition.value;
    case '<=':
      return value <= condition.value;
    case '>=':
      return value >= condition.value;
    case '<>':
      return value !== condition.value;
    default:
      return value === condition.value;
  }
}

/** 解析 `[$R$-416]` 里的符号和 LCID；LCID 使用十六进制写法。 */
function parseCurrencyToken(content: string) {
  if (!content.startsWith('$')) return undefined;
  const match = /^\$(.*?)(?:-([0-9A-Fa-f]+))?$/.exec(content);
  if (!match) return undefined;
  const symbol = match[1];
  const lcid = match[2] ? Number.parseInt(match[2], 16) : undefined;
  return {
    symbol,
    locale: localeFromLcid(lcid),
  };
}

function parseLiteralCode(code: string, section: ParsedSection) {
  let result = '';
  for (let index = 0; index < code.length; index += 1) {
    const char = code[index];
    if (char === '"') {
      let text = '';
      index += 1;
      while (index < code.length) {
        if (code[index] === '"') {
          if (code[index + 1] === '"') {
            text += '"';
            index += 2;
            continue;
          }
          break;
        }
        text += code[index];
        index += 1;
      }
      result += text;
      continue;
    }
    if (char === '\\') {
      if (index + 1 < code.length) {
        result += code[index + 1];
        index += 1;
      }
      continue;
    }
    if (char === '_') {
      result += ' ';
      index += 1;
      continue;
    }
    if (char === '*') {
      index += 1;
      continue;
    }
    if (char === '%') {
      section.percentCount += 1;
      result += '%';
      index += 1;
      continue;
    }
    if (char === '[') {
      const end = code.indexOf(']', index + 1);
      const content =
        end === -1 ? code.slice(index + 1) : code.slice(index + 1, end);
      const currency = parseCurrencyToken(content);
      if (currency) {
        section.currency ??= currency;
        result += currency.symbol;
      } else {
        const condition = parseCondition(content);
        if (condition) section.condition ??= condition;
      }
      index = end === -1 ? code.length : end;
      continue;
    }
    result += char;
  }
  return result;
}

/** 读取数字占位符串，包含科学计数法的 E+00 部分。 */
function readNumberPattern(code: string, start: number) {
  let pattern = '';
  let index = start;
  while (index < code.length) {
    const char = code[index];
    if ('0#?.,'.includes(char)) {
      pattern += char;
      index += 1;
      continue;
    }
    if (
      (char === 'E' || char === 'e') &&
      (code[index + 1] === '+' || code[index + 1] === '-') &&
      /[0#?]/.test(code[index + 2] ?? '')
    ) {
      pattern += code.slice(index, index + 3);
      index += 3;
      while (/[0#?]/.test(code[index] ?? '')) {
        pattern += code[index];
        index += 1;
      }
      continue;
    }
    break;
  }
  return { pattern, nextIndex: index };
}

function pushLiteral(tokens: Token[], text: string) {
  if (!text) return;
  const last = tokens[tokens.length - 1];
  if (last?.kind === 'literal') {
    last.text += text;
    return;
  }
  tokens.push({ kind: 'literal', text });
}

function parseNumberSection(code: string, section: ParsedSection) {
  let index = 0;
  while (index < code.length) {
    const char = code[index];
    if (char === '"') {
      const start = index;
      index += 1;
      while (index < code.length) {
        if (code[index] === '"') {
          if (code[index + 1] === '"') {
            index += 2;
            continue;
          }
          break;
        }
        index += 1;
      }
      pushLiteral(
        section.tokens,
        parseLiteralCode(code.slice(start, index + 1), section),
      );
      index += 1;
      continue;
    }
    if (char === '\\') {
      pushLiteral(section.tokens, code[index + 1] ?? '');
      index += 2;
      continue;
    }
    if (char === '_') {
      pushLiteral(section.tokens, ' ');
      index += 2;
      continue;
    }
    if (char === '*') {
      index += 2;
      continue;
    }
    if (char === '[') {
      const end = code.indexOf(']', index + 1);
      const content =
        end === -1 ? code.slice(index + 1) : code.slice(index + 1, end);
      const currency = parseCurrencyToken(content);
      if (currency) {
        section.currency ??= currency;
        pushLiteral(section.tokens, currency.symbol);
      } else {
        const condition = parseCondition(content);
        if (condition) section.condition ??= condition;
      }
      index = end === -1 ? code.length : end + 1;
      continue;
    }
    if (char === '@') {
      section.tokens.push({ kind: 'text' });
      index += 1;
      continue;
    }
    if (char === '%') {
      section.percentCount += 1;
      pushLiteral(section.tokens, '%');
      index += 1;
      continue;
    }
    if ('0#?.,'.includes(char)) {
      const { pattern, nextIndex } = readNumberPattern(code, index);
      section.tokens.push({ kind: 'number', pattern });
      index = nextIndex;
      continue;
    }
    pushLiteral(section.tokens, char);
    index += 1;
  }
}

function parseDateSection(code: string, section: ParsedSection) {
  let index = 0;
  const tokens: Token[] = [];
  const readDateToken = () => {
    const remaining = code.slice(index);
    const candidates = [
      'yyyy',
      'yy',
      'y',
      'mmmm',
      'mmm',
      'mm',
      'm',
      'dddd',
      'ddd',
      'dd',
      'd',
      'hh',
      'h',
      'ss',
      's',
    ];
    for (const candidate of candidates) {
      if (
        remaining.toLowerCase().startsWith(candidate) &&
        !/[a-z]/i.test(code[index - 1] ?? '')
      ) {
        index += candidate.length;
        tokens.push({ kind: 'date', token: candidate });
        return true;
      }
    }
    return false;
  };

  while (index < code.length) {
    const char = code[index];
    if (char === '"') {
      const start = index;
      index += 1;
      while (index < code.length) {
        if (code[index] === '"') {
          if (code[index + 1] === '"') {
            index += 2;
            continue;
          }
          break;
        }
        index += 1;
      }
      pushLiteral(
        tokens,
        parseLiteralCode(code.slice(start, index + 1), section),
      );
      index += 1;
      continue;
    }
    if (char === '\\') {
      pushLiteral(tokens, code[index + 1] ?? '');
      index += 2;
      continue;
    }
    if (char === '_') {
      pushLiteral(tokens, ' ');
      index += 2;
      continue;
    }
    if (char === '*') {
      index += 2;
      continue;
    }
    if (char === '[') {
      const end = code.indexOf(']', index + 1);
      const content =
        end === -1 ? code.slice(index + 1) : code.slice(index + 1, end);
      if (/^[hms]+$/i.test(content)) {
        tokens.push({ kind: 'date', token: `[${content.toLowerCase()}]` });
      } else {
        const currency = parseCurrencyToken(content);
        if (currency) {
          section.currency ??= currency;
          pushLiteral(tokens, currency.symbol);
        } else {
          const condition = parseCondition(content);
          if (condition) section.condition ??= condition;
        }
      }
      index = end === -1 ? code.length : end + 1;
      continue;
    }
    if (/^AM\/PM/i.test(code.slice(index))) {
      tokens.push({ kind: 'date', token: 'AM/PM' });
      index += 5;
      continue;
    }
    if (/^A\/P/i.test(code.slice(index))) {
      tokens.push({ kind: 'date', token: 'A/P' });
      index += 3;
      continue;
    }
    if (char === '.' && /^0+/.test(code.slice(index + 1))) {
      const zeros = /^0+/.exec(code.slice(index + 1))![0].length;
      tokens.push({ kind: 'date', token: `.${'0'.repeat(zeros)}` });
      index += zeros + 1;
      continue;
    }
    if (readDateToken()) continue;
    pushLiteral(tokens, char);
    index += 1;
  }

  // 只有紧邻小时或秒的 m 才是分钟，其余按月份处理。
  tokens.forEach((token, tokenIndex) => {
    if (token.kind !== 'date' || !/^m{1,2}$/i.test(token.token)) return;
    const previous = [...tokens.slice(0, tokenIndex)]
      .reverse()
      .find((item) => item.kind === 'date');
    const next = tokens
      .slice(tokenIndex + 1)
      .find((item) => item.kind === 'date');
    token.minute =
      (previous?.kind === 'date' && /^h{1,2}$/i.test(previous.token)) ||
      (next?.kind === 'date' && /^s{1,2}$/i.test(next.token));
  });
  section.tokens = tokens;
}

function parseTextSection(code: string, section: ParsedSection) {
  let index = 0;
  while (index < code.length) {
    const char = code[index];
    if (char === '"') {
      const start = index;
      index += 1;
      while (index < code.length) {
        if (code[index] === '"') {
          if (code[index + 1] === '"') {
            index += 2;
            continue;
          }
          break;
        }
        index += 1;
      }
      pushLiteral(
        section.tokens,
        parseLiteralCode(code.slice(start, index + 1), section),
      );
      index += 1;
      continue;
    }
    if (char === '@') {
      section.tokens.push({ kind: 'text' });
      index += 1;
      continue;
    }
    if (char === '\\') {
      pushLiteral(section.tokens, code[index + 1] ?? '');
      index += 2;
      continue;
    }
    if (char === '_') {
      pushLiteral(section.tokens, ' ');
      index += 2;
      continue;
    }
    if (char === '*') {
      index += 2;
      continue;
    }
    if (char === '[') {
      const end = code.indexOf(']', index + 1);
      const content =
        end === -1 ? code.slice(index + 1) : code.slice(index + 1, end);
      const currency = parseCurrencyToken(content);
      if (currency) {
        section.currency ??= currency;
        pushLiteral(section.tokens, currency.symbol);
      } else {
        const condition = parseCondition(content);
        if (condition) section.condition ??= condition;
      }
      index = end === -1 ? code.length : end + 1;
      continue;
    }
    pushLiteral(section.tokens, char);
    index += 1;
  }
}

function parseSection(code: string): ParsedSection {
  const section: ParsedSection = {
    kind: detectSectionKind(code),
    tokens: [],
    percentCount: 0,
  };
  if (section.kind === 'general') return section;
  if (section.kind === 'date') {
    parseDateSection(code, section);
    return section;
  }
  if (section.kind === 'fraction' || section.kind === 'scientific') {
    const pattern =
      section.kind === 'fraction'
        ? /([#0?]+(?:\s+[#0?]+)?)\s*\/\s*([#0?]+|\d+)/.exec(code)
        : /([#0?.,]+[Ee][+-][#0?]+)/.exec(code);
    if (!pattern) {
      section.kind = 'number';
      parseNumberSection(code, section);
      return section;
    }
    const start = pattern.index;
    const end = start + pattern[0].length;
    const prefix = parseLiteralCode(code.slice(0, start), section);
    const suffix = parseLiteralCode(code.slice(end), section);
    pushLiteral(section.tokens, prefix);
    section.tokens.push({
      kind: section.kind === 'fraction' ? 'fraction' : 'scientific',
      pattern: pattern[0],
    });
    pushLiteral(section.tokens, suffix);
    return section;
  }
  if (section.kind === 'text') {
    parseTextSection(code, section);
    return section;
  }
  parseNumberSection(code, section);
  return section;
}

const parsedFormatCache = new Map<string, ParsedSection[]>();

function parseFormat(code: string) {
  const cached = parsedFormatCache.get(code);
  if (cached) return cached;
  const parsed = splitSections(code).map(parseSection);
  // 工作表通常只有少量格式代码；缓存后 10 万单元格不会重复解析同一串。
  if (parsedFormatCache.size < 256) parsedFormatCache.set(code, parsed);
  return parsed;
}

/** 判断格式代码是否按日期/时间显示。 */
export function isDateFormat(formatCode?: string) {
  if (!formatCode || /^general$/i.test(formatCode.trim())) return false;
  return detectSectionKind(formatCode) === 'date';
}

type DateParts = {
  year: number;
  month: number;
  day: number;
  hours: number;
  minutes: number;
  seconds: number;
  milliseconds: number;
  totalHours: number;
  totalMinutes: number;
  totalSeconds: number;
  fakeLeapDay: boolean;
};

/**
 * 把 Excel 序列值拆成日期和时间；1900 系统保留 Excel 的虚构 1900-02-29。
 * LibreOffice 对 0–60 的序列值会比 Excel 少一天，这里以 Excel 文件语义为准。
 */
function readDateParts(serial: number, date1904: boolean): DateParts {
  const safeSerial = Number.isFinite(serial) ? serial : 0;
  const whole = Math.floor(safeSerial);
  const fraction = safeSerial - whole;
  const fakeLeapDay = !date1904 && whole === 60;
  // Excel 把 1900 系统的 0 显示为 1900-01-00，而不是 1899-12-31。
  const zeroDay = !date1904 && whole === 0;
  let epochDay: number;
  let base: number;
  if (date1904) {
    epochDay = whole;
    base = Date.UTC(1904, 0, 1);
  } else {
    epochDay = fakeLeapDay ? 59 : whole >= 60 ? whole - 1 : whole;
    base = Date.UTC(1899, 11, 31);
  }
  const milliseconds = Math.round(fraction * 86400000);
  const date = new Date(base + epochDay * 86400000 + milliseconds);
  const totalHours = Math.floor(Math.abs(safeSerial) * 24);
  const totalMinutes = Math.floor(Math.abs(safeSerial) * 1440);
  const totalSeconds = Math.floor(Math.abs(safeSerial) * 86400);
  return {
    year: fakeLeapDay || zeroDay ? 1900 : date.getUTCFullYear(),
    month: fakeLeapDay ? 2 : zeroDay ? 1 : date.getUTCMonth() + 1,
    day: fakeLeapDay ? 29 : zeroDay ? 0 : date.getUTCDate(),
    hours: date.getUTCHours(),
    minutes: date.getUTCMinutes(),
    seconds: date.getUTCSeconds(),
    milliseconds: date.getUTCMilliseconds(),
    totalHours,
    totalMinutes,
    totalSeconds,
    fakeLeapDay,
  };
}

function pad(value: number, length = 2) {
  return String(value).padStart(length, '0');
}

function monthName(parts: DateParts, locale: string, width: 'long' | 'short') {
  // 1900-01-00 的 day 为 0；月名仍按 1 月取，不能回退到 1899 年 12 月。
  const date = new Date(
    Date.UTC(parts.year, parts.month - 1, Math.max(1, Math.min(parts.day, 28))),
  );
  return new Intl.DateTimeFormat(locale, {
    month: width,
    timeZone: 'UTC',
  })
    .format(date)
    .replace(/\.$/, '');
}

function weekdayName(
  parts: DateParts,
  locale: string,
  width: 'long' | 'short',
) {
  // 虚构的 1900-02-29 用 1900-03-01 代替，二者在 Excel 中同为星期四。
  const date = parts.fakeLeapDay
    ? new Date(Date.UTC(1900, 2, 1))
    : new Date(Date.UTC(parts.year, parts.month - 1, parts.day));
  return new Intl.DateTimeFormat(locale, {
    weekday: width,
    timeZone: 'UTC',
  })
    .format(date)
    .replace(/\.$/, '');
}

function formatDateSection(
  section: ParsedSection,
  serial: number,
  date1904: boolean,
  locale: string,
  separators: NumberSeparators,
) {
  const parts = readDateParts(serial, date1904);
  const usesAmPm = section.tokens.some(
    (token) =>
      token.kind === 'date' &&
      (token.token === 'AM/PM' || token.token === 'A/P'),
  );
  let result = '';
  for (const token of section.tokens) {
    if (token.kind === 'literal') {
      result += token.text;
      continue;
    }
    if (token.kind !== 'date') continue;
    const value = token.token.toLowerCase();
    if (value === 'yyyy') result += pad(parts.year, 4);
    else if (value === 'yy') result += pad(parts.year % 100, 2);
    else if (value === 'y') result += String(parts.year);
    else if (value === 'mmmm') result += monthName(parts, locale, 'long');
    else if (value === 'mmm') result += monthName(parts, locale, 'short');
    else if (value === 'mm') {
      result += token.minute ? pad(parts.minutes, 2) : pad(parts.month, 2);
    } else if (value === 'm') {
      result += token.minute ? String(parts.minutes) : String(parts.month);
    } else if (value === 'dddd') result += weekdayName(parts, locale, 'long');
    else if (value === 'ddd') result += weekdayName(parts, locale, 'short');
    else if (value === 'dd') result += pad(parts.day, 2);
    else if (value === 'd') result += String(parts.day);
    else if (value === 'hh' || value === 'h') {
      const hours = usesAmPm ? parts.hours % 12 || 12 : parts.hours;
      result += value === 'hh' ? pad(hours, 2) : String(hours);
    } else if (value === 'ss' || value === 's') {
      result += value === 'ss' ? pad(parts.seconds, 2) : String(parts.seconds);
    } else if (value === '[h]') result += String(parts.totalHours);
    else if (value === '[hh]') result += pad(parts.totalHours, 2);
    else if (value === '[m]') result += String(parts.totalMinutes);
    else if (value === '[mm]') result += pad(parts.totalMinutes, 2);
    else if (value === '[s]') result += String(parts.totalSeconds);
    else if (value === '[ss]') result += pad(parts.totalSeconds, 2);
    else if (value === 'am/pm') {
      result += parts.hours >= 12 ? 'PM' : 'AM';
    } else if (value === 'a/p') {
      result += parts.hours >= 12 ? 'P' : 'A';
    } else if (/^\.0+$/.test(value)) {
      const digits = value.length - 1;
      const scale = 10 ** (3 - digits);
      let milliseconds = Math.round(parts.milliseconds / scale) * scale;
      if (milliseconds >= 1000) milliseconds = 0;
      result += separators.decimal + pad(milliseconds, 3).slice(0, digits);
    } else {
      result += token.token;
    }
  }
  return result;
}

function incrementDigits(digits: string) {
  const chars = digits.split('');
  let index = chars.length - 1;
  while (index >= 0) {
    if (chars[index] !== '9') {
      chars[index] = String(Number(chars[index]) + 1);
      return chars.join('');
    }
    chars[index] = '0';
    index -= 1;
  }
  return `1${chars.join('')}`;
}

/** 按十进制字符串四舍五入，避免 1.005 这类二进制表示误差。 */
function roundDecimal(value: number, maxFractionDigits: number) {
  const precision = Math.min(20, Math.max(15, maxFractionDigits + 2));
  // Excel 只保留 15 位有效数字，先归一化再取小数，避免 16 位以上的尾差。
  const text = Number(Math.abs(value).toPrecision(15)).toFixed(precision);
  const [rawInteger, rawFraction = ''] = text.split('.');
  if (maxFractionDigits <= 0) {
    const rounded =
      rawFraction.charCodeAt(0) >= 53
        ? incrementDigits(rawInteger)
        : rawInteger;
    return { integer: rounded, fraction: '' };
  }
  if (rawFraction.length <= maxFractionDigits) {
    return {
      integer: rawInteger,
      fraction: rawFraction.padEnd(maxFractionDigits, '0'),
    };
  }
  const kept = rawFraction.slice(0, maxFractionDigits);
  const roundUp = rawFraction.charCodeAt(maxFractionDigits) >= 53;
  if (!roundUp) return { integer: rawInteger, fraction: kept };
  const combined = incrementDigits(rawInteger + kept);
  if (combined.length <= maxFractionDigits) {
    return {
      integer: '0',
      fraction: combined.padStart(maxFractionDigits, '0'),
    };
  }
  return {
    integer: combined.slice(0, combined.length - maxFractionDigits),
    fraction: combined.slice(combined.length - maxFractionDigits),
  };
}

function groupInteger(integer: string, separator: string) {
  return integer.replace(/\B(?=(\d{3})+(?!\d))/g, separator);
}

type NumericPatternInfo = {
  grouping: boolean;
  minimumIntegerDigits: number;
  integerSlots: number;
  leadingQuestionSlots: number;
  minimumFractionDigits: number;
  maximumFractionDigits: number;
  questionFractionSlots: number;
  scale: number;
};

const numericPatternCache = new Map<string, NumericPatternInfo>();

function readNumericPatternInfo(pattern: string): NumericPatternInfo {
  const cached = numericPatternCache.get(pattern);
  if (cached) return cached;
  const decimalIndex = pattern.indexOf('.');
  let integerPattern =
    decimalIndex === -1 ? pattern : pattern.slice(0, decimalIndex);
  const fractionPattern =
    decimalIndex === -1 ? '' : pattern.slice(decimalIndex + 1);
  const trailingCommas = /,+$/.exec(integerPattern)?.[0].length ?? 0;
  if (trailingCommas) {
    integerPattern = integerPattern.slice(0, -trailingCommas);
  }
  const grouping = integerPattern.includes(',');
  integerPattern = integerPattern.replace(/,/g, '');
  const info: NumericPatternInfo = {
    grouping,
    minimumIntegerDigits: (integerPattern.match(/0/g) ?? []).length,
    integerSlots: (integerPattern.match(/[0#?]/g) ?? []).length,
    leadingQuestionSlots: /^\?+/.exec(integerPattern)?.[0].length ?? 0,
    minimumFractionDigits: (fractionPattern.match(/0/g) ?? []).length,
    maximumFractionDigits: (fractionPattern.match(/[0#?]/g) ?? []).length,
    questionFractionSlots: (fractionPattern.match(/\?/g) ?? []).length,
    scale: 1000 ** trailingCommas,
  };
  if (numericPatternCache.size < 256) {
    numericPatternCache.set(pattern, info);
  }
  return info;
}

function formatNumericPattern(
  value: number,
  pattern: string,
  separators: NumberSeparators,
  percentCount: number,
) {
  const info = readNumericPatternInfo(pattern);
  const scaled = (Math.abs(value) * 100 ** percentCount) / info.scale;
  const rounded = roundDecimal(scaled, info.maximumFractionDigits);
  let fraction = rounded.fraction;
  while (
    fraction.length > info.minimumFractionDigits &&
    fraction.endsWith('0')
  ) {
    fraction = fraction.slice(0, -1);
  }
  while (fraction.length < info.minimumFractionDigits) fraction += '0';
  while (
    fraction.length <
    info.minimumFractionDigits + info.questionFractionSlots
  ) {
    fraction += ' ';
  }

  let integer = rounded.integer;
  if (integer === '0' && info.minimumIntegerDigits === 0) integer = '';
  if (integer.length < info.minimumIntegerDigits) {
    integer = integer.padStart(info.minimumIntegerDigits, '0');
  }
  if (
    info.leadingQuestionSlots > 0 &&
    integer.length < info.integerSlots &&
    integer.length > 0
  ) {
    integer = integer.padStart(
      Math.min(info.integerSlots, integer.length + info.leadingQuestionSlots),
      ' ',
    );
  }
  if (info.grouping) integer = groupInteger(integer, separators.group);
  if (!integer && !fraction) return '';
  if (!integer) return `${separators.decimal}${fraction}`;
  return fraction ? `${integer}${separators.decimal}${fraction}` : integer;
}

function formatScientificPattern(
  value: number,
  pattern: string,
  separators: NumberSeparators,
  percentCount: number,
) {
  const match = /^([#0?.,]+)[Ee]([+-])([#0?]+)$/.exec(pattern);
  if (!match) return formatGeneralNumber(value);
  const mantissaPattern = match[1];
  const exponentSign = match[2];
  const exponentPattern = match[3];
  const absolute = Math.abs(value) * 100 ** percentCount;
  let exponent = absolute === 0 ? 0 : Math.floor(Math.log10(absolute));
  let mantissa = absolute === 0 ? 0 : absolute / 10 ** exponent;
  const fractionDigits = (mantissaPattern.split('.')[1]?.match(/[0#?]/g) ?? [])
    .length;
  const roundedMantissa = roundDecimal(mantissa, fractionDigits);
  if (roundedMantissa.integer.length > 1) {
    mantissa /= 10;
    exponent += 1;
  }
  const mantissaText = formatNumericPattern(
    mantissa,
    mantissaPattern,
    separators,
    0,
  );
  const minimumExponentDigits = (exponentPattern.match(/0/g) ?? []).length;
  const exponentText = String(Math.abs(exponent)).padStart(
    minimumExponentDigits,
    '0',
  );
  const sign = exponent < 0 ? '-' : exponentSign === '+' ? '+' : '';
  return `${mantissaText}E${sign}${exponentText}`;
}

function formatFractionPattern(
  value: number,
  pattern: string,
  separators: NumberSeparators,
  percentCount: number,
) {
  const match = /^([#0?]+)?\s*([#0?]+)\s*\/\s*([#0?]+|\d+)$/.exec(
    pattern.trim(),
  );
  if (!match) return formatGeneralNumber(value);
  const wholePattern = match[1];
  const numeratorPattern = match[2];
  const denominatorPattern = match[3];
  const absolute = Math.abs(value) * 100 ** percentCount;
  let whole = Math.trunc(absolute);
  const fraction = absolute - whole;
  const fixedDenominator = /^\d+$/.test(denominatorPattern)
    ? Number(denominatorPattern)
    : undefined;
  let bestNumerator = 0;
  let bestDenominator = 1;
  if (fixedDenominator && fixedDenominator > 0) {
    bestNumerator = Math.round(fraction * fixedDenominator);
    bestDenominator = fixedDenominator;
    if (bestNumerator >= bestDenominator) {
      whole += 1;
      bestNumerator = 0;
    }
  } else {
    const limit = 10 ** denominatorPattern.length - 1;
    let bestError = Number.POSITIVE_INFINITY;
    for (let denominator = 1; denominator <= limit; denominator += 1) {
      const numerator = Math.round(fraction * denominator);
      const error = Math.abs(fraction - numerator / denominator);
      if (error < bestError) {
        bestError = error;
        bestNumerator = numerator;
        bestDenominator = denominator;
      }
    }
  }
  // 2.999 这类接近整数的值应进位，而不是显示 2 1/1。
  if (bestNumerator >= bestDenominator) {
    whole += 1;
    bestNumerator = 0;
  }
  if (!bestNumerator) return String(whole);
  const wholeText = wholePattern
    ? formatNumericPattern(whole, wholePattern, separators, 0)
    : '';
  const numeratorText = formatNumericPattern(
    bestNumerator,
    numeratorPattern,
    separators,
    0,
  );
  // Excel 把分母的 ? 空格放在右侧，和分子的左对齐形成分数列。
  const denominatorSlots = (denominatorPattern.match(/[0#?]/g) ?? []).length;
  const denominatorText = denominatorPattern.includes('?')
    ? formatNumericPattern(bestDenominator, denominatorPattern, separators, 0)
        .trimStart()
        .padEnd(denominatorSlots, ' ')
    : formatNumericPattern(bestDenominator, denominatorPattern, separators, 0);
  const separator = wholePattern ? ' ' : '';
  return `${wholeText}${separator}${numeratorText}/${denominatorText}`;
}

function formatSection(
  section: ParsedSection,
  value: number,
  options: {
    locale: string;
    date1904: boolean;
    explicitLocale: boolean;
  },
) {
  if (section.kind === 'general') return formatGeneralNumber(value);
  if (section.kind === 'text') return formatTextSection(section, value);
  // 显式传入 numberLocale 时由它统一分隔符；未传入时才让格式里的 LCID 决定。
  const locale = options.explicitLocale
    ? options.locale
    : section.currency?.locale ?? options.locale;
  const separators = getNumberSeparators(locale);
  if (section.kind === 'date') {
    // 月名/星期名始终尊重格式里的 LCID；显式 numberLocale 只覆盖分隔符。
    const dateLocale = section.currency?.locale ?? options.locale;
    return formatDateSection(
      section,
      value,
      options.date1904,
      dateLocale,
      separators,
    );
  }
  let result = '';
  for (const token of section.tokens) {
    if (token.kind === 'literal') {
      result += token.text;
      continue;
    }
    if (token.kind === 'number') {
      result += formatNumericPattern(
        value,
        token.pattern,
        separators,
        section.percentCount,
      );
    } else if (token.kind === 'scientific') {
      result += formatScientificPattern(
        value,
        token.pattern,
        separators,
        section.percentCount,
      );
    } else if (token.kind === 'fraction') {
      result += formatFractionPattern(
        value,
        token.pattern,
        separators,
        section.percentCount,
      );
    } else if (token.kind === 'date') {
      result += token.token;
    }
  }
  return result;
}

function formatTextSection(section: ParsedSection, value: string | number) {
  const text = typeof value === 'string' ? value : formatGeneralNumber(value);
  let result = '';
  for (const token of section.tokens) {
    if (token.kind === 'literal') result += token.text;
    else if (token.kind === 'text') result += text;
  }
  return result;
}

function selectSection(sections: ParsedSection[], value: number) {
  if (sections.length === 1) return { section: sections[0], index: 0 };
  let hasCondition = false;
  for (const section of sections) {
    if (section.condition) {
      hasCondition = true;
      break;
    }
  }
  if (hasCondition) {
    for (let index = 0; index < sections.length; index += 1) {
      const section = sections[index];
      if (section.condition && testCondition(section.condition, value)) {
        return { section, index };
      }
    }
    // 条件都不满足时，负数优先用负段；其余值优先用第三段（LibreOffice
    // 对 [>100]0.00;0.00;0 的 50 也落在第三段），最后才用第一个无条件段。
    if (value < 0 && sections[1] && !sections[1].condition) {
      return { section: sections[1], index: 1 };
    }
    if (sections[2] && !sections[2].condition) {
      return { section: sections[2], index: 2 };
    }
    for (let index = 0; index < sections.length; index += 1) {
      if (!sections[index].condition) {
        return { section: sections[index], index };
      }
    }
    return {
      section: sections[sections.length - 1],
      index: sections.length - 1,
    };
  }
  if (value < 0 && sections[1]) return { section: sections[1], index: 1 };
  if (value === 0 && sections[2]) return { section: sections[2], index: 2 };
  return { section: sections[0], index: 0 };
}

/**
 * 按 Excel 数字格式代码把数值或文本转换为显示文本。
 *
 * `formatCode` 为空或 `General` 时保留调用方原有的通用数字行为；
 * `numberLocale` 默认 en-US；显式传入时统一分隔符，未传入时才使用
 * 格式里的 `[$SYM-LCID]` 决定分隔符。
 */
export function formatNumberValue(
  value: number | string,
  formatCode: string | undefined,
  options: NumberFormatOptions = {},
) {
  const resolvedOptions = {
    locale: normalizeNumberLocale(options.locale),
    date1904: Boolean(options.date1904),
    explicitLocale: options.locale !== undefined,
  };
  const code =
    options.builtinId !== undefined
      ? resolveBuiltinNumberFormat(options.builtinId, resolvedOptions.locale)
      : formatCode;
  if (!code || /^general$/i.test(code.trim())) {
    return typeof value === 'string' ? value : formatGeneralNumber(value);
  }
  const sections = parseFormat(code);
  if (typeof value === 'string') {
    const textSection =
      sections.length >= 4
        ? sections[3]
        : sections.find((section) =>
            section.tokens.some((token) => token.kind === 'text'),
          );
    if (!textSection || textSection.kind === 'general') return value;
    return formatTextSection(textSection, value);
  }
  if (!Number.isFinite(value)) return String(value);
  const selected = selectSection(sections, value);
  // General 和 @ 段自己保留符号；数字/日期段用绝对值，负号在段外补。
  const usesSignedValue =
    selected.section.kind === 'general' || selected.section.kind === 'text';
  const text = formatSection(
    selected.section,
    usesSignedValue ? value : Math.abs(value),
    resolvedOptions,
  );
  // 负号只在正段或首段条件命中时补上；负段和括号格式自己决定符号。
  const addMinus =
    !usesSignedValue &&
    selected.index === 0 &&
    value < 0 &&
    !text.startsWith('-') &&
    !text.startsWith('(') &&
    (!selected.section.condition || sections.length > 1);
  return addMinus ? `-${text}` : text;
}
