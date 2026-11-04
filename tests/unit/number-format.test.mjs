import { build } from 'esbuild';
import assert from 'node:assert/strict';
import test from 'node:test';

const bundle = await build({
  stdin: {
    contents: `export {
      formatNumberValue,
      getCurrencyAffix,
      isDateFormat,
      resolveBuiltinNumberFormat,
    } from './packages/office/src/engine/numberFormat';`,
    resolveDir: process.cwd(),
  },
  bundle: true,
  write: false,
  platform: 'node',
  format: 'esm',
});
const {
  formatNumberValue,
  getCurrencyAffix,
  isDateFormat,
  resolveBuiltinNumberFormat,
} = await import(
    'data:text/javascript;base64,' +
      Buffer.from(bundle.outputFiles[0].text).toString('base64')
  );

const format = (value, code, options = {}) =>
  formatNumberValue(value, code, { locale: 'pt-BR', ...options });

// LibreOffice 26.8（pt-BR）对 moeda-formatos.xlsx/.xls 的 10 个用例输出。
const oracleCases = [
  ['"R$" #,##0.00', 1234567.891, 'R$ 1.234.567,89', 'R$ 1,234,567.89'],
  ['[$R$-416] #,##0.00', 1234567.891, 'R$ 1.234.567,89', 'R$ 1,234,567.89'],
  [
    '"R$" #,##0.00;[Red]-"R$" #,##0.00',
    -1234.5,
    '-R$ 1.234,50',
    '-R$ 1,234.50',
  ],
  ['$#,##0.00', 1234567.891, '$1.234.567,89', '$1,234,567.89'],
  ['[$$-409]#,##0.00', 1234567.891, '$1.234.567,89', '$1,234,567.89'],
  ['[$€-407] #,##0.00', 1234567.891, '€ 1.234.567,89', '€ 1,234,567.89'],
  ['£#,##0.00', 1234567.891, '£1.234.567,89', '£1,234,567.89'],
  ['#,##0.00', 1234567.891, '1.234.567,89', '1,234,567.89'],
  ['0.00%', 0.1234, '12,34%', '12.34%'],
  ['dd/mm/yyyy', 46330, '04/11/2026', '04/11/2026'],
];

test('10 个货币/百分比/日期用例与 LibreOffice pt-BR 和 en-US 一致', () => {
  for (const [code, value, ptBR, enUS] of oracleCases) {
    assert.equal(format(value, code), ptBR, `${code} pt-BR`);
    assert.equal(
      formatNumberValue(value, code, { locale: 'en-US' }),
      enUS,
      `${code} en-US`,
    );
  }
  // 日元符号和未加引号的 R$ 没有出现在 LibreOffice 的 10 个用例里，单独覆盖。
  assert.equal(format(1234567.891, '¥#,##0.00'), '¥1.234.567,89');
  assert.equal(format(1234567.891, 'R$ #,##0.00'), 'R$ 1.234.567,89');
});

test('内置格式 5–8、9、10、14、37–44 与 LibreOffice pt-BR 一致', () => {
  const expected = new Map([
    [5, 'R$ 1.234.568 '],
    [6, 'R$ 1.234.568 '],
    [7, 'R$ 1.234.567,89 '],
    [8, 'R$ 1.234.567,89 '],
    [9, '123456789%'],
    [10, '123456789,10%'],
    [14, '4/11/2026'],
    [37, '1.234.568 '],
    [38, '1.234.568 '],
    [39, '1.234.567,89 '],
    [40, '1.234.567,89 '],
    [41, ' 1.234.568 '],
    [42, ' R$ 1.234.568 '],
    [43, ' 1.234.567,89 '],
    [44, ' R$ 1.234.567,89 '],
  ]);
  for (const [id, text] of expected) {
    const value = id === 14 ? 46330 : 1234567.891;
    assert.equal(
      formatNumberValue(value, undefined, {
        builtinId: id,
        locale: 'pt-BR',
      }),
      text,
      `builtin ${id}`,
    );
  }
  assert.match(resolveBuiltinNumberFormat(5, 'pt-BR'), /R\$/);
  assert.equal(resolveBuiltinNumberFormat(14, 'pt-BR'), 'd/m/yyyy');
});

test('货币符号的位置和空格来自 Intl', () => {
  assert.deepEqual(getCurrencyAffix('pt-BR'), {
    symbol: 'R$',
    space: true,
    position: 'prefix',
  });
  assert.deepEqual(getCurrencyAffix('en-US'), {
    symbol: '$',
    space: false,
    position: 'prefix',
  });
  assert.deepEqual(getCurrencyAffix('de-DE'), {
    symbol: '€',
    space: true,
    position: 'suffix',
  });
});

test('正、负、零、文本分段和条件段', () => {
  assert.equal(format(-1234.5, '0.00;[Red](0.00);"-";@'), '(1234,50)');
  assert.equal(format(0, '0.00;[Red](0.00);"-";@'), '-');
  assert.equal(format('texto', '0.00;[Red](0.00);"-";@'), 'texto');
  assert.equal(format(-1234.5, '#,##0.00;(#,##0.00);"-";@'), '(1.234,50)');
  // 颜色段本轮不改变文字，只忽略 [Red]。
  assert.equal(format(-1234.5, '[Red]0.00'), '-1234,50');
  assert.equal(format(0, '0.00;;'), '');
  assert.equal(format(0, '0.00;0.00;0.00'), '0,00');
  assert.equal(format(-50, '0.00;0.00;0.00'), '50,00');
  assert.equal(format(-50, '0.00;-0.00;0.00'), '-50,00');
  assert.equal(format(1234.5, '[>100]#,##0.00;0.00'), '1.234,50');
  assert.equal(format(12.5, '[>100]#,##0.00;0.00'), '12,50');
  assert.equal(format(0, '[>100]#,##0.00;0.00'), '0,00');
  assert.equal(format(50, '[>100]0.00;[<0]0.00;0'), '50');
  assert.equal(format(150, '[>100]0.00;[<0]0.00;0'), '150,00');
  assert.equal(format(-50, '[>100]0.00;[<0]0.00;0'), '50,00');
  assert.equal(format(0, '[>100]0.00;[<0]0.00;0'), '0');
  assert.equal(format(0, '[>100]0.00;0.00;0'), '0');
  assert.equal(format(50, '[>100]0.00;0.00;0'), '50');
  assert.equal(format(-50, '[>100]0.00;0.00;0'), '50,00');
  assert.equal(format(50, '[>100]0.00;(0.00);"-"'), '-');
  assert.equal(format(150, '[>100]0.00;(0.00);"-"'), '150,00');
  assert.equal(format(-50, '[>100]0.00;(0.00);"-"'), '(50,00)');
  assert.equal(format(0, '[>100]0.00;(0.00);"-"'), '-');
  assert.equal(format(-50, '[<0]0.00'), '50,00');
  assert.equal(format(-50, '[<0](0.00)'), '(50,00)');
  assert.equal(format(-50, '[<0]0.00;(0.00);"-"'), '-50,00');
  assert.equal(format(50, '[<0]0.00;(0.00);"-"'), '-');
  assert.equal(format(0, '[<0]0.00;(0.00);"-"'), '-');
});

test('百分号、千位、缩放、可选小数和问号占位', () => {
  assert.equal(format(0.1234, '0.00%'), '12,34%');
  assert.equal(format(1234567.891, '#,##0'), '1.234.568');
  assert.equal(format(1234567, '#,##0,'), '1.235');
  assert.equal(format(1234567, '#,##0,,'), '1');
  assert.equal(format(1.2, '0.0#'), '1,2');
  assert.equal(format(1.234, '0.0#'), '1,23');
  assert.equal(format(5, '??0'), '  5');
  assert.equal(format(0, '#'), '');
  assert.equal(format(0.5, '#.##'), ',5');
  assert.equal(format(0, '0.##'), '0');
  assert.equal(format(1.005, '0.00'), '1,01');
  assert.equal(format(2.675, '0.00'), '2,68');
});

test('科学计数法、分数和转义/填充字符', () => {
  assert.equal(format(1234567.891, '0.00E+00'), '1,23E+06');
  assert.equal(format(1234, '0.00E-00'), '1,23E03');
  assert.equal(format(0.000123, '0.00E-00'), '1,23E-04');
  assert.equal(format(0, '0.00E+00'), '0,00E+00');
  assert.equal(format(1.25, '# ?/?'), '1 1/4');
  assert.equal(format(1.25, '# ?/8'), '1 2/8');
  assert.equal(format(1.3, '# ?/8'), '1 2/8');
  assert.equal(format(2.999, '# ?/?'), '3');
  assert.equal(format(2.999, '# ?/8'), '3');
  assert.equal(format(1.5, '0.00 "kg"'), '1,50 kg');
  assert.equal(format(1.5, '0.00\\ kg'), '1,50 kg');
  assert.equal(format(1234.5, '0.00_);(0.00)'), '1234,50 ');
  assert.equal(format(-1234.5, '0.00_);(0.00)'), '(1234,50)');
  assert.equal(format('abc', '"texto: "@'), 'texto: abc');
  assert.equal(format(123, '@'), '123');
});

test('日期和时间：1900 系统、1904 系统、累计时间和 AM/PM', () => {
  assert.equal(format(46330, 'dd/mm/yyyy'), '04/11/2026');
  assert.equal(format(46330.75, 'yyyy-mm-dd hh:mm:ss'), '2026-11-04 18:00:00');
  assert.equal(format(2.5, '[h]:mm:ss'), '60:00:00');
  assert.equal(format(2.5, '[hh]:mm:ss'), '60:00:00');
  assert.equal(format(0.5, '[mm]:ss'), '720:00');
  assert.equal(format(0.5, 'mm:ss'), '00:00');
  assert.equal(format(0.5, 'hh:mm AM/PM'), '12:00 PM');
  assert.equal(format(0.75, 'hh:mm AM/PM'), '06:00 PM');
  assert.equal(format(0.500001, 'hh:mm:ss.0'), '12:00:00,1');
  // Excel 的 1900 系统保留虚构的 1900-02-29；LibreOffice 会少一天。
  assert.equal(format(0, 'dd/mm/yyyy'), '00/01/1900');
  assert.equal(format(1, 'dd/mm/yyyy'), '01/01/1900');
  assert.equal(format(60, 'dd/mm/yyyy'), '29/02/1900');
  assert.equal(format(61, 'dd/mm/yyyy'), '01/03/1900');
  assert.equal(
    formatNumberValue(0, 'dd/mm/yyyy', { date1904: true, locale: 'pt-BR' }),
    '01/01/1904',
  );
  assert.equal(
    formatNumberValue(1, 'dd/mm/yyyy', { date1904: true, locale: 'pt-BR' }),
    '02/01/1904',
  );
  assert.equal(
    formatNumberValue(44868, 'dd/mm/yyyy', {
      date1904: true,
      locale: 'pt-BR',
    }),
    '04/11/2026',
  );
  // 日期月名尊重格式里的 LCID；显式 numberLocale 只覆盖分隔符。
  assert.equal(format(46330, '[$-409]d-mmm-yy'), '4-Nov-26');
  assert.equal(format(46330, '[$-416]d-mmm-yy'), '4-nov-26');
  assert.equal(isDateFormat('dd/mm/yyyy'), true);
  assert.equal(isDateFormat('0.00%'), false);
  assert.equal(isDateFormat('General'), false);
});

test('General 保留原有通用数字行为', () => {
  assert.equal(format(1234567.891, 'General'), '1234567.891');
  assert.equal(format(42, undefined), '42');
  assert.equal(format(1.5, ''), '1.5');
  // General/@ 段自己保留负号，不能先取绝对值。
  assert.equal(format(-50, '0.00;General'), '-50');
  assert.equal(format(-50, '@'), '-50');
  assert.equal(format(-50, '0.00;@'), '-50');
  assert.equal(format(-50, '0.00;0.00'), '50,00');
});
