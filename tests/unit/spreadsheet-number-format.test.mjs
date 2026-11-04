import { build } from 'esbuild';
import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import test from 'node:test';

const bundle = await build({
  stdin: {
    contents: `export {parseXlsx} from './packages/office/src/engine/xlsx/parseXlsx';
      export {parseXls} from './packages/office/src/engine/xls/parseXls';`,
    resolveDir: process.cwd(),
  },
  bundle: true,
  write: false,
  platform: 'node',
  format: 'esm',
});
const { parseXlsx, parseXls } = await import(
  'data:text/javascript;base64,' +
    Buffer.from(bundle.outputFiles[0].text).toString('base64')
);

const sourceBundle = await build({
  stdin: {
    contents: `export {profileXlsxArchive, readXlsxStructure} from './packages/office/src/engine/xlsx/readXlsxStructure';
      export {XlsxSpreadsheetSource} from './packages/office/src/engine/xlsx/XlsxSpreadsheetSource';
      export {WorkerSourceClient} from './packages/office/src/engine/parsing/runtime/source/WorkerSourceClient';
      export {OFFICE_PARSER_PROTOCOL_VERSION} from './packages/office/src/engine/parsing/protocol/version';`,
    resolveDir: process.cwd(),
  },
  bundle: true,
  write: false,
  platform: 'node',
  format: 'esm',
});
const {
  profileXlsxArchive,
  readXlsxStructure,
  XlsxSpreadsheetSource,
  WorkerSourceClient,
  OFFICE_PARSER_PROTOCOL_VERSION: protocolVersion,
} = await import(
  'data:text/javascript;base64,' +
    Buffer.from(sourceBundle.outputFiles[0].text).toString('base64')
);

const xlsSourceBundle = await build({
  stdin: {
    contents: `export {profileXlsArchive, readXlsStructure} from './packages/office/src/engine/xls/readXlsStructure';
      export {XlsSpreadsheetSource} from './packages/office/src/engine/xls/XlsSpreadsheetSource';`,
    resolveDir: process.cwd(),
  },
  bundle: true,
  write: false,
  platform: 'node',
  format: 'esm',
});
const { profileXlsArchive, readXlsStructure, XlsSpreadsheetSource } =
  await import(
    'data:text/javascript;base64,' +
      Buffer.from(xlsSourceBundle.outputFiles[0].text).toString('base64')
  );

const fixture = (name) =>
  new URL(`../fixtures/public/number-format/${name}`, import.meta.url);

async function readWorkbook(name, locale) {
  const bytes = await readFile(fixture(name));
  const file = new File([bytes], name);
  return name.endsWith('.xlsx')
    ? parseXlsx(file, undefined, undefined, locale)
    : parseXls(file, locale);
}

const currencyCases = [
  ['Real pt-BR (aspas)', 'R$ 1.234.567,89', 'R$ 1,234,567.89'],
  ['Real LCID 416', 'R$ 1.234.567,89', 'R$ 1,234,567.89'],
  ['Real negativo pt-BR', '-R$ 1.234,50', '-R$ 1,234.50'],
  ['Dolar', '$1.234.567,89', '$1,234,567.89'],
  ['Dolar LCID 409', '$1.234.567,89', '$1,234,567.89'],
  ['Euro', '€ 1.234.567,89', '€ 1,234,567.89'],
  ['Libra', '£1.234.567,89', '£1,234,567.89'],
  ['Numero com milhar', '1.234.567,89', '1,234,567.89'],
  ['Percentual', '12,34%', '12.34%'],
  ['Data dd/mm/aaaa', '04/11/2026', '04/11/2026'],
];

for (const name of ['currency-formats.xlsx', 'currency-formats.xls']) {
  test(`${name}: 10 个用例与 LibreOffice pt-BR 一致，en-US 分隔符相反`, async () => {
    for (const [locale, expectedIndex] of [
      ['pt-BR', 1],
      ['en-US', 2],
    ]) {
      const workbook = await readWorkbook(name, locale);
      const rows = workbook.sheets[0].rows;
      assert.equal(rows.length, 11);
      currencyCases.forEach((expected, index) => {
        assert.equal(rows[index + 1].cells[0].value, expected[0]);
        assert.equal(
          rows[index + 1].cells[2].value,
          expected[expectedIndex],
          `${expected[0]} (${locale})`,
        );
      });
    }
  });

  test(`${name}: rawValue 保留源文件数值，文本单元格不变`, async () => {
    const workbook = await readWorkbook(name, 'pt-BR');
    const rows = workbook.sheets[0].rows;
    assert.equal(rows[1].cells[2].rawValue, '1234567.891');
    assert.equal(rows[9].cells[2].rawValue, '0.1234');
    assert.equal(rows[10].cells[2].rawValue, '46330');
    assert.equal(rows[1].cells[0].value, 'Real pt-BR (aspas)');
    assert.equal(rows[1].cells[1].value, '"R$" #,##0.00');
  });
}

const builtinExpected = new Map([
  ['5', 'R$ 1.234.568 '],
  ['6', 'R$ 1.234.568 '],
  ['7', 'R$ 1.234.567,89 '],
  ['8', 'R$ 1.234.567,89 '],
  ['9', '123456789%'],
  ['10', '123456789,10%'],
  ['14', '4/11/2026'],
  ['37', '1.234.568 '],
  ['38', '1.234.568 '],
  ['39', '1.234.567,89 '],
  ['40', '1.234.567,89 '],
  ['41', ' 1.234.568 '],
  ['42', ' R$ 1.234.568 '],
  ['43', ' 1.234.567,89 '],
  ['44', ' R$ 1.234.567,89 '],
]);

for (const name of ['builtin-formats.xlsx', 'builtin-formats.xls']) {
  test(`${name}: 内置 numFmtId 与 LibreOffice pt-BR 一致`, async () => {
    const workbook = await readWorkbook(name, 'pt-BR');
    const rows = workbook.sheets[0].rows;
    assert.equal(rows.length, builtinExpected.size + 1);
    for (const row of rows.slice(1)) {
      const id = row.cells[0].value;
      assert.equal(
        row.cells[2].value,
        builtinExpected.get(id),
        `numFmtId ${id}`,
      );
    }
  });
}

for (const name of ['date1904.xlsx', 'date1904.xls']) {
  test(`${name}: 读取 1904 日期系统`, async () => {
    const workbook = await readWorkbook(name, 'pt-BR');
    const rows = workbook.sheets[0].rows;
    assert.equal(rows[1].cells[1].value, '04/11/2026');
    assert.equal(rows[2].cells[1].value, '01/01/1904');
    assert.equal(rows[3].cells[1].value, '02/01/1904');
  });
}

for (const name of ['misc-formats.xlsx', 'misc-formats.xls']) {
  test(`${name}: 文本、布尔、General、普通格式和错误值`, async () => {
    const workbook = await readWorkbook(name, 'pt-BR');
    const rows = workbook.sheets[0].rows;
    assert.equal(rows[1].cells[1].value, 'hello');
    assert.equal(rows[2].cells[1].value, 'TRUE');
    assert.equal(rows[3].cells[1].value, '1234567.891');
    assert.equal(rows[4].cells[1].value, '1.234,50');
    assert.equal(rows[5].cells[1].value, '#DIV/0!');
  });
}

test('不传 numberLocale 时 General 单元格保持 HEAD 行为', async () => {
  const workbook = await readWorkbook('misc-formats.xlsx', undefined);
  assert.equal(workbook.sheets[0].rows[3].cells[1].value, '1234567.891');
});

test('XLSX 按需读取路径同样应用数字格式', async () => {
  const bytes = await readFile(fixture('currency-formats.xlsx'));
  const archive = await profileXlsxArchive(
    new File([bytes], 'currency-formats.xlsx'),
  );
  let source;
  try {
    const { context } = await readXlsxStructure(
      archive,
      'test-xlsx-source',
      undefined,
      'pt-BR',
    );
    source = new XlsxSpreadsheetSource(context);
    const sheetId = context.descriptors[0].id;
    await source.ensureSheet(sheetId);
    const range = await source.getRange(sheetId, {
      startRow: 1,
      endRow: 11,
      startColumn: 1,
      endColumn: 3,
    });
    const cell = (ref) => range.cells.find((item) => item.ref === ref);
    assert.equal(cell('C2').value, 'R$ 1.234.567,89');
    assert.equal(cell('C4').value, '-R$ 1.234,50');
    assert.equal(cell('C10').value, '12,34%');
    assert.equal(cell('C11').value, '04/11/2026');
    assert.equal(cell('C2').rawValue, '1234567.891');
  } finally {
    // Source.dispose 关闭 Reader；构造 Source 前失败时直接关闭归档。
    await (source ? source.dispose() : archive.reader.close());
  }
});

test('XLS 按需读取路径同样应用数字格式', async () => {
  const bytes = await readFile(fixture('currency-formats.xls'));
  const archive = await profileXlsArchive(
    new File([bytes], 'currency-formats.xls'),
  );
  let source;
  try {
    const result = await readXlsStructure(
      archive,
      'test-xls-source',
      undefined,
      'pt-BR',
    );
    source = new XlsSpreadsheetSource(result.structure);
    const sheetId = result.structure.descriptors[0].id;
    await source.ensureSheet(sheetId);
    const range = await source.getRange(sheetId, {
      startRow: 1,
      endRow: 11,
      startColumn: 1,
      endColumn: 3,
    });
    const cell = (ref) => range.cells.find((item) => item.ref === ref);
    assert.equal(cell('C2').value, 'R$ 1.234.567,89');
    assert.equal(cell('C4').value, '-R$ 1.234,50');
    assert.equal(cell('C10').value, '12,34%');
    assert.equal(cell('C11').value, '04/11/2026');
    assert.equal(cell('C2').rawValue, '1234567.891');
  } finally {
    await (source ? source.dispose() : archive.reader.close());
  }
});

test('numberLocale 随 source-open 消息传入 Worker', async () => {
  const listeners = new Map();
  const sent = [];
  const worker = {
    addEventListener(type, listener) {
      listeners.set(type, listener);
      if (type === 'message') {
        setTimeout(
          () =>
            listener({
              data: { type: 'worker-ready', version: protocolVersion },
            }),
          0,
        );
      }
    },
    removeEventListener(type) {
      listeners.delete(type);
    },
    postMessage(message) {
      sent.push(message);
      if (message.type === 'source-open') {
        queueMicrotask(() =>
          listeners.get('message')?.({
            data: {
              type: 'source-opened',
              version: protocolVersion,
              taskId: message.taskId,
              documentSessionId: message.documentSessionId,
              requestId: message.requestId,
              result: { available: false },
            },
          }),
        );
      }
    },
    terminate() {},
  };
  const client = new WorkerSourceClient('fixture', () => worker, 100);
  try {
    const result = await client.openSource(
      new File([new Uint8Array([0x50, 0x4b, 3, 4])], 'fixture.xlsx'),
      'xlsx',
      undefined,
      { numberLocale: 'pt-BR' },
    );
    assert.equal(result.available, false);
    const openMessage = sent.find((message) => message.type === 'source-open');
    assert.equal(openMessage.numberLocale, 'pt-BR');
  } finally {
    await client.dispose();
  }
});
