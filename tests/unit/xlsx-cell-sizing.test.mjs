import { build } from 'esbuild';
import assert from 'node:assert/strict';
import { readFileSync } from 'node:fs';
import test from 'node:test';

const result = await build({
  stdin: {
    contents: `
      export { parseXlsx } from './packages/office/src/engine/xlsx/parseXlsx';
      export { parseXls } from './packages/office/src/engine/xls/parseXls';
      export { loadXlsxEntries } from './packages/office/src/engine/xlsx/archive';
      export { parseXlsxSheetStream } from './packages/office/src/engine/xlsx/parseXlsxSheetStream';
      export { readMaterializedXlsxSharedStrings } from './packages/office/src/engine/xlsx/parseXlsxSheet';
      export { parseStyles, excelWidthToPx, resolveXlsxMaxDigitWidth } from './packages/office/src/engine/xlsx/xlsxCellFormatting';
      export { readOfficeTheme } from './packages/office/src/engine/ooxml/theme';
    `,
    resolveDir: process.cwd(),
    loader: 'ts',
  },
  bundle: true,
  write: false,
  format: 'esm',
  platform: 'node',
});
const {
  parseXlsx,
  parseXls,
  loadXlsxEntries,
  parseXlsxSheetStream,
  readMaterializedXlsxSharedStrings,
  parseStyles,
  excelWidthToPx,
  resolveXlsxMaxDigitWidth,
  readOfficeTheme,
} = await import(
  'data:text/javascript;base64,' +
    Buffer.from(result.outputFiles[0].text).toString('base64')
);

const FIXTURE = 'tests/fixtures/office/xlsx-sizing.xlsx';
const CALIBRI_11 = 11 * (96 / 72);

function fixtureFile() {
  const bytes = readFileSync(FIXTURE);
  return new File([bytes], 'xlsx-sizing.xlsx', {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

function xlsFixtureFile() {
  const bytes = readFileSync('tests/fixtures/office/xls-sizing.xls');
  return new File([bytes], 'xls-sizing.xls', {
    type: 'application/vnd.ms-excel',
  });
}

function readEntry(entries, path) {
  const value = entries.get(path);
  if (typeof value === 'string') return value;
  if (value instanceof Uint8Array) return new TextDecoder().decode(value);
  return '';
}

function createReader(entries) {
  return {
    has: (path) => entries.has(path),
    list: (prefix = '') =>
      [...entries.keys()]
        .filter((path) => path.startsWith(prefix))
        .map((path) => ({ path, size: 0 })),
    readText: async (path) => readEntry(entries, path),
    readBinary: async (path) => {
      const value = entries.get(path);
      return typeof value === 'string'
        ? new TextEncoder().encode(value)
        : value ?? new Uint8Array();
    },
    readBlob: async (path) => new Blob([readEntry(entries, path)]),
    openStream: async (path) => new Blob([readEntry(entries, path)]).stream(),
    readStream: async (path) => readEntry(entries, path),
  };
}

test('列宽按 Normal 字体数字宽度换算，不再固定为 7px', () => {
  assert.equal(excelWidthToPx(25.5, 64, 7.4), 189);
  assert.equal(excelWidthToPx(8, 64, 7.4), 59);
  assert.ok(
    Math.abs(
      resolveXlsxMaxDigitWidth({
        fontSize: CALIBRI_11,
        fontFamily: 'Calibri',
      }) - 7.4,
    ) < 0.01,
  );
  assert.ok(
    Math.abs(
      resolveXlsxMaxDigitWidth({
        fontSize: 9 * (96 / 72),
        fontFamily: 'Verdana',
      }) - 7.64,
    ) < 0.02,
  );
});

test('物化解析使用 Normal 字体、baseColWidth 并自动撑高无 ht 的行', async () => {
  const workbook = await parseXlsx(fixtureFile());
  const sizing = workbook.sheets.find((sheet) => sheet.name === 'Sizing');
  const noCols = workbook.sheets.find((sheet) => sheet.name === 'NoCols');
  const baseCol = workbook.sheets.find((sheet) => sheet.name === 'BaseCol');
  assert.ok(sizing && noCols && baseCol);

  assert.equal(sizing.columns[0].width, 189);
  assert.equal(sizing.columns[1].width, 148);
  assert.equal(sizing.columns[2].width, 74);
  assert.equal(sizing.columns[4].width, 64);
  assert.equal(sizing.rows[0].height, 40);
  assert.equal(sizing.rows[1].height, 62);
  assert.equal(sizing.rows[2].height, 23);
  assert.equal(sizing.rows[3].height, 32);
  assert.ok(sizing.rows[4].height > 20);

  assert.equal(noCols.defaultColumnWidth, 64);
  assert.equal(noCols.columns[0].width, 64);
  assert.equal(baseCol.defaultColumnWidth, 79);
  assert.equal(baseCol.columns[0].width, 79);
});

test('流式解析在 collectCells=false 时也计算换行行高', async () => {
  const entries = await loadXlsxEntries(fixtureFile());
  const reader = createReader(entries);
  const styles = parseStyles(
    readEntry(entries, 'xl/styles.xml'),
    readOfficeTheme(readEntry(entries, 'xl/theme/theme1.xml')),
  );
  const shared = readMaterializedXlsxSharedStrings(
    readEntry(entries, 'xl/sharedStrings.xml'),
  );
  const context = {
    sessionId: 'test',
    reader,
    relationships: {},
    styles,
    theme: readOfficeTheme(readEntry(entries, 'xl/theme/theme1.xml')),
    sharedStrings: {
      resolveMany: async (indices) =>
        new Map(indices.map((index) => [index, shared[index] ?? ''])),
    },
    descriptors: [],
    definedNames: {},
  };
  const descriptor = {
    id: 'sizing',
    name: 'Sizing',
    path: 'xl/worksheets/sheet1.xml',
    kind: 'worksheet',
    rowCount: 1,
    columnCount: 1,
    revision: 1,
    status: 'estimated',
    sheetBytes: 1024,
    relsPath: 'xl/worksheets/_rels/sheet1.xml.rels',
    performance: { gridMode: 'virtual' },
  };
  const parsed = await parseXlsxSheetStream(context, descriptor);
  assert.equal(parsed.layout.defaultColumnWidth, 64);
  assert.equal(
    parsed.layout.columns.find((column) => column.index === 1)?.width,
    189,
  );
  assert.equal(
    parsed.layout.columns.find((column) => column.index === 2)?.width,
    148,
  );
  const rows = new Map(parsed.layout.rows.map((row) => [row.index, row.height]));
  assert.equal(rows.get(1), 40);
  assert.equal(rows.get(2), 62);
  assert.equal(rows.get(3), 23);
  assert.equal(rows.get(4), 32);
  assert.ok((rows.get(5) ?? 20) > 20);
});

test('BIFF8 .xls 使用同一 Normal 字体列宽换算', async () => {
  const workbook = await parseXls(xlsFixtureFile());
  const sizing = workbook.sheets.find((sheet) => sheet.name === 'Sizing');
  assert.ok(sizing);
  assert.equal(sizing.columns[0].width, 189);
  assert.equal(sizing.columns[1].width, 148);
  assert.equal(sizing.columns[2].width, 74);
  assert.equal(sizing.rows[0].height, 40);
  assert.equal(sizing.rows[1].height, 61);
  assert.equal(sizing.rows[2].height, 23);
  assert.equal(sizing.rows[3].height, 32);
  assert.ok(sizing.rows[4].height > 20);
});
