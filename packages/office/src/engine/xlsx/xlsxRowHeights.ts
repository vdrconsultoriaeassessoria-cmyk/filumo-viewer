import { estimateSpreadsheetWrappedLineCount } from '../spreadsheet/textMetrics';
import type { SpreadsheetCell, SpreadsheetMerge } from '../spreadsheet/types';

/** 只读取列宽和索引，兼容 XLSX 物化路径中可选的 hidden 字段。 */
type ColumnWidth = {
  index: number;
  width: number;
};

/** 与单元格左右各 2px 内边距一致，估算可用文本宽度时扣除。 */
const CELL_HORIZONTAL_INSET = 5;
/** LibreOffice/Excel 自动行高在文本行之外保留的固定垂直空间。 */
const CELL_VERTICAL_PADDING = 3;
/** 未显式指定字号时使用 Excel 默认的 11pt。 */
const DEFAULT_FONT_SIZE = 11 * (96 / 72);
/** 单行文本使用字体的行高比例；与 LibreOffice 对 Calibri 的计算一致。 */
const SINGLE_LINE_HEIGHT_RATIO = 1.21;

/** 计算自动行高时需要的单元格、列和合并信息。 */
export type XlsxAutoRowHeightInput = {
  /** 参与计算的稀疏单元格；只读取有显示值的项目。 */
  cells: Iterable<SpreadsheetCell>;
  /** 已知列宽；未出现的列使用工作表默认列宽。 */
  columns: readonly ColumnWidth[];
  /** 当前工作表的合并区域。 */
  merges?: readonly SpreadsheetMerge[];
  /** 工作表默认列宽，单位为像素。 */
  defaultColumnWidth: number;
  /** 工作表默认行高，单位为像素。 */
  defaultRowHeight: number;
  /** 工作表 Normal 字体的字号，单位为像素。 */
  defaultFontSize?: number;
  /** 源文件显式写入过行高的行索引，不能覆盖。 */
  explicitRowIndexes?: ReadonlySet<number>;
  /** 源文件隐藏的行索引，不参与自动增高。 */
  hiddenRowIndexes?: ReadonlySet<number>;
};

type MergeBounds = {
  startRow: number;
  startColumn: number;
  endRow: number;
  endColumn: number;
};

function mergeKey(row: number, column: number) {
  return `${row}:${column}`;
}

/**
 * 按字体大小、换行和合并宽度计算需要自动增高的行。
 *
 * 返回的行高只包含比默认行高大的项目；调用方应保留显式 `ht` 和隐藏行。
 * 合并单元格的可用高度跨越多行，差值补到合并区域最后一个可见行，避免
 * 每一行都按整段文本重复增高。
 */
export function computeXlsxAutoRowHeights({
  cells,
  columns,
  merges = [],
  defaultColumnWidth,
  defaultRowHeight,
  defaultFontSize = DEFAULT_FONT_SIZE,
  explicitRowIndexes = new Set<number>(),
  hiddenRowIndexes = new Set<number>(),
}: XlsxAutoRowHeightInput) {
  const columnWidths = new Map(
    columns.map((column) => [column.index, Math.max(0, column.width)]),
  );
  const widthAt = (column: number) =>
    columnWidths.get(column) ?? defaultColumnWidth;
  const mergeByRoot = new Map<string, MergeBounds>();
  const mergedPositions = new Set<string>();
  merges.forEach((merge) => {
    const bounds = {
      startRow: merge.startRow,
      startColumn: merge.startColumn,
      endRow: merge.endRow,
      endColumn: merge.endColumn,
    };
    mergeByRoot.set(mergeKey(bounds.startRow, bounds.startColumn), bounds);
    for (let row = bounds.startRow; row <= bounds.endRow; row += 1) {
      for (
        let column = bounds.startColumn;
        column <= bounds.endColumn;
        column += 1
      ) {
        if (row !== bounds.startRow || column !== bounds.startColumn) {
          mergedPositions.add(mergeKey(row, column));
        }
      }
    }
  });

  const heights = new Map<number, number>();
  const heightAt = (row: number) =>
    heights.get(row) ?? defaultRowHeight;

  const requiredHeight = (cell: SpreadsheetCell, width: number) => {
    const fontSize = cell.style?.fontSize ?? defaultFontSize;
    const wrapped = Boolean(cell.style?.wrapText);
    const lineCount =
      wrapped || cell.value.includes('\n')
        ? estimateSpreadsheetWrappedLineCount(
            cell.value,
            fontSize,
            Math.max(1, width - CELL_HORIZONTAL_INSET),
            cell.style?.fontFamily,
          )
        : 1;
    return lineCount === 1
      ? Math.round(fontSize * SINGLE_LINE_HEIGHT_RATIO)
      : Math.round(lineCount * fontSize + CELL_VERTICAL_PADDING);
  };

  const canGrow = (row: number) =>
    !explicitRowIndexes.has(row) && !hiddenRowIndexes.has(row);
  const mergedCells: Array<{ cell: SpreadsheetCell; merge: MergeBounds }> = [];

  for (const cell of cells) {
    if (!cell.value || cell.hiddenByMerge) continue;
    const key = mergeKey(cell.rowIndex, cell.columnIndex);
    if (mergedPositions.has(key)) continue;
    if (cell.style?.shrinkToFit && !cell.style.wrapText) continue;

    const merge = mergeByRoot.get(key);
    if (merge) {
      mergedCells.push({ cell, merge });
      continue;
    }

    if (!canGrow(cell.rowIndex)) continue;
    const required = requiredHeight(cell, widthAt(cell.columnIndex));
    if (required > heightAt(cell.rowIndex)) {
      heights.set(cell.rowIndex, required);
    }
  }

  // 合并单元格最后处理，让同一行里普通单元格先撑高，再只补足差值。
  mergedCells.forEach(({ cell, merge }) => {
    let width = 0;
    for (
      let column = merge.startColumn;
      column <= merge.endColumn;
      column += 1
    ) {
      width += widthAt(column);
    }
    const required = requiredHeight(cell, width);
    let current = 0;
    let targetRow: number | undefined;
    for (let row = merge.startRow; row <= merge.endRow; row += 1) {
      if (hiddenRowIndexes.has(row)) continue;
      current += heightAt(row);
      if (canGrow(row)) targetRow = row;
    }
    if (targetRow === undefined || required <= current) return;
    heights.set(targetRow, heightAt(targetRow) + required - current);
  });

  const autoHeights = new Map<number, number>();
  heights.forEach((height, row) => {
    if (height > defaultRowHeight && canGrow(row)) {
      autoHeights.set(row, height);
    }
  });
  return autoHeights;
}
