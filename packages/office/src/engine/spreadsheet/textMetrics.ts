// 共享的文本宽度估算，供解析阶段的行高计算和渲染阶段的换行排版复用。
// 默认表取自 Calibri（Carlito）11pt 的实际字形前进宽度；非默认字体按族
// 做一次整体缩放，避免用固定 0.5em 把西文小写字母估宽后让自动行高多出一行。

/** ASCII 32–126 的 Calibri 字形宽度，单位为 1/1000 em，每字符三位。 */
const CALIBRI_ASCII_WIDTHS =
  '226326401498507715682221303303498498250306252386507507507507' +
  '507507507507507507268268498498498463894579544533615488459631' +
  '623252319520420855646662517673543459487642567890519487468307' +
  '386307498498291479525423525498305471525229239455229799525527' +
  '525525349391335525452715433453395314460314498';

/** 按字体族给出相对 Calibri 的宽度缩放；缺省字体按 Calibri 处理。 */
function resolveFontWidthScale(fontFamily?: string) {
  const family = fontFamily?.toLowerCase() ?? '';
  if (/verdana/.test(family)) return 1.25;
  if (/tahoma/.test(family)) return 1.08;
  if (/segoe ui/.test(family)) return 1.1;
  if (/aptos narrow|aptosnarrow/.test(family)) return 0.97;
  if (/aptos/.test(family)) return 1.05;
  if (/arial|helvetica|liberation sans|nimbus sans|free sans/.test(family)) {
    return 1.1;
  }
  if (/times|liberation serif|nimbus roman/.test(family)) return 1.03;
  if (/courier|consolas|monaco|monospace/.test(family)) return 1.15;
  return 1;
}

/** 读取 ASCII 字符的 Calibri 宽度比例。 */
function calibriAsciiWidth(character: string) {
  const code = character.charCodeAt(0);
  if (code < 32 || code > 126) return undefined;
  const offset = (code - 32) * 3;
  return Number(CALIBRI_ASCII_WIDTHS.slice(offset, offset + 3)) / 1000;
}

/** 粗略估算单个字符宽度，避免为大量单元格创建 DOM 测量节点。 */
function estimateSpreadsheetCharacterWidth(
  character: string,
  fontSize: number,
  widthScale: number,
) {
  const ascii = calibriAsciiWidth(character);
  if (ascii !== undefined) return fontSize * ascii * widthScale;
  if (/\s/.test(character)) return fontSize * 0.226 * widthScale;
  if (
    /[\u2e80-\u9fff\uf900-\ufaff\uff01-\uff60\uffe0-\uffe6]/.test(character)
  ) {
    return fontSize;
  }
  if (/[MW]/.test(character)) return fontSize * 0.9 * widthScale;
  if (/[CDGOQ]/.test(character)) return fontSize * 0.75 * widthScale;
  if (/[PFLT]/.test(character)) return fontSize * 0.57 * widthScale;
  if (/[IJ]/.test(character)) return fontSize * 0.36 * widthScale;
  if (/[A-Z]/.test(character)) return fontSize * 0.554 * widthScale;
  if (/[0-9]/.test(character)) return fontSize * 0.507 * widthScale;
  if (/[a-z]/.test(character)) return fontSize * 0.456 * widthScale;
  if (/[.,;:!?\-()[\]/]/.test(character)) return fontSize * 0.31 * widthScale;
  return fontSize * 0.5 * widthScale;
}

/** 粗略估算单行文本宽度。 */
export function estimateSpreadsheetLineWidth(
  value: string,
  fontSize: number,
  fontFamily?: string,
) {
  const widthScale = resolveFontWidthScale(fontFamily);
  return [...value].reduce(
    (width, character) =>
      width +
      estimateSpreadsheetCharacterWidth(character, fontSize, widthScale),
    0,
  );
}

/** 按空白优先、超长单词按字符拆分的规则估算换行数量。 */
export function estimateSpreadsheetWrappedLineCount(
  value: string,
  fontSize: number,
  availableWidth: number,
  fontFamily?: string,
) {
  const widthScale = resolveFontWidthScale(fontFamily);
  let lineCount = 0;
  value.split(/\r?\n/).forEach((sourceLine) => {
    const tokens = sourceLine.match(/\s+|\S+/g) ?? [''];
    let currentWidth = 0;
    lineCount += 1;
    tokens.forEach((token) => {
      const tokenWidth = [...token].reduce(
        (width, character) =>
          width +
          estimateSpreadsheetCharacterWidth(character, fontSize, widthScale),
        0,
      );
      if (currentWidth > 0 && currentWidth + tokenWidth > availableWidth) {
        lineCount += 1;
        currentWidth = 0;
      }
      if (tokenWidth <= availableWidth) {
        currentWidth += tokenWidth;
        return;
      }
      [...token].forEach((character) => {
        const characterWidth = estimateSpreadsheetCharacterWidth(
          character,
          fontSize,
          widthScale,
        );
        if (
          currentWidth > 0 &&
          currentWidth + characterWidth > availableWidth
        ) {
          lineCount += 1;
          currentWidth = 0;
        }
        currentWidth += characterWidth;
      });
    });
  });
  return Math.max(1, lineCount);
}
