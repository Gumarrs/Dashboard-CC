import fs from 'node:fs';
import { MessageChannel, receiveMessageOnPort, Worker } from 'node:worker_threads';
import vm from 'node:vm';
import zlib from 'node:zlib';
import PDFDocument from 'pdfkit';

const A4_WIDTH_PT = 595.28;
const A4_HEIGHT_PT = 841.89;
const MARGIN_PT = 56.69; // 2cm in points
const CONTENT_WIDTH_PT = A4_WIDTH_PT - MARGIN_PT * 2; // ~481.9pt

const JB_MONO_REGULAR = '/usr/share/fonts/truetype/jetbrains-mono/JetBrainsMono-Regular.ttf';
const JB_MONO_BOLD = '/usr/share/fonts/truetype/jetbrains-mono/JetBrainsMono-Bold.ttf';
const LIB_SANS_REGULAR = '/usr/share/fonts/truetype/liberation/LiberationSans-Regular.ttf';
const LIB_SANS_BOLD = '/usr/share/fonts/truetype/liberation/LiberationSans-Bold.ttf';
const DJ_SANS_REGULAR = '/usr/share/fonts/truetype/dejavu/DejaVuSans.ttf';
const DJ_SANS_BOLD = '/usr/share/fonts/truetype/dejavu/DejaVuSans-Bold.ttf';

export interface RichRun {
  text: string;
  bold: boolean;
  color: string;
  fontSize: number;
}

export interface ParsedCell {
  colspan: number;
  widthPt?: number;
  align: 'left' | 'center' | 'right' | 'justify';
  bg?: string;
  defaultColor: string;
  defaultFontSize: number;
  defaultBold: boolean;
  lines: RichRun[][];
  isHeader: boolean;
}

export type PdfBlock =
  | {
      kind: 'p';
      hasBreak: boolean;
      fontSize: number;
      isBold: boolean;
      color: string;
      marginTopPt: number;
      marginBottomPt: number;
      hasDashedBottom: boolean;
      isPre: boolean;
      rawText: string;
      trimmed: string;
    }
  | {
      kind: 'logo';
      base64: string;
      widthPt: number;
      marginBottomPt: number;
    }
  | {
      kind: 'data-table';
      totalWidthPt?: number;
      headRows: ParsedCell[][];
      bodyRows: ParsedCell[][];
    }
  | {
      kind: 'layout-table';
      bodyRows: ParsedCell[][];
      marginTopPt: number;
      marginBottomPt: number;
    };

// pdfkit mendekode PNG secara asinkron; PNG rusak membuat dokumen tidak pernah selesai (timeout).
// Maka gambar divalidasi lebih dulu dan dilewati bila tidak bisa didekode.
function isDecodableImage(b64: string): boolean {
  try {
    const buf = Buffer.from(b64, 'base64');
    if (buf.length > 3 && buf[0] === 0xff && buf[1] === 0xd8) return true; // JPEG
    if (buf.length < 33 || buf.readUInt32BE(0) !== 0x89504e47) return false;
    const idat: Buffer[] = [];
    let i = 8;
    while (i + 12 <= buf.length) {
      const len = buf.readUInt32BE(i);
      const type = buf.toString('ascii', i + 4, i + 8);
      if (i + 12 + len > buf.length) return false;
      if (type === 'IDAT') idat.push(buf.subarray(i + 8, i + 8 + len));
      if (type === 'IEND') break;
      i += 12 + len;
    }
    if (!idat.length) return false;
    zlib.inflateSync(Buffer.concat(idat));
    return true;
  } catch {
    return false;
  }
}

function decodeHtmlEntities(input: string): string {
  return String(input || '')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/&#(\d+);/g, (_m, dec) => String.fromCharCode(Number(dec)))
    .replace(/&#x([0-9a-f]+);/gi, (_m, hex) => String.fromCharCode(parseInt(hex, 16)));
}

function sanitizeTextForPdf(text: string, usingUnicodeFonts: boolean): string {
  let out = String(text || '').replace(/\u00a0/g, ' ');
  if (usingUnicodeFonts) {
    return out.replace(/[\u{1F000}-\u{1FFFF}]/gu, '').replace(/[\u2600-\u27BF]/g, '');
  }
  out = out
    .replace(/\u2022/g, '*')
    .replace(/[\u2013\u2014]/g, '-')
    .replace(/[\u2018\u2019]/g, "'")
    .replace(/[\u201C\u201D]/g, '"')
    .replace(/\u2192/g, '->')
    .replace(/\u2265/g, '>=')
    .replace(/\u2264/g, '<=');
  return out.replace(/[^\x20-\x7E\xA0-\xFF\n]/g, ' ');
}

function parseStyleAttr(styleStr: string): Record<string, string> {
  const out: Record<string, string> = {};
  for (const part of String(styleStr || '').split(';')) {
    const colon = part.indexOf(':');
    if (colon === -1) continue;
    const key = part.slice(0, colon).trim().toLowerCase();
    const val = part.slice(colon + 1).trim();
    if (key) out[key] = val;
  }
  return out;
}

function parsePtValue(val?: string): number | undefined {
  if (!val) return undefined;
  const ptM = /([\d.]+)\s*pt/i.exec(val);
  if (ptM) return parseFloat(ptM[1]);
  const pxM = /([\d.]+)\s*px/i.exec(val);
  if (pxM) return parseFloat(pxM[1]) * 0.75;
  return undefined;
}

function parseMarginsPt(val?: string): { top: number; bottom: number } {
  if (!val) return { top: 0, bottom: 0 };
  const tokens = val.trim().split(/\s+/);
  const toPt = (s?: string) => parsePtValue(s) || 0;
  if (tokens.length === 1) {
    const v = toPt(tokens[0]);
    return { top: v, bottom: v };
  }
  if (tokens.length === 2) {
    const v = toPt(tokens[0]);
    return { top: v, bottom: v };
  }
  return { top: toPt(tokens[0]), bottom: toPt(tokens[2]) };
}

function normalizeHexColor(c?: string): string | undefined {
  if (!c) return undefined;
  const clean = c.trim();
  if (/^#[0-9a-f]{6}$/i.test(clean)) return clean;
  if (/^#[0-9a-f]{3}$/i.test(clean)) {
    return '#' + clean[1] + clean[1] + clean[2] + clean[2] + clean[3] + clean[3];
  }
  return undefined;
}

function parseInlineRuns(
  innerHtml: string,
  baseColor: string,
  baseSize: number,
  baseBold: boolean,
  usingUnicodeFonts: boolean
): RichRun[][] {
  const linesHtml = String(innerHtml || '').split(/<br\s*\/?>/i);
  return linesHtml.map(lineHtml => {
    const runs: RichRun[] = [];
    const stack: Array<{ bold: boolean; color: string; fontSize: number }> = [
      { bold: baseBold, color: baseColor, fontSize: baseSize }
    ];
    const tokenRe = /<(\/?)(b|strong|span)\b([^>]*)>|([^<]+)/gi;
    let m: RegExpExecArray | null;
    while ((m = tokenRe.exec(lineHtml)) !== null) {
      if (m[4] !== undefined) {
        const txt = sanitizeTextForPdf(decodeHtmlEntities(m[4]), usingUnicodeFonts);
        if (txt) {
          const cur = stack[stack.length - 1];
          runs.push({ text: txt, bold: cur.bold, color: cur.color, fontSize: cur.fontSize });
        }
      } else {
        const isClose = m[1] === '/';
        const tag = m[2].toLowerCase();
        if (isClose) {
          if (stack.length > 1) stack.pop();
        } else {
          const parent = stack[stack.length - 1];
          let nextBold = parent.bold || tag === 'b' || tag === 'strong';
          let nextColor = parent.color;
          let nextSize = parent.fontSize;
          const stM = /style\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(m[3] || '');
          if (stM) {
            const st = parseStyleAttr(stM[1] || stM[2] || '');
            if (st['font-weight'] && /bold|[6-9]00/i.test(st['font-weight'])) nextBold = true;
            const c = normalizeHexColor(st['color']);
            if (c) nextColor = c;
            const fsPt = parsePtValue(st['font-size']);
            if (fsPt) nextSize = fsPt;
          }
          stack.push({ bold: nextBold, color: nextColor, fontSize: nextSize });
        }
      }
    }
    return runs;
  });
}

function findMatchingCloseTag(html: string, openTagEndIdx: number, tagName: string): number {
  const tagRe = new RegExp(`<(\\/?)${tagName}\\b[^>]*>`, 'gi');
  tagRe.lastIndex = openTagEndIdx;
  let depth = 1;
  let m: RegExpExecArray | null;
  while ((m = tagRe.exec(html)) !== null) {
    if (m[1] === '/') {
      depth--;
      if (depth === 0) return m.index;
    } else {
      depth++;
    }
  }
  return html.length;
}

function extractTopLevelBlocks(
  bodyHtml: string
): Array<{ type: 'p' | 'table'; openAttrs: string; innerHtml: string }> {
  const blocks: Array<{ type: 'p' | 'table'; openAttrs: string; innerHtml: string }> = [];
  let pos = 0;
  const openRe = /<(p|table)\b([^>]*)>/gi;
  while (pos < bodyHtml.length) {
    openRe.lastIndex = pos;
    const m = openRe.exec(bodyHtml);
    if (!m) break;
    const tag = m[1].toLowerCase() as 'p' | 'table';
    const openAttrs = m[2] || '';
    const innerStart = m.index + m[0].length;
    const closeStart = findMatchingCloseTag(bodyHtml, innerStart, tag);
    const closeTag = `</${tag}>`;
    const nextPos = bodyHtml.toLowerCase().startsWith(closeTag, closeStart)
      ? closeStart + closeTag.length
      : closeStart;
    blocks.push({
      type: tag,
      openAttrs,
      innerHtml: bodyHtml.slice(innerStart, closeStart)
    });
    pos = nextPos;
  }
  return blocks;
}

function parseCellElement(
  tagName: string,
  attrs: string,
  innerHtml: string,
  usingUnicodeFonts: boolean
): ParsedCell {
  const isHeader = tagName === 'th';
  const stM = /style\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(attrs);
  const st = parseStyleAttr(stM ? stM[1] || stM[2] || '' : '');
  const colSpanM = /colspan\s*=\s*["']?(\d+)/i.exec(attrs);
  const colspan = colSpanM ? Math.max(1, parseInt(colSpanM[1], 10)) : 1;

  let widthPt = parsePtValue(st['width']);
  if (widthPt === undefined) {
    const wAttrM = /\bwidth\s*=\s*["']?(\d+)/i.exec(attrs);
    if (wAttrM) widthPt = parseFloat(wAttrM[1]) * 0.75;
  }

  const alignRaw = (st['text-align'] || '').toLowerCase();
  const align: ParsedCell['align'] =
    alignRaw === 'right'
      ? 'right'
      : alignRaw === 'center'
      ? 'center'
      : alignRaw === 'justify'
      ? 'justify'
      : 'left';
  const bg = normalizeHexColor(st['background'] || st['background-color']);
  const defaultColor = normalizeHexColor(st['color']) || (isHeader ? '#ffffff' : '#111827');
  const defaultFontSize = parsePtValue(st['font-size']) || (isHeader ? 8 : 9);
  const defaultBold = isHeader || /bold/i.test(st['font-weight'] || '');

  const lines = parseInlineRuns(innerHtml, defaultColor, defaultFontSize, defaultBold, usingUnicodeFonts);

  return {
    colspan,
    widthPt,
    align,
    bg,
    defaultColor,
    defaultFontSize,
    defaultBold,
    lines,
    isHeader
  };
}

function hasUnicodeFonts(): boolean {
  const hasMono = fs.existsSync(JB_MONO_REGULAR) && fs.existsSync(JB_MONO_BOLD);
  const hasSans =
    (fs.existsSync(LIB_SANS_REGULAR) && fs.existsSync(LIB_SANS_BOLD)) ||
    (fs.existsSync(DJ_SANS_REGULAR) && fs.existsSync(DJ_SANS_BOLD));
  return hasMono && hasSans;
}

export function parseExportHtmlToBlocks(html: string, usingUnicodeFonts = hasUnicodeFonts()): PdfBlock[] {
  const bodyMatch = /<body\b[^>]*>([\s\S]*)<\/body>/i.exec(html);
  const bodyHtml = bodyMatch ? bodyMatch[1] : html;
  const rawBlocks = extractTopLevelBlocks(bodyHtml);
  const out: PdfBlock[] = [];

  for (const blk of rawBlocks) {
    if (blk.type === 'p') {
      const stM = /style\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(blk.openAttrs);
      const st = parseStyleAttr(stM ? stM[1] || stM[2] || '' : '');
      const margins = parseMarginsPt(st['margin']);
      const rawText = sanitizeTextForPdf(
        decodeHtmlEntities(blk.innerHtml.replace(/<[^>]+>/g, '')),
        usingUnicodeFonts
      );
      out.push({
        kind: 'p',
        hasBreak: /always/i.test(st['page-break-before'] || ''),
        fontSize: parsePtValue(st['font-size']) || 9,
        isBold: /bold/i.test(st['font-weight'] || '') || /^\s*<(b|strong)\b/i.test(blk.innerHtml),
        color: normalizeHexColor(st['color']) || '#111827',
        marginTopPt: margins.top,
        marginBottomPt: margins.bottom,
        hasDashedBottom: /dashed/i.test(st['border-bottom'] || ''),
        isPre: /pre/i.test(st['white-space'] || ''),
        rawText,
        trimmed: rawText.trim()
      });
      continue;
    }

    const stM = /style\s*=\s*(?:"([^"]*)"|'([^']*)')/i.exec(blk.openAttrs);
    const st = parseStyleAttr(stM ? stM[1] || stM[2] || '' : '');
    const totalWidthPt = parsePtValue(st['width']);
    const margins = parseMarginsPt(st['margin']);

    const imgM = /<img\b[^>]*src\s*=\s*["'](data:image\/(?:png|jpeg|jpg);base64,([^"']+))["'][^>]*>/i.exec(
      blk.innerHtml
    );
    if (imgM && isDecodableImage(imgM[2])) {
      let widthPt = 67.5;
      const wM = /\bwidth\s*=\s*["']?(\d+)/i.exec(imgM[0]);
      if (wM) widthPt = parseFloat(wM[1]) * 0.75;
      out.push({
        kind: 'logo',
        base64: imgM[2],
        widthPt,
        marginBottomPt: margins.bottom || 6
      });
      continue;
    }

    const headRows: ParsedCell[][] = [];
    const bodyRows: ParsedCell[][] = [];

    const theadRe = /<thead\b[^>]*>([\s\S]*?)<\/thead>/gi;
    let thM: RegExpExecArray | null;
    while ((thM = theadRe.exec(blk.innerHtml)) !== null) {
      const trRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi;
      let trM: RegExpExecArray | null;
      while ((trM = trRe.exec(thM[1])) !== null) {
        const rowCells: ParsedCell[] = [];
        const cellRe = /<(th|td)\b([^>]*)>([\s\S]*?)<\/\1>/gi;
        let cM: RegExpExecArray | null;
        while ((cM = cellRe.exec(trM[1])) !== null) {
          rowCells.push(parseCellElement(cM[1].toLowerCase(), cM[2], cM[3], usingUnicodeFonts));
        }
        if (rowCells.length) headRows.push(rowCells);
      }
    }

    const stripped = blk.innerHtml.replace(/<thead\b[^>]*>[\s\S]*?<\/thead>/gi, '');
    const trRe = /<tr\b[^>]*>([\s\S]*?)<\/tr>/gi;
    let trM: RegExpExecArray | null;
    while ((trM = trRe.exec(stripped)) !== null) {
      const rowCells: ParsedCell[] = [];
      const cellRe = /<(th|td)\b([^>]*)>([\s\S]*?)<\/\1>/gi;
      let cM: RegExpExecArray | null;
      while ((cM = cellRe.exec(trM[1])) !== null) {
        rowCells.push(parseCellElement(cM[1].toLowerCase(), cM[2], cM[3], usingUnicodeFonts));
      }
      if (rowCells.length) bodyRows.push(rowCells);
    }

    if (headRows.length > 0) {
      out.push({
        kind: 'data-table',
        totalWidthPt,
        headRows,
        bodyRows
      });
    } else if (
      bodyRows.length > 0 &&
      !(bodyRows.length === 1 && bodyRows[0].every(c => c.lines.every(l => l.length === 0)))
    ) {
      out.push({
        kind: 'layout-table',
        bodyRows,
        marginTopPt: margins.top,
        marginBottomPt: margins.bottom
      });
    }
  }

  return out;
}

export function renderPdfBlocksToStream(
  doc: PDFKit.PDFDocument,
  blocks: PdfBlock[],
  usingUnicodeFonts: boolean
) {
  const MONO_REG = usingUnicodeFonts ? 'MonoReg' : 'Courier';
  const MONO_BOLD = usingUnicodeFonts ? 'MonoBold' : 'Courier-Bold';
  const hasLibSans = fs.existsSync(LIB_SANS_REGULAR) && fs.existsSync(LIB_SANS_BOLD);
  const SANS_REG = usingUnicodeFonts ? 'SansReg' : 'Helvetica';
  const SANS_BOLD = usingUnicodeFonts ? 'SansBold' : 'Helvetica-Bold';

  if (usingUnicodeFonts) {
    doc.registerFont('MonoReg', JB_MONO_REGULAR);
    doc.registerFont('MonoBold', JB_MONO_BOLD);
    doc.registerFont('SansReg', hasLibSans ? LIB_SANS_REGULAR : DJ_SANS_REGULAR);
    doc.registerFont('SansBold', hasLibSans ? LIB_SANS_BOLD : DJ_SANS_BOLD);
  }

  const maxY = A4_HEIGHT_PT - MARGIN_PT;
  let cursorY = MARGIN_PT;
  let pageIsPristine = true;

  const nextPage = () => {
    doc.addPage();
    cursorY = MARGIN_PT;
    pageIsPristine = true;
  };

  const ensureSpace = (neededPt: number) => {
    if (!pageIsPristine && cursorY + neededPt > maxY) {
      nextPage();
    }
  };

  for (const blk of blocks) {
    if (blk.kind === 'p') {
      if (blk.hasBreak && !pageIsPristine) {
        nextPage();
      }
      if (blk.fontSize <= 2 && blk.trimmed === '') {
        continue;
      }

      const fontName = blk.isBold ? MONO_BOLD : MONO_REG;
      doc.font(fontName).fontSize(blk.fontSize);
      const lineHeight = blk.fontSize * 1.45;
      const lineGap = blk.fontSize * 0.45;

      if (blk.trimmed === '') {
        if (!pageIsPristine) {
          if (cursorY + lineHeight > maxY) nextPage();
          else cursorY += lineHeight;
        }
        continue;
      }

      const textToDraw = blk.isPre ? blk.rawText : blk.trimmed;
      const textH = doc.heightOfString(textToDraw, {
        width: CONTENT_WIDTH_PT,
        lineGap
      });
      const padBottom = blk.hasDashedBottom ? 3 : 0;
      const effMarginTop = pageIsPristine ? 0 : blk.marginTopPt;
      const needed = effMarginTop + textH + padBottom;

      if (!pageIsPristine && cursorY + needed > maxY) {
        nextPage();
      }

      const drawTop = cursorY + (pageIsPristine ? 0 : blk.marginTopPt);
      doc
        .font(fontName)
        .fontSize(blk.fontSize)
        .fillColor(blk.color)
        .text(textToDraw, MARGIN_PT, drawTop, {
          width: CONTENT_WIDTH_PT,
          lineGap,
          align: 'left'
        });

      cursorY = drawTop + textH + padBottom;
      if (blk.hasDashedBottom) {
        doc
          .save()
          .lineWidth(0.75)
          .dash(3, { space: 2 })
          .moveTo(MARGIN_PT, cursorY)
          .lineTo(MARGIN_PT + CONTENT_WIDTH_PT, cursorY)
          .stroke('#94a3b8')
          .undash()
          .restore();
      }
      cursorY += blk.marginBottomPt;
      pageIsPristine = false;
      continue;
    }

    if (blk.kind === 'logo') {
      try {
        const imgBuf = Buffer.from(blk.base64, 'base64');
        const opened = (doc as any).openImage(imgBuf);
        const w = blk.widthPt || 67.5;
        const aspect = opened && opened.width ? opened.height / opened.width : 0.45;
        const h = w * aspect;
        ensureSpace(h + 8);
        doc.image(imgBuf, A4_WIDTH_PT - MARGIN_PT - w, cursorY, { width: w });
        cursorY += h + blk.marginBottomPt;
        pageIsPristine = false;
      } catch {
        // Ignore broken image
      }
      continue;
    }

    if (blk.kind === 'data-table') {
      const colWidthsRaw = blk.headRows[0].map(c => c.widthPt || 75);
      const rawSum = colWidthsRaw.reduce((a, b) => a + b, 0);
      const maxTblW = Math.min(blk.totalWidthPt || CONTENT_WIDTH_PT, CONTENT_WIDTH_PT);
      const scale = rawSum > maxTblW && rawSum > 0 ? maxTblW / rawSum : 1;
      const colWidths = colWidthsRaw.map(w => w * scale);
      const actualTableW = colWidths.reduce((a, b) => a + b, 0);

      const measureRow = (rowCells: ParsedCell[]): number => {
        let maxH = 0;
        const padX = 3;
        const padY = 4;
        let colCursor = 0;
        for (const c of rowCells) {
          let cellW = 0;
          for (let k = 0; k < c.colspan && colCursor + k < colWidths.length; k++) {
            cellW += colWidths[colCursor + k];
          }
          if (!cellW) cellW = c.widthPt || 80;
          colCursor += c.colspan;

          const innerW = Math.max(8, cellW - padX * 2);
          let cellContentH = 0;
          for (const lineRuns of c.lines) {
            if (!lineRuns.length) {
              cellContentH += c.defaultFontSize * 1.2;
              continue;
            }
            const plainLine = lineRuns.map(r => r.text).join('');
            const maxRunSize = Math.max(...lineRuns.map(r => r.fontSize));
            const hasBold = lineRuns.some(r => r.bold);
            doc.font(hasBold ? SANS_BOLD : SANS_REG).fontSize(maxRunSize);
            const h = doc.heightOfString(plainLine, {
              width: innerW,
              lineGap: maxRunSize * 0.2
            });
            cellContentH += Math.max(lineRuns[0].fontSize * 1.2, h) + 1;
          }
          maxH = Math.max(maxH, cellContentH + padY * 2);
        }
        return Math.max(18, maxH);
      };

      const drawRow = (rowCells: ParsedCell[], rowTop: number, rowHeight: number, defaultBg: string) => {
        const padX = 3;
        const padY = 4;
        let colCursor = 0;
        let x = MARGIN_PT;

        for (const c of rowCells) {
          let cellW = 0;
          for (let k = 0; k < c.colspan && colCursor + k < colWidths.length; k++) {
            cellW += colWidths[colCursor + k];
          }
          if (!cellW) cellW = c.widthPt || 80;
          colCursor += c.colspan;

          const fillBg = c.bg || defaultBg;
          doc.save();
          doc.rect(x, rowTop, cellW, rowHeight).fill(fillBg);
          doc
            .lineWidth(0.6)
            .dash(2.5, { space: 2 })
            .rect(x, rowTop, cellW, rowHeight)
            .stroke('#94a3b8')
            .undash();
          doc.restore();

          const innerW = Math.max(8, cellW - padX * 2);
          let lineY = rowTop + padY;
          if (c.isHeader) {
            const totalLinesH = c.lines.reduce((acc, lr) => {
              const s = lr.length ? Math.max(...lr.map(r => r.fontSize)) : c.defaultFontSize;
              const txt = lr.map(r => r.text).join('');
              doc.font(SANS_BOLD).fontSize(s);
              return acc + doc.heightOfString(txt || ' ', { width: innerW, lineGap: s * 0.2 });
            }, 0);
            lineY = rowTop + Math.max(padY, (rowHeight - totalLinesH) / 2);
          }

          for (const lineRuns of c.lines) {
            if (!lineRuns.length) {
              lineY += c.defaultFontSize * 1.2;
              continue;
            }
            const lead = lineRuns[0];
            const plainText = lineRuns.map(r => r.text).join('');
            const textAlign = c.align === 'justify' ? 'left' : c.align;
            if (lineRuns.length === 1) {
              doc
                .font(lead.bold ? SANS_BOLD : SANS_REG)
                .fontSize(lead.fontSize)
                .fillColor(lead.color);
              const h = doc.heightOfString(plainText, { width: innerW, lineGap: lead.fontSize * 0.2 });
              doc.text(plainText, x + padX, lineY, {
                width: innerW,
                align: textAlign,
                lineGap: lead.fontSize * 0.2
              });
              lineY += h + 1;
            } else {
              lineRuns.forEach((run, idx) => {
                doc
                  .font(run.bold ? SANS_BOLD : SANS_REG)
                  .fontSize(run.fontSize)
                  .fillColor(run.color);
                doc.text(run.text, x + padX, lineY, {
                  width: innerW,
                  align: textAlign,
                  continued: idx < lineRuns.length - 1,
                  lineGap: run.fontSize * 0.2
                });
              });
              lineY = Math.max(lineY + lead.fontSize * 1.2, doc.y + 1);
            }
          }

          x += cellW;
        }
      };

      const headHeights = blk.headRows.map(measureRow);
      const totalHeadH = headHeights.reduce((a, b) => a + b, 0);
      const firstBodyH = blk.bodyRows.length ? measureRow(blk.bodyRows[0]) : 0;
      ensureSpace(totalHeadH + firstBodyH);

      let segmentStartY = cursorY;
      const drawHeaders = () => {
        segmentStartY = cursorY;
        blk.headRows.forEach((hr, hi) => {
          drawRow(hr, cursorY, headHeights[hi], '#1e3a8a');
          cursorY += headHeights[hi];
        });
        pageIsPristine = false;
      };
      const closeSegmentOutline = () => {
        if (actualTableW > 0 && cursorY > segmentStartY) {
          doc
            .save()
            .lineWidth(0.9)
            .dash(3, { space: 2 })
            .rect(MARGIN_PT, segmentStartY, actualTableW, cursorY - segmentStartY)
            .stroke('#1e3a8a')
            .undash()
            .restore();
        }
      };

      drawHeaders();

      blk.bodyRows.forEach((br, bi) => {
        const rh = measureRow(br);
        if (!pageIsPristine && cursorY + rh > maxY) {
          closeSegmentOutline();
          nextPage();
          drawHeaders();
        }
        drawRow(br, cursorY, rh, bi % 2 === 1 ? '#f1f5f9' : '#ffffff');
        cursorY += rh;
        pageIsPristine = false;
      });

      closeSegmentOutline();
      cursorY += 6;
      continue;
    }

    // layout-table (metaRow / hangRow)
    for (const rowCells of blk.bodyRows) {
      let x = MARGIN_PT;
      const resolvedWidths: number[] = [];
      let fixedSum = 0;
      let flexCount = 0;
      for (const c of rowCells) {
        if (c.widthPt !== undefined) {
          fixedSum += c.widthPt;
          resolvedWidths.push(c.widthPt);
        } else {
          flexCount++;
          resolvedWidths.push(-1);
        }
      }
      const flexWidth = flexCount > 0 ? Math.max(40, (CONTENT_WIDTH_PT - fixedSum) / flexCount) : 0;
      for (let i = 0; i < resolvedWidths.length; i++) {
        if (resolvedWidths[i] < 0) resolvedWidths[i] = flexWidth;
      }

      let rowH = 0;
      const colHeights = rowCells.map((c, ci) => {
        const w = resolvedWidths[ci];
        const txt = c.lines.map(lr => lr.map(r => r.text).join('')).join('\n');
        if (!txt.trim()) return 0;
        doc.font(c.defaultBold ? MONO_BOLD : MONO_REG).fontSize(c.defaultFontSize);
        const h = doc.heightOfString(txt, {
          width: w,
          lineGap: c.defaultFontSize * 0.45
        });
        rowH = Math.max(rowH, h);
        return h;
      });

      if (rowH <= 0) continue;
      if (!pageIsPristine && blk.marginTopPt > 0) {
        cursorY += blk.marginTopPt;
      }
      ensureSpace(rowH);

      rowCells.forEach((c, ci) => {
        const w = resolvedWidths[ci];
        const txt = c.lines.map(lr => lr.map(r => r.text).join('')).join('\n');
        if (colHeights[ci] > 0 && txt.trim()) {
          doc
            .font(c.defaultBold ? MONO_BOLD : MONO_REG)
            .fontSize(c.defaultFontSize)
            .fillColor(c.defaultColor)
            .text(txt, x, cursorY, {
              width: w,
              align: c.align,
              lineGap: c.defaultFontSize * 0.45
            });
        }
        x += w;
      });

      cursorY += rowH + blk.marginBottomPt;
      pageIsPristine = false;
    }
  }
}

export function renderHtmlToPdfBufferAsync(html: string): Promise<Buffer> {
  return new Promise((resolve, reject) => {
    const unicode = hasUnicodeFonts();
    const blocks = parseExportHtmlToBlocks(html, unicode);
    const doc = new PDFDocument({
      size: [A4_WIDTH_PT, A4_HEIGHT_PT],
      margins: {
        top: MARGIN_PT,
        bottom: MARGIN_PT,
        left: MARGIN_PT,
        right: MARGIN_PT
      },
      autoFirstPage: true
    });
    const chunks: Buffer[] = [];
    doc.on('data', (c: Buffer) => chunks.push(c));
    doc.on('end', () => resolve(Buffer.concat(chunks)));
    doc.on('error', reject);
    renderPdfBlocksToStream(doc, blocks, unicode);
    doc.end();
  });
}

const PDF_WORKER_SCRIPT = `
// tsx/esbuild (keepNames) menyisipkan helper __name() ke dalam fungsi hasil toString();
// tanpa definisi ini worker gagal dengan "__name is not defined".
var __name = function(fn) { return fn; };
const { parentPort, workerData } = require('node:worker_threads');
const fs = require('node:fs');

const A4_WIDTH_PT = 595.28;
const A4_HEIGHT_PT = 841.89;
const MARGIN_PT = 56.69;
const CONTENT_WIDTH_PT = A4_WIDTH_PT - MARGIN_PT * 2;

const JB_MONO_REGULAR = ${JSON.stringify(JB_MONO_REGULAR)};
const JB_MONO_BOLD = ${JSON.stringify(JB_MONO_BOLD)};
const LIB_SANS_REGULAR = ${JSON.stringify(LIB_SANS_REGULAR)};
const LIB_SANS_BOLD = ${JSON.stringify(LIB_SANS_BOLD)};
const DJ_SANS_REGULAR = ${JSON.stringify(DJ_SANS_REGULAR)};
const DJ_SANS_BOLD = ${JSON.stringify(DJ_SANS_BOLD)};

${renderPdfBlocksToStream.toString()}

// import() dipakai (bukan require) agar pdfkit versi ESM-only tetap bisa dimuat.
// Kegagalan memuat TIDAK boleh membuat worker mati diam-diam (thread utama sedang menunggu),
// maka error dibalas lewat handler pesan di bawah.
const pdfkitReady = import(workerData.pdfkitUrl).then(function(m) { return m.default || m; });
pdfkitReady.catch(function() {});

parentPort.on('message', function(msg) {
  const { blocks, usingUnicodeFonts, sab, replyPort } = msg;
  const sig = new Int32Array(sab);
  let finished = false;
  let watchdog = null;
  const finish = function(payload) {
    if (finished) return;
    finished = true;
    if (watchdog) clearTimeout(watchdog);
    try {
      replyPort.postMessage(payload);
    } finally {
      try { replyPort.close(); } catch (e) {}
      Atomics.store(sig, 0, 1);
      Atomics.notify(sig, 0, 1);
    }
  };
  const msgOf = function(err) { return err && err.message ? err.message : String(err); };

  // Bila dokumen tidak pernah selesai (mis. gambar/font bermasalah), laporkan lebih dulu daripada timeout.
  watchdog = setTimeout(function() {
    finish({ ok: false, error: 'pdfkit tidak menyelesaikan dokumen (kemungkinan gambar/font bermasalah).' });
  }, 20000);

  pdfkitReady.then(function(PDFDocument) {
    const doc = new PDFDocument({
      size: [A4_WIDTH_PT, A4_HEIGHT_PT],
      margins: { top: MARGIN_PT, bottom: MARGIN_PT, left: MARGIN_PT, right: MARGIN_PT },
      autoFirstPage: true
    });
    const chunks = [];
    doc.on('data', function(c) { chunks.push(c); });
    doc.on('end', function() {
      finish({ ok: true, base64: Buffer.concat(chunks).toString('base64') });
    });
    doc.on('error', function(err) { finish({ ok: false, error: msgOf(err) }); });
    renderPdfBlocksToStream(doc, blocks, usingUnicodeFonts);
    doc.end();
  }).catch(function(err) {
    finish({ ok: false, error: 'Worker PDF gagal: ' + msgOf(err) });
  });
});
`;

let pdfWorker: Worker | null = null;

function getPdfWorker(): Worker {
  if (pdfWorker) return pdfWorker;
  // Cek sintaks lebih dulu: kesalahan di skrip worker akan membuatnya mati diam-diam.
  new vm.Script(PDF_WORKER_SCRIPT, { filename: 'pdf-worker.js' });
  let pdfkitUrl: string;
  try {
    pdfkitUrl = import.meta.resolve('pdfkit');
  } catch (err: any) {
    throw new Error('Paket pdfkit tidak ditemukan (jalankan npm install): ' + (err?.message || err));
  }
  const w = new Worker(PDF_WORKER_SCRIPT, { eval: true, execArgv: [], workerData: { pdfkitUrl } });
  w.unref();
  w.on('error', () => {
    if (pdfWorker === w) pdfWorker = null;
  });
  w.on('exit', () => {
    if (pdfWorker === w) pdfWorker = null;
  });
  pdfWorker = w;
  return w;
}

export function renderHtmlToPdfBuffer(html: string): Buffer {
  const usingUnicodeFonts = hasUnicodeFonts();
  const blocks = parseExportHtmlToBlocks(html, usingUnicodeFonts);
  const worker = getPdfWorker();
  const sab = new SharedArrayBuffer(4);
  const sig = new Int32Array(sab);
  const { port1, port2 } = new MessageChannel();

  try {
    worker.postMessage({ blocks, usingUnicodeFonts, sab, replyPort: port2 }, [port2]);
    const waitStatus = Atomics.wait(sig, 0, 0, 30000);
    if (waitStatus === 'timed-out') {
      pdfWorker = null;
      worker.terminate().catch(() => {});
      throw new Error('PDF rendering timeout (30s).');
    }
    const received = receiveMessageOnPort(port1);
    const res = received?.message;
    if (!res || !res.ok || !res.base64) {
      throw new Error(res?.error || 'Gagal merender PDF.');
    }
    return Buffer.from(res.base64, 'base64');
  } finally {
    try {
      port1.close();
    } catch {}
  }
}
