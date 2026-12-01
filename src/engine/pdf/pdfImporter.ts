import * as pdfjsLib from 'pdfjs-dist';
import pdfWorkerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url';
import {
  BlockNode,
  ImportWarning,
  InlineRun,
  PageDimensions,
  PaperSizePreset,
  ParagraphBlock,
  ResumeDocument,
  ResumeSection,
  RunStyle,
  TableBlock,
} from '../../types/document';
import {
  computeNumberedListIndices,
  mergeAdjacentRuns,
  normalizeHexColor,
  paragraphPlainText,
} from '../../utils/documentHelpers';
import { createId } from '../../utils/id';
import { isLikelyHeadingText } from '../docx/ooxmlUtils';

if (typeof window !== 'undefined' && pdfjsLib.GlobalWorkerOptions) {
  pdfjsLib.GlobalWorkerOptions.workerSrc = pdfWorkerUrl;
}

interface PdfTextAtom {
  text: string;
  x: number;
  y: number; // PDF bottom-up coordinate
  topY: number; // top-down coordinate (pageHeight - y)
  width: number;
  fontSizePt: number;
  fontFamily: string;
  bold: boolean;
  italic: boolean;
  color: string;
  linkUrl?: string;
}

interface PdfLine {
  topY: number;
  bottomY: number;
  minX: number;
  maxX: number;
  fontSizePt: number;
  atoms: PdfTextAtom[];
  hasBottomRule?: { color: string; sizePt: number };
}

interface PdfLinkRect {
  x1: number;
  y1: number;
  x2: number;
  y2: number;
  url: string;
}

interface PdfRuleLine {
  yTop: number;
  x1: number;
  x2: number;
  color: string;
  sizePt: number;
}

interface PdfFillBox {
  x: number;
  yTop: number;
  width: number;
  height: number;
  color: string;
}

function rgbToHex(r: number, g: number, b: number): string {
  const clamp = (v: number) => Math.max(0, Math.min(255, Math.round(v > 1 ? v : v * 255)));
  return (
    '#' +
    [clamp(r), clamp(g), clamp(b)]
      .map((n) => n.toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase()
  );
}

function cmykToHex(c: number, m: number, y: number, k: number): string {
  const r = 255 * (1 - c) * (1 - k);
  const g = 255 * (1 - m) * (1 - k);
  const b = 255 * (1 - y) * (1 - k);
  return rgbToHex(r, g, b);
}

function mapPdfFontFamily(rawFontName: string, styleFamily?: string): {
  fontFamily: string;
  bold: boolean;
  italic: boolean;
} {
  const combined = `${rawFontName} ${styleFamily || ''}`;
  const lower = combined.toLowerCase();
  const bold = /bold|semibold|demi|heavy|black|\b700\b|\b600\b/.test(lower);
  const italic = /italic|oblique|\bslant\b/.test(lower);

  let fontFamily = 'Calibri';
  if (/times|nimbusrom|liberation\s*serif/.test(lower)) fontFamily = 'Times New Roman';
  else if (/georgia|caladea/.test(lower)) fontFamily = 'Georgia';
  else if (/garamond/.test(lower)) fontFamily = 'Garamond';
  else if (/cambria/.test(lower)) fontFamily = 'Cambria';
  else if (/arial|helvetica|nimbus\s*sans|liberation\s*sans/.test(lower)) fontFamily = 'Arial';
  else if (/inter/.test(lower)) fontFamily = 'Inter';
  else if (/roboto/.test(lower)) fontFamily = 'Roboto';
  else if (/lato/.test(lower)) fontFamily = 'Lato';
  else if (/verdana/.test(lower)) fontFamily = 'Verdana';
  else if (/courier|consolas|mono/.test(lower)) fontFamily = 'Consolas';
  else if (/serif/.test(lower) && !/sans/.test(lower)) fontFamily = 'Georgia';
  else if (/calibri|carlito/.test(lower)) fontFamily = 'Calibri';

  return { fontFamily, bold, italic };
}

function detectPaperPreset(widthPt: number, heightPt: number): PaperSizePreset {
  const close = (a: number, b: number) => Math.abs(a - b) <= 8;
  if (close(widthPt, 612) && close(heightPt, 792)) return 'Letter';
  if (close(widthPt, 595.28) && close(heightPt, 841.89)) return 'A4';
  if (close(widthPt, 612) && close(heightPt, 1008)) return 'Legal';
  return 'Custom';
}

async function extractGraphicsFromPage(
  page: pdfjsLib.PDFPageProxy,
  pageHeight: number
): Promise<{
  textColors: string[];
  rules: PdfRuleLine[];
  fillBoxes: PdfFillBox[];
  hasComplexVectors: boolean;
}> {
  const textColors: string[] = [];
  const rules: PdfRuleLine[] = [];
  const fillBoxes: PdfFillBox[] = [];
  let hasComplexVectors = false;

  try {
    const opList = await page.getOperatorList();
    const OPS = pdfjsLib.OPS;
    let fillColor = '#1F2937';
    let strokeColor = '#1F2937';
    let lineWidth = 1;
    let ctm = [1, 0, 0, 1, 0, 0];
    const stack: Array<{ fill: string; stroke: string; lw: number; ctm: number[] }> = [];

    const transformPt = (x: number, y: number) => [
      ctm[0] * x + ctm[2] * y + ctm[4],
      ctm[1] * x + ctm[3] * y + ctm[5],
    ];

    for (let i = 0; i < opList.fnArray.length; i++) {
      const fn = opList.fnArray[i];
      const args = opList.argsArray[i];

      if (fn === OPS.save) {
        stack.push({ fill: fillColor, stroke: strokeColor, lw: lineWidth, ctm: [...ctm] });
      } else if (fn === OPS.restore) {
        const prev = stack.pop();
        if (prev) {
          fillColor = prev.fill;
          strokeColor = prev.stroke;
          lineWidth = prev.lw;
          ctm = prev.ctm;
        }
      } else if (fn === OPS.transform && Array.isArray(args) && args.length >= 6) {
        const [a, b, c, d, e, f] = args;
        ctm = [
          ctm[0] * a + ctm[2] * b,
          ctm[1] * a + ctm[3] * b,
          ctm[0] * c + ctm[2] * d,
          ctm[1] * c + ctm[3] * d,
          ctm[0] * e + ctm[2] * f + ctm[4],
          ctm[1] * e + ctm[3] * f + ctm[5],
        ];
      } else if (fn === OPS.setLineWidth && typeof args?.[0] === 'number') {
        lineWidth = args[0];
      } else if (fn === OPS.setFillRGBColor && args?.length >= 3) {
        fillColor = rgbToHex(args[0], args[1], args[2]);
      } else if (fn === OPS.setFillGray && typeof args?.[0] === 'number') {
        fillColor = rgbToHex(args[0], args[0], args[0]);
      } else if (fn === OPS.setFillCMYKColor && args?.length >= 4) {
        fillColor = cmykToHex(args[0], args[1], args[2], args[3]);
      } else if (fn === OPS.setStrokeRGBColor && args?.length >= 3) {
        strokeColor = rgbToHex(args[0], args[1], args[2]);
      } else if (fn === OPS.setStrokeGray && typeof args?.[0] === 'number') {
        strokeColor = rgbToHex(args[0], args[0], args[0]);
      } else if (fn === OPS.showText || fn === OPS.showSpacedText) {
        textColors.push(fillColor);
      } else if (fn === OPS.constructPath && Array.isArray(args)) {
        const ops = args[0] as number[];
        const coords = args[1] as number[];
        if (Array.isArray(ops) && Array.isArray(coords)) {
          // Detect simple rectangles or horizontal lines
          if (ops.includes(OPS.rectangle) && coords.length >= 4) {
            const [rx, ry, rw, rh] = coords;
            const [tx1, ty1] = transformPt(rx, ry);
            const [tx2, ty2] = transformPt(rx + rw, ry + rh);
            const xMin = Math.min(tx1, tx2);
            const w = Math.abs(tx2 - tx1);
            const h = Math.abs(ty2 - ty1);
            const yTop = pageHeight - Math.max(ty1, ty2);
            if (h <= 3.5 && w >= 60) {
              rules.push({ yTop, x1: xMin, x2: xMin + w, color: fillColor, sizePt: Math.max(0.75, h) });
            } else if (w >= 80 && h >= 80 && fillColor !== '#FFFFFF') {
              fillBoxes.push({ x: xMin, yTop, width: w, height: h, color: fillColor });
            }
          } else if (ops.length === 2 && ops[0] === OPS.moveTo && ops[1] === OPS.lineTo && coords.length >= 4) {
            const [tx1, ty1] = transformPt(coords[0], coords[1]);
            const [tx2, ty2] = transformPt(coords[2], coords[3]);
            if (Math.abs(ty1 - ty2) <= 1.5 && Math.abs(tx2 - tx1) >= 60) {
              rules.push({
                yTop: pageHeight - ty1,
                x1: Math.min(tx1, tx2),
                x2: Math.max(tx1, tx2),
                color: strokeColor,
                sizePt: Math.max(0.75, lineWidth),
              });
            }
          } else if (ops.length > 10) {
            hasComplexVectors = true;
          }
        }
      }
    }
  } catch {
    // Operator list parsing is best-effort
  }

  return { textColors, rules, fillBoxes, hasComplexVectors };
}

function groupAtomsIntoLines(atoms: PdfTextAtom[], rules: PdfRuleLine[]): PdfLine[] {
  const sorted = [...atoms].sort((a, b) => a.topY - b.topY || a.x - b.x);
  const lines: PdfLine[] = [];

  for (const atom of sorted) {
    const tol = Math.max(2.5, atom.fontSizePt * 0.4);
    const match = lines.find((l) => Math.abs(l.topY - atom.topY) <= tol);
    if (match) {
      match.atoms.push(atom);
      match.minX = Math.min(match.minX, atom.x);
      match.maxX = Math.max(match.maxX, atom.x + atom.width);
      match.fontSizePt = Math.max(match.fontSizePt, atom.fontSizePt);
      match.bottomY = Math.max(match.bottomY, atom.topY + atom.fontSizePt);
    } else {
      lines.push({
        topY: atom.topY,
        bottomY: atom.topY + atom.fontSizePt,
        minX: atom.x,
        maxX: atom.x + atom.width,
        fontSizePt: atom.fontSizePt,
        atoms: [atom],
      });
    }
  }

  for (const line of lines) {
    line.atoms.sort((a, b) => a.x - b.x);
    // Attach nearby horizontal rule directly below this line
    const rule = rules.find(
      (r) => r.yTop >= line.topY && r.yTop <= line.bottomY + 8 && r.x1 <= line.minX + 30 && r.x2 >= line.maxX - 30
    );
    if (rule) {
      line.hasBottomRule = { color: rule.color, sizePt: rule.sizePt };
    }
  }

  return lines.sort((a, b) => a.topY - b.topY);
}

function buildParagraphFromLine(
  line: PdfLine,
  prevBottomY: number | null,
  pageLeftMargin: number,
  contentWidth: number
): ParagraphBlock {
  const runs: InlineRun[] = [];
  let prevEndX: number | null = null;
  let hasRightTab = false;

  for (const atom of line.atoms) {
    if (prevEndX !== null) {
      const gap = atom.x - prevEndX;
      const leftSoFar = runs.map((r) => r.text).join('').trim();
      const isSkillCategoryColon = /:\s*$/.test(leftSoFar);
      if (gap > Math.max(28, atom.fontSizePt * 3.5) && !isSkillCategoryColon) {
        runs.push({ id: createId('run'), kind: 'tab', text: '\t', style: {} });
        hasRightTab = true;
      } else if (gap > atom.fontSizePt * 0.16 && !/\s$/.test(runs[runs.length - 1]?.text || '') && !/^\s/.test(atom.text)) {
        runs.push({
          id: createId('run'),
          kind: 'text',
          text: ' ',
          style: {
            fontFamily: atom.fontFamily,
            fontSizePt: atom.fontSizePt,
            color: atom.color,
          },
        });
      }
    }

    const runStyle: RunStyle = {
      fontFamily: atom.fontFamily,
      fontSizePt: Number(atom.fontSizePt.toFixed(1)),
      bold: atom.bold || undefined,
      italic: atom.italic || undefined,
      color: atom.color !== '#000000' ? atom.color : undefined,
      underline: Boolean(atom.linkUrl) || undefined,
    };

    runs.push({
      id: createId('run'),
      kind: 'text',
      text: atom.text,
      style: runStyle,
      hyperlink: atom.linkUrl ? { url: atom.linkUrl } : undefined,
    });
    prevEndX = atom.x + atom.width;
  }

  let mergedRuns = mergeAdjacentRuns(runs);
  const fullText = mergedRuns.map((r) => r.text).join('').trim();

  // Detect alignment
  const lineCenter = (line.minX + line.maxX) / 2;
  const pageCenter = pageLeftMargin + contentWidth / 2;
  let align: ParagraphBlock['style']['align'] = 'left';
  if (!hasRightTab && line.maxX - line.minX < contentWidth * 0.85) {
    if (Math.abs(lineCenter - pageCenter) <= 18 && line.minX > pageLeftMargin + 24) {
      align = 'center';
    }
  }

  // Detect bullet or numbered list
  let listType: ParagraphBlock['style']['listType'] = 'none';
  let indentLeftPt = Math.max(0, Math.round(line.minX - pageLeftMargin));
  let indentHangingPt: number | undefined;

  const bulletMatch = fullText.match(/^([•·▪●◦‣■□➢➤✓✔*]|[-–—])\s+/);
  const numMatch = fullText.match(/^(\d{1,2})[.)]\s+/);

  if (bulletMatch && mergedRuns[0]?.kind === 'text') {
    listType = 'bullet';
    mergedRuns[0].text = mergedRuns[0].text.replace(/^\s*([•·▪●◦‣■□➢➤✓✔*]|[-–—])\s+/, '');
    indentLeftPt = Math.max(16, indentLeftPt || 18);
    indentHangingPt = 11;
  } else if (numMatch && mergedRuns[0]?.kind === 'text') {
    listType = 'numbered';
    mergedRuns[0].text = mergedRuns[0].text.replace(/^\s*\d{1,2}[.)]\s+/, '');
    indentLeftPt = Math.max(18, indentLeftPt || 20);
    indentHangingPt = 14;
  }

  const gapAbove = prevBottomY !== null ? Math.max(0, Math.min(24, Math.round(line.topY - prevBottomY))) : 0;

  return {
    id: createId('p'),
    kind: 'paragraph',
    role: listType !== 'none' ? 'bullet' : undefined,
    style: {
      align,
      spaceBeforePt: gapAbove > 4 ? Math.round(gapAbove * 0.6) : 0,
      spaceAfterPt: 2.5,
      lineHeight: 1.18,
      indentLeftPt: align === 'left' && indentLeftPt > 4 ? indentLeftPt : undefined,
      indentHangingPt,
      listType,
      tabStops: hasRightTab ? [{ posPt: Math.round(contentWidth), align: 'right' }] : undefined,
      border: line.hasBottomRule
        ? {
            bottom: {
              color: line.hasBottomRule.color,
              sizePt: line.hasBottomRule.sizePt,
              style: 'single',
            },
          }
        : undefined,
    },
    runs: mergedRuns,
  };
}

function detectTwoColumnSplit(lines: PdfLine[], pageWidth: number): number | null {
  if (lines.length < 8) return null;
  // Ignore full-width header lines spanning > 62% of page width
  const narrowLines = lines.filter((l) => l.maxX - l.minX < pageWidth * 0.56);
  if (narrowLines.length < 6) return null;

  // Test candidate split X positions between 30% and 65% of page width
  let bestSplit: number | null = null;
  let bestScore = 0;

  for (let x = pageWidth * 0.28; x <= pageWidth * 0.65; x += 8) {
    let leftCount = 0;
    let rightCount = 0;
    let crossingCount = 0;
    for (const l of narrowLines) {
      if (l.maxX <= x - 4) leftCount++;
      else if (l.minX >= x + 4) rightCount++;
      else crossingCount++;
    }
    if (leftCount >= 3 && rightCount >= 4 && crossingCount <= 1) {
      const score = Math.min(leftCount, rightCount) * 2 - crossingCount * 10;
      if (score > bestScore) {
        bestScore = score;
        bestSplit = x;
      }
    }
  }
  return bestSplit;
}

function mergeWrappedParagraphs(blocks: ParagraphBlock[]): ParagraphBlock[] {
  const merged: ParagraphBlock[] = [];
  for (const cur of blocks) {
    const prev = merged[merged.length - 1];
    const curText = paragraphPlainText(cur).trim();
    const prevText = prev ? paragraphPlainText(prev).trim() : '';

    const canJoinWrappedLine =
      prev &&
      curText.length > 0 &&
      prevText.length > 0 &&
      !cur.style.border?.bottom &&
      !prev.style.border?.bottom &&
      cur.style.listType === 'none' &&
      !cur.style.tabStops?.length &&
      !prev.style.tabStops?.length &&
      !isLikelyHeadingText(curText) &&
      !isLikelyHeadingText(prevText) &&
      !/^[^:]{2,42}:\s/.test(curText) &&
      (cur.style.spaceBeforePt || 0) <= 3 &&
      (prev.role === 'bullet' || prev.style.listType !== 'none' || prev.style.align === 'left') &&
      cur.style.align === 'left' &&
      (/^[a-z(,;&]/.test(curText) || (!/[.!?:)]$/.test(prevText) && prevText.length > 35 && curText.length > 15));

    if (canJoinWrappedLine) {
      prev.runs = mergeAdjacentRuns([
        ...prev.runs,
        { id: createId('run'), kind: 'text', text: ' ', style: { ...(cur.runs[0]?.style || {}) } },
        ...cur.runs,
      ]);
    } else {
      merged.push(cur);
    }
  }
  return merged;
}

export async function importPdfFile(file: File | ArrayBuffer, fileNameOverride?: string): Promise<ResumeDocument> {
  const buffer = file instanceof ArrayBuffer ? file : await file.arrayBuffer();
  const fileName = (fileNameOverride || (file instanceof File ? file.name : 'Resume')).replace(/\.pdf$/i, '');

  const loadingTask = pdfjsLib.getDocument({ data: new Uint8Array(buffer) });
  const pdf = await loadingTask.promise;

  const warnings: ImportWarning[] = [];
  let totalChars = 0;
  let complexVectorsDetected = false;
  let pageWidthPt = 612;
  let pageHeightPt = 792;

  let minXGlobal = Infinity;
  let maxXGlobal = 0;
  let minYGlobal = Infinity;
  let maxYGlobal = 0;

  const allBlocks: BlockNode[] = [];
  let detectedTwoCol = false;

  for (let pageNum = 1; pageNum <= pdf.numPages; pageNum++) {
    const page = await pdf.getPage(pageNum);
    const viewport = page.getViewport({ scale: 1.0 });
    if (pageNum === 1) {
      pageWidthPt = viewport.width;
      pageHeightPt = viewport.height;
    }

    const [textContent, annotations, graphics] = await Promise.all([
      page.getTextContent(),
      page.getAnnotations().catch(() => []),
      extractGraphicsFromPage(page, viewport.height),
    ]);

    if (graphics.hasComplexVectors) complexVectorsDetected = true;

    const linkRects: PdfLinkRect[] = [];
    for (const ann of annotations as Array<{ subtype?: string; url?: string; unsafeUrl?: string; rect?: number[] }>) {
      const url = ann.url || ann.unsafeUrl;
      if (ann.subtype === 'Link' && url && Array.isArray(ann.rect) && ann.rect.length >= 4) {
        linkRects.push({
          x1: Math.min(ann.rect[0], ann.rect[2]),
          y1: Math.min(ann.rect[1], ann.rect[3]),
          x2: Math.max(ann.rect[0], ann.rect[2]),
          y2: Math.max(ann.rect[1], ann.rect[3]),
          url,
        });
      }
    }

    const atoms: PdfTextAtom[] = [];
    let colorIdx = 0;

    for (const rawItem of textContent.items) {
      if (!('str' in rawItem)) continue;
      const str = rawItem.str;
      if (!str || !str.trim()) {
        if (str) colorIdx++;
        continue;
      }
      totalChars += str.replace(/\s/g, '').length;

      const tx = rawItem.transform[4];
      const ty = rawItem.transform[5];
      const fontSizePt = Math.max(6, Math.abs(rawItem.transform[3]) || Math.abs(rawItem.transform[0]) || 10);
      const topY = viewport.height - ty - fontSizePt;
      const styleEntry = textContent.styles?.[rawItem.fontName];
      const fontInfo = mapPdfFontFamily(rawItem.fontName || '', styleEntry?.fontFamily);
      const matchedColor = graphics.textColors[colorIdx] || '#1F2937';
      colorIdx++;

      const cx = tx + rawItem.width / 2;
      const cy = ty + fontSizePt * 0.4;
      const link = linkRects.find((r) => cx >= r.x1 - 3 && cx <= r.x2 + 3 && cy >= r.y1 - 4 && cy <= r.y2 + 4);

      minXGlobal = Math.min(minXGlobal, tx);
      maxXGlobal = Math.max(maxXGlobal, tx + rawItem.width);
      minYGlobal = Math.min(minYGlobal, topY);
      maxYGlobal = Math.max(maxYGlobal, topY + fontSizePt);

      atoms.push({
        text: str.replace(/[\uf0b7\uf0a7\uf076\uf0d8]/g, '•'),
        x: tx,
        y: ty,
        topY,
        width: rawItem.width,
        fontSizePt,
        fontFamily: fontInfo.fontFamily,
        bold: fontInfo.bold,
        italic: fontInfo.italic,
        color: link ? '#1155CC' : matchedColor,
        linkUrl: link?.url,
      });
    }

    if (pageNum > 1 && atoms.length > 0) {
      allBlocks.push({ id: createId('pb'), kind: 'pageBreak' });
    }

    const lines = groupAtomsIntoLines(atoms, graphics.rules);
    if (lines.length === 0) continue;

    const pageLeft = Math.max(20, Math.min(64, Number.isFinite(minXGlobal) ? minXGlobal : 44));
    const pageRight = Math.max(20, Math.min(64, pageWidthPt - (maxXGlobal || pageWidthPt - 44)));
    const contentWidth = Math.max(300, pageWidthPt - pageLeft - pageRight);

    const splitX = detectTwoColumnSplit(lines, pageWidthPt);
    if (splitX !== null) {
      detectedTwoCol = true;
      // Split into top full-width lines (before first narrow two-col section) and two-column region
      const topLines: PdfLine[] = [];
      const leftLines: PdfLine[] = [];
      const rightLines: PdfLine[] = [];

      let enteredColumns = false;
      for (const l of lines) {
        const isWide = l.maxX - l.minX >= pageWidthPt * 0.56 && l.minX < splitX - 20 && l.maxX > splitX + 20;
        if (!enteredColumns && isWide) {
          topLines.push(l);
        } else {
          enteredColumns = true;
          if (l.maxX <= splitX + 6) leftLines.push(l);
          else rightLines.push(l);
        }
      }

      let prevBot: number | null = null;
      const topParas = topLines.map((l) => {
        const p = buildParagraphFromLine(l, prevBot, pageLeft, contentWidth);
        prevBot = l.bottomY;
        return p;
      });
      allBlocks.push(...mergeWrappedParagraphs(topParas));

      const leftColWidth = Math.max(120, Math.round(splitX - pageLeft - 6));
      const rightColWidth = Math.max(180, Math.round(contentWidth - leftColWidth));

      const leftFill = graphics.fillBoxes.find((b) => b.x < splitX && b.width < pageWidthPt * 0.55);
      const rightFill = graphics.fillBoxes.find((b) => b.x >= splitX - 10 && b.width < pageWidthPt * 0.75);

      const leftParas: ParagraphBlock[] = [];
      let prevLBot: number | null = null;
      for (const l of leftLines) {
        leftParas.push(buildParagraphFromLine(l, prevLBot, pageLeft, leftColWidth - 12));
        prevLBot = l.bottomY;
      }

      const rightParas: ParagraphBlock[] = [];
      let prevRBot: number | null = null;
      for (const l of rightLines) {
        rightParas.push(buildParagraphFromLine(l, prevRBot, splitX + 8, rightColWidth - 12));
        prevRBot = l.bottomY;
      }

      const colTable: TableBlock = {
        id: createId('tbl'),
        kind: 'table',
        colWidthsPt: [leftColWidth, rightColWidth],
        rows: [
          {
            id: createId('tr'),
            cells: [
              {
                id: createId('tc'),
                widthPt: leftColWidth,
                backgroundColor: leftFill ? normalizeHexColor(leftFill.color) : undefined,
                verticalAlign: 'top',
                paddingTopPt: 6,
                paddingRightPt: 10,
                paddingBottomPt: 6,
                paddingLeftPt: 8,
                blocks: mergeWrappedParagraphs(leftParas),
              },
              {
                id: createId('tc'),
                widthPt: rightColWidth,
                backgroundColor: rightFill ? normalizeHexColor(rightFill.color) : undefined,
                verticalAlign: 'top',
                paddingTopPt: 6,
                paddingRightPt: 8,
                paddingBottomPt: 6,
                paddingLeftPt: 12,
                blocks: mergeWrappedParagraphs(rightParas),
              },
            ],
          },
        ],
      };
      allBlocks.push(colTable);
    } else {
      let prevBot: number | null = null;
      const paras = lines.map((l) => {
        const p = buildParagraphFromLine(l, prevBot, pageLeft, contentWidth);
        prevBot = l.bottomY;
        return p;
      });
      allBlocks.push(...mergeWrappedParagraphs(paras));
    }
  }

  if (totalChars < 40) {
    warnings.push({
      id: createId('warn'),
      severity: 'warning',
      title: 'Scanned or Image-Based PDF Detected',
      detail:
        'Very little selectable text was found in this PDF. Scanned/image PDFs cannot be directly edited as text without OCR. Please upload a text-based PDF or Word (.docx) file.',
    });
  } else {
    warnings.push({
      id: createId('warn'),
      severity: 'info',
      title: 'PDF Layout & Fidelity Imported',
      detail: detectedTwoCol
        ? 'Two-column PDF layout was preserved as an editable side-by-side layout along with fonts, colors, and hyperlinks. Complex overlapping vector graphics (if any) are omitted.'
        : 'PDF fonts, sizes, colors, alignment, rules, and hyperlinks were extracted into editable blocks. Complex vector artwork or custom embedded fonts may use closest standard equivalents.',
    });
  }

  if (complexVectorsDetected) {
    warnings.push({
      id: createId('warn'),
      severity: 'warning',
      title: 'Complex Vector Graphics Detected',
      detail:
        'This PDF contains intricate vector paths/shapes (such as icons, skill bars, or charts) that cannot be converted into editable text runs.',
    });
  }

  // Group into sections
  const sections: ResumeSection[] = [
    {
      id: createId('sec'),
      title: 'Header & Contact',
      isHeaderGroup: true,
      visible: true,
      blocks: [],
    },
  ];
  let seenHeading = false;

  for (let i = 0; i < allBlocks.length; i++) {
    const blk = allBlocks[i];
    if (blk.kind === 'paragraph') {
      const text = paragraphPlainText(blk).trim();
      const firstFontSize = blk.runs[0]?.style.fontSizePt || 10.5;
      const isBold = Boolean(blk.runs[0]?.style.bold);
      const isHeading =
        blk.style.listType !== 'bullet' &&
        blk.style.listType !== 'numbered' &&
        text.length >= 2 &&
        text.length <= 55 &&
        (isLikelyHeadingText(text) || (Boolean(blk.style.border?.bottom) && text.split(/\s+/).length <= 5) || (isBold && firstFontSize >= 11.5 && i > 0 && text.split(/\s+/).length <= 4));

      if (isHeading) {
        seenHeading = true;
        blk.role = 'heading';
        sections.push({
          id: createId('sec'),
          title: text.replace(/[:：]+$/, '').trim(),
          visible: true,
          headingBlock: blk,
          blocks: [],
        });
        continue;
      }

      if (!seenHeading && sections[0].blocks.length === 0 && text.length > 0 && text.length <= 60) {
        blk.role = 'name';
      }
    }
    sections[sections.length - 1].blocks.push(blk);
  }

  if (sections[0].blocks.length === 0 && sections.length > 1) {
    sections.shift();
  }

  const marginLeft = Number.isFinite(minXGlobal) ? Math.max(24, Math.min(64, Math.round(minXGlobal))) : 44;
  const marginRight = maxXGlobal > 0 ? Math.max(24, Math.min(64, Math.round(pageWidthPt - maxXGlobal))) : 44;
  const marginTop = Number.isFinite(minYGlobal) ? Math.max(24, Math.min(64, Math.round(minYGlobal))) : 40;
  const marginBottom = maxYGlobal > 0 ? Math.max(24, Math.min(64, Math.round(pageHeightPt - maxYGlobal))) : 40;

  const page: PageDimensions = {
    preset: detectPaperPreset(pageWidthPt, pageHeightPt),
    widthPt: Number(pageWidthPt.toFixed(2)),
    heightPt: Number(pageHeightPt.toFixed(2)),
    marginTopPt: marginTop,
    marginRightPt: marginRight,
    marginBottomPt: marginBottom,
    marginLeftPt: marginLeft,
    headerPt: 22,
    footerPt: 22,
  };

  const firstBodyRun = allBlocks.find((b): b is ParagraphBlock => b.kind === 'paragraph' && b.role !== 'name')?.runs[0];

  const doc: ResumeDocument = {
    id: createId('doc'),
    fileName,
    sourceFormat: 'pdf',
    lastModified: Date.now(),
    page,
    defaults: {
      fontFamily: firstBodyRun?.style.fontFamily || 'Calibri',
      fontSizePt: firstBodyRun?.style.fontSizePt || 10.5,
      color: firstBodyRun?.style.color || '#1F2937',
      lineHeight: 1.18,
      spaceAfterPt: 3,
      accentColor: '#1E3A5F',
    },
    header: { enabled: false, blocks: [], showPageNumbers: false, pageNumberPosition: 'right' },
    footer: { enabled: false, blocks: [], showPageNumbers: false, pageNumberPosition: 'right' },
    sections,
    warnings,
  };

  computeNumberedListIndices(doc);
  return doc;
}
