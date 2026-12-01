import { PDFDocument, PDFFont, PDFName, PDFPage, PDFString, StandardFonts, rgb } from 'pdf-lib';
import { DividerBlock, ResumeDocument } from '../../types/document';
import { formatHyperlinkHref, paragraphPlainText } from '../../utils/documentHelpers';

type FontFamilyBucket = 'sans' | 'serif' | 'mono';

interface FontSet {
  sans: Record<'normal' | 'bold' | 'italic' | 'boldItalic', PDFFont>;
  serif: Record<'normal' | 'bold' | 'italic' | 'boldItalic', PDFFont>;
  mono: Record<'normal' | 'bold' | 'italic' | 'boldItalic', PDFFont>;
}

async function loadFontSet(pdfDoc: PDFDocument): Promise<FontSet> {
  return {
    sans: {
      normal: await pdfDoc.embedFont(StandardFonts.Helvetica),
      bold: await pdfDoc.embedFont(StandardFonts.HelveticaBold),
      italic: await pdfDoc.embedFont(StandardFonts.HelveticaOblique),
      boldItalic: await pdfDoc.embedFont(StandardFonts.HelveticaBoldOblique),
    },
    serif: {
      normal: await pdfDoc.embedFont(StandardFonts.TimesRoman),
      bold: await pdfDoc.embedFont(StandardFonts.TimesRomanBold),
      italic: await pdfDoc.embedFont(StandardFonts.TimesRomanItalic),
      boldItalic: await pdfDoc.embedFont(StandardFonts.TimesRomanBoldItalic),
    },
    mono: {
      normal: await pdfDoc.embedFont(StandardFonts.Courier),
      bold: await pdfDoc.embedFont(StandardFonts.CourierBold),
      italic: await pdfDoc.embedFont(StandardFonts.CourierOblique),
      boldItalic: await pdfDoc.embedFont(StandardFonts.CourierBoldOblique),
    },
  };
}

function classifyFontBucket(cssFontFamily: string): FontFamilyBucket {
  const lower = cssFontFamily.toLowerCase();
  if (/consolas|courier|mono|fira\s*code|jetbrains/.test(lower)) return 'mono';
  if (/times|georgia|garamond|cambria|palatino|serif/.test(lower) && !/sans-serif/.test(lower)) return 'serif';
  return 'sans';
}

function pickFont(set: FontSet, cssFontFamily: string, bold: boolean, italic: boolean): PDFFont {
  const bucket = classifyFontBucket(cssFontFamily);
  const group = set[bucket];
  if (bold && italic) return group.boldItalic;
  if (bold) return group.bold;
  if (italic) return group.italic;
  return group.normal;
}

function parseCssColor(cssColor: string): { r: number; g: number; b: number; a: number } {
  const rgba = cssColor.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)(?:,\s*([\d.]+))?\)/i);
  if (rgba) {
    return {
      r: Number(rgba[1]) / 255,
      g: Number(rgba[2]) / 255,
      b: Number(rgba[3]) / 255,
      a: rgba[4] !== undefined ? Number(rgba[4]) : 1,
    };
  }
  const hex = cssColor.replace(/^#/, '');
  if (/^[0-9a-f]{6}$/i.test(hex)) {
    return {
      r: parseInt(hex.slice(0, 2), 16) / 255,
      g: parseInt(hex.slice(2, 4), 16) / 255,
      b: parseInt(hex.slice(4, 6), 16) / 255,
      a: 1,
    };
  }
  return { r: 0.12, g: 0.16, b: 0.22, a: 1 };
}

const UNICODE_REPLACEMENTS: Record<string, string> = {
  '▪': '•',
  '●': '•',
  '◦': '•',
  '‣': '•',
  '■': '•',
  '□': '•',
  '➢': '>',
  '➤': '>',
  '→': '->',
  '←': '<-',
  '✓': '+',
  '✔': '+',
  '★': '*',
  '\u00A0': ' ',
  '\u200B': '',
};

function sanitizeWinAnsiText(text: string, font: PDFFont): string {
  let out = '';
  for (const ch of text) {
    const mapped = UNICODE_REPLACEMENTS[ch] ?? ch;
    for (const c of mapped) {
      try {
        font.encodeText(c);
        out += c;
      } catch {
        out += '?';
      }
    }
  }
  return out;
}

function addUriAnnotation(pdfDoc: PDFDocument, page: PDFPage, x1: number, y1: number, x2: number, y2: number, url: string) {
  const linkAnnot = pdfDoc.context.obj({
    Type: 'Annot',
    Subtype: 'Link',
    Rect: [x1, y1, x2, y2],
    Border: [0, 0, 0],
    A: {
      Type: 'Action',
      S: 'URI',
      URI: PDFString.of(formatHyperlinkHref(url)),
    },
  });
  const annotRef = pdfDoc.context.register(linkAnnot);
  const annots = page.node.lookup(PDFName.of('Annots'));
  if (annots && 'push' in annots) {
    (annots as { push: (v: unknown) => void }).push(annotRef);
  } else {
    page.node.set(PDFName.of('Annots'), pdfDoc.context.obj([annotRef]));
  }
}

interface TextSegmentMeasurement {
  text: string;
  xPt: number;
  yBottomPt: number;
  widthPt: number;
  heightPt: number;
}

function measureTextNodeLineSegments(
  textNode: Text,
  pageRect: DOMRect,
  scaleX: number,
  scaleY: number,
  fontSizePx: number
): TextSegmentMeasurement[] {
  const raw = textNode.textContent || '';
  if (!raw || !raw.replace(/\u00A0/g, ' ').trim()) return [];

  // Tokenize into words + whitespace so each line segment aligns precisely
  const tokens = raw.match(/\S+|\s+/g) || [raw];
  const segments: TextSegmentMeasurement[] = [];
  let offset = 0;

  let curText = '';
  let curMinLeft = Infinity;
  let curMaxRight = -Infinity;
  let curTop = Infinity;
  let curBottom = -Infinity;
  let lastLineTop: number | null = null;

  const flush = () => {
    if (curText && curMinLeft < Infinity) {
      segments.push({
        text: curText,
        xPt: (curMinLeft - pageRect.left) * scaleX,
        yBottomPt: (curBottom - pageRect.top) * scaleY,
        widthPt: (curMaxRight - curMinLeft) * scaleX,
        heightPt: (curBottom - curTop) * scaleY,
      });
    }
    curText = '';
    curMinLeft = Infinity;
    curMaxRight = -Infinity;
    curTop = Infinity;
    curBottom = -Infinity;
  };

  for (const tok of tokens) {
    const start = offset;
    const end = offset + tok.length;
    offset = end;

    const range = document.createRange();
    range.setStart(textNode, start);
    range.setEnd(textNode, end);
    const rects = range.getClientRects();
    if (!rects.length) {
      curText += tok;
      continue;
    }

    const r = rects[0];
    if (r.width === 0 && r.height === 0) {
      curText += tok;
      continue;
    }

    if (lastLineTop !== null && Math.abs(r.top - lastLineTop) > Math.max(2, fontSizePx * 0.45)) {
      flush();
    }
    lastLineTop = r.top;
    curText += tok;
    curMinLeft = Math.min(curMinLeft, r.left);
    curMaxRight = Math.max(curMaxRight, r.right);
    curTop = Math.min(curTop, r.top);
    curBottom = Math.max(curBottom, r.bottom);
  }
  flush();
  return segments;
}

/**
 * Exports a pixel-accurate, vector-text PDF with clickable hyperlinks directly from
 * the paginated DOM canvas. Falls back to AST-based rendering if DOM is not mounted.
 */
export async function exportPdfBytes(doc: ResumeDocument): Promise<Uint8Array> {
  const pdfDoc = await PDFDocument.create();
  pdfDoc.setTitle(doc.fileName || 'Resume');
  pdfDoc.setCreator('ResumeStudio Pro');
  const fontSet = await loadFontSet(pdfDoc);

  const pageEls =
    typeof document !== 'undefined'
      ? Array.from(document.querySelectorAll<HTMLElement>('.resume-page'))
      : [];

  if (pageEls.length === 0) {
    return exportPdfFallbackFromAst(doc, pdfDoc, fontSet);
  }

  const pageW = doc.page.widthPt;
  const pageH = doc.page.heightPt;

  for (const pageEl of pageEls) {
    const pdfPage = pdfDoc.addPage([pageW, pageH]);
    const pageRect = pageEl.getBoundingClientRect();
    if (pageRect.width <= 0 || pageRect.height <= 0) continue;

    const scaleX = pageW / pageRect.width;
    const scaleY = pageH / pageRect.height;
    const CSS_PX_TO_PT = 72 / 96; // getComputedStyle() values are unscaled by CSS transform: scale(zoom)

    // 1. Draw cell backgrounds, paragraph shading, borders, and divider lines
    const boxEls = pageEl.querySelectorAll<HTMLElement>('td, .resume-block, .resume-divider-line');
    boxEls.forEach((box) => {
      const cs = window.getComputedStyle(box);
      const rect = box.getBoundingClientRect();
      if (rect.width <= 0 || rect.height < 0) return;
      if (rect.height === 0 && !box.classList.contains('resume-divider-line')) return;
      const x = (rect.left - pageRect.left) * scaleX;
      const w = rect.width * scaleX;
      const h = rect.height * scaleY;
      const yBottom = pageH - ((rect.bottom - pageRect.top) * scaleY);

      const bg = parseCssColor(cs.backgroundColor);
      if (bg.a > 0.05 && !(bg.r > 0.99 && bg.g > 0.99 && bg.b > 0.99)) {
        pdfPage.drawRectangle({
          x,
          y: yBottom,
          width: w,
          height: h,
          color: rgb(bg.r, bg.g, bg.b),
          opacity: bg.a,
        });
      }

      const drawBorderEdge = (widthStr: string, styleStr: string, colorStr: string, side: 'top' | 'bottom' | 'left' | 'right') => {
        const bw = parseFloat(widthStr) || 0;
        if (bw <= 0 || styleStr === 'none') return;
        const c = parseCssColor(colorStr);
        const thickness = Math.max(0.5, bw * CSS_PX_TO_PT);
        const dashArray = styleStr === 'dashed' ? [4, 3] : styleStr === 'dotted' ? [1.2, 2.2] : undefined;
        if (side === 'bottom') {
          pdfPage.drawLine({ start: { x, y: yBottom }, end: { x: x + w, y: yBottom }, thickness, color: rgb(c.r, c.g, c.b), dashArray });
        } else if (side === 'top') {
          pdfPage.drawLine({ start: { x, y: yBottom + h }, end: { x: x + w, y: yBottom + h }, thickness, color: rgb(c.r, c.g, c.b), dashArray });
        } else if (side === 'left') {
          pdfPage.drawLine({ start: { x, y: yBottom }, end: { x, y: yBottom + h }, thickness, color: rgb(c.r, c.g, c.b), dashArray });
        } else {
          pdfPage.drawLine({ start: { x: x + w, y: yBottom }, end: { x: x + w, y: yBottom + h }, thickness, color: rgb(c.r, c.g, c.b), dashArray });
        }
      };

      drawBorderEdge(cs.borderBottomWidth, cs.borderBottomStyle, cs.borderBottomColor, 'bottom');
      drawBorderEdge(cs.borderTopWidth, cs.borderTopStyle, cs.borderTopColor, 'top');
      drawBorderEdge(cs.borderLeftWidth, cs.borderLeftStyle, cs.borderLeftColor, 'left');
      drawBorderEdge(cs.borderRightWidth, cs.borderRightStyle, cs.borderRightColor, 'right');
    });

    // 2. Draw all text runs (including markers, page numbers, headers, footers, table cells)
    const textParents = pageEl.querySelectorAll<HTMLElement>(
      '.resume-editable span, .resume-editable a, .resume-list-marker, .resume-page-number'
    );
    const seenTextNodes = new Set<Text>();

    textParents.forEach((el) => {
      if (el.dataset.runKind === 'tab') return;
      const cs = window.getComputedStyle(el);
      const rawFontPx = parseFloat(cs.fontSize);
      const fontSizePt = Math.max(6, rawFontPx * CSS_PX_TO_PT);
      const scaledFontPx = fontSizePt / scaleY;
      const bold = Number(cs.fontWeight) >= 600 || cs.fontWeight === 'bold';
      const italic = cs.fontStyle === 'italic';
      const font = pickFont(fontSet, cs.fontFamily, bold, italic);
      const color = parseCssColor(cs.color);
      const isUnderline = cs.textDecorationLine.includes('underline');
      const isStrike = cs.textDecorationLine.includes('line-through');
      const isUpper = cs.textTransform === 'uppercase';
      const anchor = el.closest('a') as HTMLAnchorElement | null;
      const linkUrl = anchor?.dataset.linkUrl || anchor?.getAttribute('href') || undefined;

      const walker = document.createTreeWalker(el, NodeFilter.SHOW_TEXT);
      let node: Node | null;
      while ((node = walker.nextNode())) {
        const txtNode = node as Text;
        if (seenTextNodes.has(txtNode)) continue;
        seenTextNodes.add(txtNode);

        const segs = measureTextNodeLineSegments(txtNode, pageRect, scaleX, scaleY, scaledFontPx);
        for (const seg of segs) {
          const textVal = isUpper ? seg.text.toUpperCase() : seg.text;
          const safeText = sanitizeWinAnsiText(textVal, font);
          if (!safeText.trim()) continue;

          // Baseline lies ~80% down the line rect height
          const baselineY = pageH - seg.yBottomPt + fontSizePt * 0.18;

          // Standard PDF fonts (Helvetica/Times) can be slightly wider than web fonts (Calibri/Inter).
          // Fit fontSizePt if needed so text never overflows the measured DOM width or right margin.
          const maxAllowedW = Math.max(12, pageW - doc.page.marginRightPt - seg.xPt);
          const targetW = Math.min(seg.widthPt > 4 ? seg.widthPt * 1.01 : maxAllowedW, maxAllowedW);
          const rawPdfW = font.widthOfTextAtSize(safeText, fontSizePt);
          const drawSizePt =
            rawPdfW > targetW && rawPdfW > 0
              ? Math.max(6, fontSizePt * (targetW / rawPdfW))
              : fontSizePt;

          pdfPage.drawText(safeText, {
            x: seg.xPt,
            y: baselineY,
            size: drawSizePt,
            font,
            color: rgb(color.r, color.g, color.b),
          });

          const drawnWidth = font.widthOfTextAtSize(safeText, drawSizePt);
          if (isUnderline) {
            pdfPage.drawLine({
              start: { x: seg.xPt, y: baselineY - 1.5 },
              end: { x: seg.xPt + drawnWidth, y: baselineY - 1.5 },
              thickness: Math.max(0.5, fontSizePt * 0.06),
              color: rgb(color.r, color.g, color.b),
            });
          }
          if (isStrike) {
            pdfPage.drawLine({
              start: { x: seg.xPt, y: baselineY + fontSizePt * 0.3 },
              end: { x: seg.xPt + drawnWidth, y: baselineY + fontSizePt * 0.3 },
              thickness: Math.max(0.5, fontSizePt * 0.06),
              color: rgb(color.r, color.g, color.b),
            });
          }
          if (linkUrl) {
            addUriAnnotation(
              pdfDoc,
              pdfPage,
              seg.xPt,
              baselineY - 2,
              seg.xPt + drawnWidth,
              baselineY + fontSizePt,
              linkUrl
            );
          }
        }
      }
    });
  }

  return pdfDoc.save();
}

async function exportPdfFallbackFromAst(doc: ResumeDocument, pdfDoc: PDFDocument, fontSet: FontSet): Promise<Uint8Array> {
  let page = pdfDoc.addPage([doc.page.widthPt, doc.page.heightPt]);
  let cursorY = doc.page.heightPt - doc.page.marginTopPt;
  const contentW = doc.page.widthPt - doc.page.marginLeftPt - doc.page.marginRightPt;

  const ensureSpace = (neededPt: number) => {
    if (cursorY - neededPt < doc.page.marginBottomPt) {
      page = pdfDoc.addPage([doc.page.widthPt, doc.page.heightPt]);
      cursorY = doc.page.heightPt - doc.page.marginTopPt;
    }
  };

  for (const sec of doc.sections) {
    if (!sec.visible) continue;
    const allBlocks: Array<
      | { kind: 'paragraph'; p: typeof sec.headingBlock }
      | { kind: 'divider'; d: DividerBlock }
      | { kind: 'pageBreak' }
    > = [];
    if (sec.headingBlock) {
      allBlocks.push({ kind: 'paragraph', p: sec.headingBlock });
    }
    for (const b of sec.blocks) {
      if (b.kind === 'pageBreak') {
        allBlocks.push({ kind: 'pageBreak' });
      } else if (b.kind === 'divider') {
        allBlocks.push({ kind: 'divider', d: b });
      } else if (b.kind === 'paragraph') {
        allBlocks.push({ kind: 'paragraph', p: b });
      } else if (b.kind === 'table') {
        for (const r of b.rows) {
          for (const c of r.cells) {
            for (const cp of c.blocks) {
              allBlocks.push({ kind: 'paragraph', p: cp });
            }
          }
        }
      }
    }

    for (const item of allBlocks) {
      if (item.kind === 'pageBreak') {
        page = pdfDoc.addPage([doc.page.widthPt, doc.page.heightPt]);
        cursorY = doc.page.heightPt - doc.page.marginTopPt;
        continue;
      }
      if (item.kind === 'divider') {
        const div = item.d;
        const needed = (div.spaceBeforePt ?? 4) + (div.spaceAfterPt ?? 6) + (div.thicknessPt ?? 1);
        ensureSpace(needed);
        cursorY -= div.spaceBeforePt ?? 4;
        const lineW = contentW * ((div.widthPct ?? 100) / 100);
        const startX =
          div.align === 'left'
            ? doc.page.marginLeftPt
            : div.align === 'right'
              ? doc.page.marginLeftPt + (contentW - lineW)
              : doc.page.marginLeftPt + (contentW - lineW) / 2;
        const c = parseCssColor(div.color || '#CBD5E1');
        const dashArray = div.lineStyle === 'dashed' ? [4, 3] : div.lineStyle === 'dotted' ? [1.2, 2.2] : undefined;
        page.drawLine({
          start: { x: startX, y: cursorY },
          end: { x: startX + lineW, y: cursorY },
          thickness: Math.max(0.5, div.thicknessPt || 1),
          color: rgb(c.r, c.g, c.b),
          dashArray,
        });
        cursorY -= (div.thicknessPt || 1) + (div.spaceAfterPt ?? 6);
        continue;
      }
      const p = item.p!;
      if (p.style.pageBreakBefore) {
        page = pdfDoc.addPage([doc.page.widthPt, doc.page.heightPt]);
        cursorY = doc.page.heightPt - doc.page.marginTopPt;
      }
      const text = paragraphPlainText(p).trim();
      if (!text) {
        cursorY -= 6;
        continue;
      }
      const st = p.runs[0]?.style || {};
      const fontSize = st.fontSizePt || doc.defaults.fontSizePt;
      const font = pickFont(fontSet, st.fontFamily || doc.defaults.fontFamily, Boolean(st.bold), Boolean(st.italic));
      const color = parseCssColor(st.color || doc.defaults.color);
      const lineH = fontSize * (p.style.lineHeight || 1.2);
      const indent = p.style.indentLeftPt || 0;

      // Word wrap
      const words = sanitizeWinAnsiText(st.allCaps ? text.toUpperCase() : text, font).split(/\s+/);
      const lines: string[] = [];
      let line = '';
      for (const w of words) {
        const test = line ? `${line} ${w}` : w;
        if (font.widthOfTextAtSize(test, fontSize) > contentW - indent && line) {
          lines.push(line);
          line = w;
        } else {
          line = test;
        }
      }
      if (line) lines.push(line);

      cursorY -= p.style.spaceBeforePt || 0;
      for (const l of lines) {
        ensureSpace(lineH);
        cursorY -= lineH;
        page.drawText(l, {
          x: doc.page.marginLeftPt + indent,
          y: cursorY,
          size: fontSize,
          font,
          color: rgb(color.r, color.g, color.b),
        });
      }
      cursorY -= p.style.spaceAfterPt ?? 3;
    }
  }
  return pdfDoc.save();
}

export async function downloadPdfFile(doc: ResumeDocument): Promise<void> {
  const bytes = await exportPdfBytes(doc);
  const blob = new Blob([bytes as BlobPart], { type: 'application/pdf' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${(doc.fileName || 'Resume').trim()}.pdf`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2500);
}
