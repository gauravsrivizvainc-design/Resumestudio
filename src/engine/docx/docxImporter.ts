import JSZip from 'jszip';
import {
  BlockNode,
  DocumentDefaults,
  ImportWarning,
  InlineRun,
  PageDimensions,
  PaperSizePreset,
  ParagraphBlock,
  ResumeDocument,
  ResumeSection,
  TableBorderEdge,
  TableCell,
  TableCellBorders,
  TableRow,
} from '../../types/document';
import {
  computeNumberedListIndices,
  mergeAdjacentRuns,
  normalizeHexColor,
  paragraphPlainText,
  twipsToPt,
} from '../../utils/documentHelpers';
import { createId } from '../../utils/id';
import {
  NS_W,
  SECTION_HEADING_KW,
  isLikelyHeadingText,
  serializeXml,
  xmlAttr,
  xmlChild,
  xmlChildren,
} from './ooxmlUtils';
import {
  ResolvedDocxContext,
  parseNumberingXml,
  parseRelsXml,
  parseStylesXml,
  parseThemeXml,
  resolveParagraphStyle,
  resolveRunStyle,
} from './styleResolver';

function parseXmlString(xml: string): Document {
  return new DOMParser().parseFromString(xml, 'application/xml');
}

function parseBorders(bordersEl: Element | null): TableCellBorders | undefined {
  if (!bordersEl) return undefined;
  const out: TableCellBorders = {};
  const mapSide = (sideName: 'top' | 'right' | 'bottom' | 'left') => {
    const el = xmlChild(bordersEl, sideName);
    if (!el) return;
    const val = xmlAttr(el, 'val') || 'single';
    if (val === 'none' || val === 'nil') {
      out[sideName] = { color: '#000000', sizePt: 0, style: 'none' };
      return;
    }
    const sz = Number(xmlAttr(el, 'sz') || '4');
    const style: TableBorderEdge['style'] =
      val === 'dashed' ? 'dashed' : val === 'dotted' ? 'dotted' : val === 'double' ? 'double' : 'single';
    out[sideName] = {
      color: normalizeHexColor(xmlAttr(el, 'color')) || '#D1D5DB',
      sizePt: Math.max(0.5, sz / 8),
      style,
    };
  };
  mapSide('top');
  mapSide('right');
  mapSide('bottom');
  mapSide('left');
  return Object.keys(out).length ? out : undefined;
}

function parseRunsFromRunElement(
  rEl: Element,
  pPr: Element | null,
  ctx: ResolvedDocxContext,
  hyperlink?: InlineRun['hyperlink']
): { runs: InlineRun[]; hasPageBreak: boolean; warnings: string[] } {
  const rPr = xmlChild(rEl, 'rPr');
  const rawRPrXml = rPr ? serializeXml(rPr) : undefined;
  const resolvedStyle = resolveRunStyle(rPr, pPr, ctx);
  const runs: InlineRun[] = [];
  const warnings: string[] = [];
  let hasPageBreak = false;

  for (const child of xmlChildren(rEl)) {
    const tag = child.localName;
    if (tag === 'rPr') continue;
    if (tag === 't') {
      runs.push({
        id: createId('run'),
        kind: 'text',
        text: child.textContent || '',
        style: { ...resolvedStyle },
        hyperlink,
        rawRPrXml,
      });
    } else if (tag === 'tab') {
      runs.push({
        id: createId('run'),
        kind: 'tab',
        text: '\t',
        style: { ...resolvedStyle },
        rawRPrXml,
      });
    } else if (tag === 'br') {
      const brType = xmlAttr(child, 'type');
      if (brType === 'page') {
        hasPageBreak = true;
      } else {
        runs.push({
          id: createId('run'),
          kind: 'break',
          text: '\n',
          style: { ...resolvedStyle },
          rawRPrXml,
        });
      }
    } else if (tag === 'drawing' || tag === 'pict' || tag === 'object') {
      warnings.push(`Embedded ${tag} graphic preserved in DOCX package.`);
      // Extract any textbox paragraphs if present inside drawing/pict
      const txbx = child.getElementsByTagNameNS(NS_W, 'txbxContent')[0];
      if (txbx) {
        const text = [...txbx.getElementsByTagNameNS(NS_W, 't')].map((t) => t.textContent).join(' ').trim();
        if (text) {
          warnings.push(`Text inside floating textbox ("${text.slice(0, 40)}...") was extracted.`);
        }
      }
      const wrapper = rEl.cloneNode(false) as Element;
      if (rPr) wrapper.appendChild(rPr.cloneNode(true));
      wrapper.appendChild(child.cloneNode(true));
      runs.push({
        id: createId('run'),
        kind: 'opaque',
        text: '',
        style: {},
        rawNodeXml: serializeXml(wrapper),
      });
    } else {
      const wrapper = rEl.cloneNode(false) as Element;
      if (rPr) wrapper.appendChild(rPr.cloneNode(true));
      wrapper.appendChild(child.cloneNode(true));
      runs.push({
        id: createId('run'),
        kind: 'opaque',
        text: '',
        style: {},
        rawNodeXml: serializeXml(wrapper),
      });
    }
  }
  return { runs, hasPageBreak, warnings };
}

function parseParagraphElement(
  pEl: Element,
  ctx: ResolvedDocxContext,
  warningsSet: Set<string>
): { blocks: BlockNode[] } {
  const pPr = xmlChild(pEl, 'pPr');
  const rawPPrXml = pPr ? serializeXml(pPr) : undefined;
  const style = resolveParagraphStyle(pPr, ctx);
  const runs: InlineRun[] = [];
  const outputBlocks: BlockNode[] = [];

  // Track simple Word field hyperlinks: fldChar begin -> instrText HYPERLINK "url" -> separate -> text -> end
  let fieldState: { mode: 'none' | 'instr' | 'display'; instr: string } = { mode: 'none', instr: '' };

  for (const child of xmlChildren(pEl)) {
    const tag = child.localName;
    if (tag === 'pPr' || tag === 'bookmarkStart' || tag === 'bookmarkEnd' || tag === 'proofErr') {
      continue;
    }

    if (tag === 'r') {
      const fldChar = xmlChild(child, 'fldChar');
      if (fldChar) {
        const fldType = xmlAttr(fldChar, 'fldCharType');
        if (fldType === 'begin') fieldState = { mode: 'instr', instr: '' };
        else if (fldType === 'separate') fieldState.mode = 'display';
        else if (fldType === 'end') fieldState = { mode: 'none', instr: '' };
        continue;
      }
      const instrText = xmlChild(child, 'instrText');
      if (instrText && fieldState.mode === 'instr') {
        fieldState.instr += instrText.textContent || '';
        continue;
      }

      let fieldHyperlink: InlineRun['hyperlink'] | undefined;
      if (fieldState.mode === 'display') {
        const match = fieldState.instr.match(/HYPERLINK\s+"([^"]+)"/i);
        if (match) {
          fieldHyperlink = { url: match[1] };
        }
      }

      const parsed = parseRunsFromRunElement(child, pPr, ctx, fieldHyperlink);
      parsed.warnings.forEach((w) => warningsSet.add(w));
      runs.push(...parsed.runs);
      if (parsed.hasPageBreak) {
        outputBlocks.push({
          id: createId('p'),
          kind: 'paragraph',
          style: { ...style },
          runs: mergeAdjacentRuns(runs.splice(0)),
          rawPPrXml,
        });
        outputBlocks.push({ id: createId('pb'), kind: 'pageBreak' });
      }
    } else if (tag === 'hyperlink') {
      const rId = xmlAttr(child, 'id');
      const anchor = xmlAttr(child, 'anchor');
      const tooltip = xmlAttr(child, 'tooltip') || undefined;
      const targetUrl = (rId && ctx.rels.get(rId)) || (anchor ? `#${anchor}` : '');
      const linkInfo: InlineRun['hyperlink'] | undefined = targetUrl
        ? { url: targetUrl, tooltip, relId: rId || undefined }
        : undefined;

      for (const hChild of xmlChildren(child)) {
        if (hChild.localName === 'r') {
          const parsed = parseRunsFromRunElement(hChild, pPr, ctx, linkInfo);
          parsed.warnings.forEach((w) => warningsSet.add(w));
          runs.push(...parsed.runs);
        }
      }
    } else if (tag === 'sdt') {
      const sdtContent = xmlChild(child, 'sdtContent');
      if (sdtContent) {
        for (const sChild of xmlChildren(sdtContent)) {
          if (sChild.localName === 'r') {
            const parsed = parseRunsFromRunElement(sChild, pPr, ctx);
            runs.push(...parsed.runs);
          }
        }
      }
    } else {
      runs.push({
        id: createId('run'),
        kind: 'opaque',
        text: '',
        style: {},
        rawNodeXml: serializeXml(child),
      });
    }
  }

  const pBlock: ParagraphBlock = {
    id: createId('p'),
    kind: 'paragraph',
    style,
    runs: mergeAdjacentRuns(runs),
    rawPPrXml,
  };

  // Preserve empty border-bottom paragraphs (section divider lines) as editable DividerBlocks
  const text = paragraphPlainText(pBlock).trim();
  if (!text && style.border?.bottom && runs.every((r) => !r.text.trim())) {
    const bStyle = style.border.bottom.style;
    const lineStyle = bStyle === 'dashed' ? 'dashed' : bStyle === 'dotted' ? 'dotted' : 'solid';
    outputBlocks.push({
      id: createId('div'),
      kind: 'divider',
      color: style.border.bottom.color || '#CBD5E1',
      thicknessPt: style.border.bottom.sizePt || 1,
      lineStyle,
      widthPct: 100,
      align: 'center',
      spaceBeforePt: style.spaceBeforePt ?? 4,
      spaceAfterPt: style.spaceAfterPt ?? 6,
    });
    return { blocks: outputBlocks };
  }

  // Detect bullet characters typed directly in text if numPr wasn't set
  if (!pBlock.style.listType && /^[•·▪●◦‣]\s+/.test(text)) {
    pBlock.style.listType = 'bullet';
    pBlock.role = 'bullet';
    if (pBlock.runs[0]?.kind === 'text') {
      pBlock.runs[0].text = pBlock.runs[0].text.replace(/^[•·▪●◦‣]\s+/, '');
    }
  } else if (pBlock.style.listType === 'bullet' || pBlock.style.listType === 'numbered') {
    pBlock.role = 'bullet';
  }

  outputBlocks.push(pBlock);
  return { blocks: outputBlocks };
}

function parseTableElement(
  tblEl: Element,
  ctx: ResolvedDocxContext,
  warningsSet: Set<string>
): BlockNode {
  const tblPr = xmlChild(tblEl, 'tblPr');
  const tblGrid = xmlChild(tblEl, 'tblGrid');
  const colWidthsPt: number[] = [];

  if (tblGrid) {
    for (const gc of xmlChildren(tblGrid)) {
      if (gc.localName === 'gridCol') {
        const w = Number(xmlAttr(gc, 'w') || '0');
        if (w > 0) colWidthsPt.push(twipsToPt(w));
      }
    }
  }

  const tableBorders = parseBorders(xmlChild(tblPr, 'tblBorders'));
  const rows: TableRow[] = [];

  for (const child of xmlChildren(tblEl)) {
    if (child.localName !== 'tr') continue;
    const trPr = xmlChild(child, 'trPr');
    const cells: TableCell[] = [];
    let colCursor = 0;

    for (const tcEl of xmlChildren(child)) {
      if (tcEl.localName !== 'tc') continue;
      const tcPr = xmlChild(tcEl, 'tcPr');
      const tcW = xmlChild(tcPr, 'tcW');
      const wType = xmlAttr(tcW, 'type') || 'dxa';
      const wVal = Number(xmlAttr(tcW, 'w') || '0');
      const widthPt = wType === 'dxa' && wVal > 0 ? twipsToPt(wVal) : colWidthsPt[colCursor];
      const gridSpan = Number(xmlAttr(xmlChild(tcPr, 'gridSpan'), 'val') || '1');
      const vMergeEl = xmlChild(tcPr, 'vMerge');
      const vMergeVal = vMergeEl ? xmlAttr(vMergeEl, 'val') : null;
      const shdFill = normalizeHexColor(xmlAttr(xmlChild(tcPr, 'shd'), 'fill'));
      const vAlignRaw = xmlAttr(xmlChild(tcPr, 'vAlign'), 'val');
      const verticalAlign: TableCell['verticalAlign'] =
        vAlignRaw === 'center' ? 'center' : vAlignRaw === 'bottom' ? 'bottom' : 'top';
      const tcMar = xmlChild(tcPr, 'tcMar');
      const readMar = (side: string): number | undefined => {
        const el = xmlChild(tcMar, side);
        const v = Number(xmlAttr(el, 'w') || 'NaN');
        return !Number.isNaN(v) ? twipsToPt(v) : undefined;
      };

      const cellParagraphs: ParagraphBlock[] = [];
      for (const cChild of xmlChildren(tcEl)) {
        if (cChild.localName === 'p') {
          const parsed = parseParagraphElement(cChild, ctx, warningsSet);
          for (const b of parsed.blocks) {
            if (b.kind === 'paragraph') cellParagraphs.push(b);
          }
        }
      }
      if (cellParagraphs.length === 0) {
        cellParagraphs.push({
          id: createId('p'),
          kind: 'paragraph',
          style: { spaceAfterPt: 0 },
          runs: [{ id: createId('run'), kind: 'text', text: '', style: {} }],
        });
      }

      cells.push({
        id: createId('tc'),
        widthPt,
        colSpan: gridSpan > 1 ? gridSpan : undefined,
        vMergeRestart: vMergeEl ? vMergeVal === 'restart' : undefined,
        vMergeContinue: vMergeEl ? vMergeVal !== 'restart' : undefined,
        backgroundColor: shdFill,
        verticalAlign,
        paddingTopPt: readMar('top') ?? 3,
        paddingRightPt: readMar('right') ?? 5,
        paddingBottomPt: readMar('bottom') ?? 3,
        paddingLeftPt: readMar('left') ?? 5,
        borders: parseBorders(xmlChild(tcPr, 'tcBorders')) || tableBorders,
        blocks: cellParagraphs,
        rawTcPrXml: tcPr ? serializeXml(tcPr) : undefined,
      });

      colCursor += gridSpan;
    }

    rows.push({
      id: createId('tr'),
      cells,
      rawTrPrXml: trPr ? serializeXml(trPr) : undefined,
    });
  }

  return {
    id: createId('tbl'),
    kind: 'table',
    colWidthsPt,
    rows,
    borders: tableBorders,
    rawTblPrXml: tblPr ? serializeXml(tblPr) : undefined,
    rawTblGridXml: tblGrid ? serializeXml(tblGrid) : undefined,
  };
}

function parseBodyNodes(
  container: Element,
  ctx: ResolvedDocxContext,
  warningsSet: Set<string>
): { blocks: BlockNode[]; sectPrEl: Element | null } {
  const blocks: BlockNode[] = [];
  let sectPrEl: Element | null = null;

  const visitElement = (el: Element) => {
    const tag = el.localName;
    if (tag === 'p') {
      const parsed = parseParagraphElement(el, ctx, warningsSet);
      blocks.push(...parsed.blocks);
    } else if (tag === 'tbl') {
      blocks.push(parseTableElement(el, ctx, warningsSet));
    } else if (tag === 'sdt') {
      const sdtContent = xmlChild(el, 'sdtContent');
      if (sdtContent) {
        for (const inner of xmlChildren(sdtContent)) visitElement(inner);
      }
    } else if (tag === 'sectPr') {
      sectPrEl = el;
    } else if (!['bookmarkStart', 'bookmarkEnd', 'proofErr'].includes(tag)) {
      warningsSet.add(`Preserved unsupported Word element <w:${tag}> intact for export.`);
      blocks.push({
        id: createId('op'),
        kind: 'opaque',
        label: `Word element (${tag})`,
        rawXml: serializeXml(el),
      });
    }
  };

  for (const child of xmlChildren(container)) {
    visitElement(child);
  }
  return { blocks, sectPrEl };
}

function classifyAndGroupSections(blocks: BlockNode[]): ResumeSection[] {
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

  for (let i = 0; i < blocks.length; i++) {
    const blk = blocks[i];
    if (blk.kind === 'paragraph') {
      const text = paragraphPlainText(blk).trim();
      const styleId = blk.style.styleId || '';
      const isHeading =
        blk.style.listType !== 'bullet' &&
        blk.style.listType !== 'numbered' &&
        text.length >= 2 &&
        text.length <= 60 &&
        (/^Heading/i.test(styleId) ||
          (i > 0 && isLikelyHeadingText(text)) ||
          (i === 0 && SECTION_HEADING_KW.test(text)) ||
          (Boolean(blk.style.border?.bottom) && i >= 1 && text.split(/\s+/).length <= 5 && text.length <= 42));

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

      if (!seenHeading) {
        if (sections[0].blocks.length === 0 && text.length > 0 && text.length <= 60) {
          blk.role = 'name';
        } else if (/@|https?:|linkedin|github|\+?\d[\d\s().-]{6,}/i.test(text)) {
          blk.role = 'contact';
        }
      }
    }
    sections[sections.length - 1].blocks.push(blk);
  }

  // If Header & Contact has no blocks and there are other sections, drop empty header group
  if (sections[0].blocks.length === 0 && sections.length > 1) {
    sections.shift();
  }
  return sections;
}

function detectPaperPreset(widthPt: number, heightPt: number): PaperSizePreset {
  const close = (a: number, b: number) => Math.abs(a - b) <= 8;
  if (close(widthPt, 612) && close(heightPt, 792)) return 'Letter';
  if (close(widthPt, 595.28) && close(heightPt, 841.89)) return 'A4';
  if (close(widthPt, 612) && close(heightPt, 1008)) return 'Legal';
  return 'Custom';
}

export async function importDocxFile(file: File | ArrayBuffer, fileNameOverride?: string): Promise<ResumeDocument> {
  const buffer = file instanceof ArrayBuffer ? file : await file.arrayBuffer();
  const fileName = (fileNameOverride || (file instanceof File ? file.name : 'Resume')).replace(/\.docx$/i, '');

  const zip = await JSZip.loadAsync(buffer);
  const docEntry = zip.file('word/document.xml');
  if (!docEntry) {
    throw new Error('Invalid DOCX archive: missing word/document.xml');
  }

  const zipEntries: Record<string, Uint8Array> = {};
  const entryTasks: Promise<void>[] = [];
  zip.forEach((path, entry) => {
    if (!entry.dir) {
      entryTasks.push(
        entry.async('uint8array').then((bytes) => {
          zipEntries[path] = bytes;
        })
      );
    }
  });
  await Promise.all(entryTasks);

  const documentXml = await docEntry.async('string');
  const stylesXml = await zip.file('word/styles.xml')?.async('string');
  const numberingXml = await zip.file('word/numbering.xml')?.async('string');
  const relsXml = await zip.file('word/_rels/document.xml.rels')?.async('string');
  const themeXml = await zip.file('word/theme/theme1.xml')?.async('string');

  const docDom = parseXmlString(documentXml);
  const bodyEl = docDom.getElementsByTagNameNS(NS_W, 'body')[0];
  if (!bodyEl) {
    throw new Error('Malformed DOCX document: missing <w:body>');
  }

  const stylesParsed = parseStylesXml(stylesXml ? parseXmlString(stylesXml) : null);
  const ctx: ResolvedDocxContext = {
    theme: parseThemeXml(themeXml ? parseXmlString(themeXml) : null),
    docDefaultsPPr: stylesParsed.docDefaultsPPr,
    docDefaultsRPr: stylesParsed.docDefaultsRPr,
    styles: stylesParsed.styles,
    numbering: parseNumberingXml(numberingXml ? parseXmlString(numberingXml) : null),
    rels: parseRelsXml(relsXml ? parseXmlString(relsXml) : null),
  };

  const warningsSet = new Set<string>();
  const { blocks, sectPrEl } = parseBodyNodes(bodyEl, ctx, warningsSet);

  // Page dimensions
  const pgSz = xmlChild(sectPrEl, 'pgSz');
  const pgMar = xmlChild(sectPrEl, 'pgMar');
  const widthPt = twipsToPt(Number(xmlAttr(pgSz, 'w') || '12240'));
  const heightPt = twipsToPt(Number(xmlAttr(pgSz, 'h') || '15840'));
  const page: PageDimensions = {
    preset: detectPaperPreset(widthPt, heightPt),
    widthPt,
    heightPt,
    marginTopPt: twipsToPt(Number(xmlAttr(pgMar, 'top') || '1008')),
    marginRightPt: twipsToPt(Number(xmlAttr(pgMar, 'right') || '1008')),
    marginBottomPt: twipsToPt(Number(xmlAttr(pgMar, 'bottom') || '1008')),
    marginLeftPt: twipsToPt(Number(xmlAttr(pgMar, 'left') || '1008')),
    headerPt: twipsToPt(Number(xmlAttr(pgMar, 'header') || '500')),
    footerPt: twipsToPt(Number(xmlAttr(pgMar, 'footer') || '500')),
  };

  // Multi-column section check
  const colsEl = xmlChild(sectPrEl, 'cols');
  const numCols = Number(xmlAttr(colsEl, 'num') || '1');
  if (numCols > 1) {
    warningsSet.add(
      `This DOCX uses ${numCols}-column Word section layout (<w:cols>). Paragraphs remain fully editable; multi-column table layouts preserve side-by-side columns.`
    );
  }

  // Headers & Footers
  const headerPaths: string[] = [];
  const footerPaths: string[] = [];
  const headerBlocks: ParagraphBlock[] = [];
  const footerBlocks: ParagraphBlock[] = [];

  if (sectPrEl) {
    for (const child of xmlChildren(sectPrEl)) {
      if (child.localName === 'headerReference') {
        const rId = xmlAttr(child, 'id');
        const target = rId && ctx.rels.get(rId);
        if (target) {
          const fullPath = target.startsWith('word/') ? target : `word/${target}`;
          headerPaths.push(fullPath);
          const hXml = await zip.file(fullPath)?.async('string');
          if (hXml) {
            const hDom = parseXmlString(hXml);
            const hRelsXml = await zip.file(fullPath.replace('word/', 'word/_rels/') + '.rels')?.async('string');
            const hCtx = hRelsXml ? { ...ctx, rels: parseRelsXml(parseXmlString(hRelsXml)) } : ctx;
            const parsed = parseBodyNodes(hDom.documentElement, hCtx, warningsSet);
            for (const b of parsed.blocks) {
              if (b.kind === 'paragraph') headerBlocks.push(b);
            }
          }
        }
      } else if (child.localName === 'footerReference') {
        const rId = xmlAttr(child, 'id');
        const target = rId && ctx.rels.get(rId);
        if (target) {
          const fullPath = target.startsWith('word/') ? target : `word/${target}`;
          footerPaths.push(fullPath);
          const fXml = await zip.file(fullPath)?.async('string');
          if (fXml) {
            const fDom = parseXmlString(fXml);
            const fRelsXml = await zip.file(fullPath.replace('word/', 'word/_rels/') + '.rels')?.async('string');
            const fCtx = fRelsXml ? { ...ctx, rels: parseRelsXml(parseXmlString(fRelsXml)) } : ctx;
            const parsed = parseBodyNodes(fDom.documentElement, fCtx, warningsSet);
            for (const b of parsed.blocks) {
              if (b.kind === 'paragraph') footerBlocks.push(b);
            }
          }
        }
      }
    }
  }

  // Defaults from Normal / docDefaults
  const normalStyle = resolveRunStyle(null, null, ctx);
  const normalPStyle = resolveParagraphStyle(null, ctx);
  const defaults: DocumentDefaults = {
    fontFamily: normalStyle.fontFamily || 'Calibri',
    fontSizePt: normalStyle.fontSizePt || 10.5,
    color: normalStyle.color || '#1F2937',
    lineHeight: normalPStyle.lineHeight || 1.15,
    spaceAfterPt: normalPStyle.spaceAfterPt ?? 4,
    accentColor: ctx.theme.colors.dk2 || '#1E3A5F',
  };

  const sections = classifyAndGroupSections(blocks);
  const warnings: ImportWarning[] = Array.from(warningsSet).map((detail) => ({
    id: createId('warn'),
    severity: 'info',
    title: 'DOCX Formatting Notice',
    detail,
  }));

  const hasNonEmptyHeader = headerBlocks.some((p) => paragraphPlainText(p).trim().length > 0);
  const hasNonEmptyFooter = footerBlocks.some((p) => paragraphPlainText(p).trim().length > 0);

  const doc: ResumeDocument = {
    id: createId('doc'),
    fileName,
    sourceFormat: 'docx',
    lastModified: Date.now(),
    page,
    defaults,
    header: {
      enabled: hasNonEmptyHeader,
      blocks: hasNonEmptyHeader ? headerBlocks : [],
      partPath: headerPaths[0],
    },
    footer: {
      enabled: hasNonEmptyFooter,
      showPageNumbers: false,
      pageNumberPosition: 'right',
      blocks: hasNonEmptyFooter ? footerBlocks : [],
      partPath: footerPaths[0],
    },
    sections,
    warnings,
    docxMeta: {
      zipEntries,
      documentXml,
      stylesXml,
      numberingXml,
      relsXml,
      themeXml,
      sectPrXml: sectPrEl ? serializeXml(sectPrEl) : undefined,
      headerPaths,
      footerPaths,
      hasStructuralChanges: false,
    },
  };

  computeNumberedListIndices(doc);
  return doc;
}
