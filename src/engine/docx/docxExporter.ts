import JSZip from 'jszip';
import {
  BlockNode,
  DividerBlock,
  InlineRun,
  ParagraphBlock,
  ResumeDocument,
  RunStyle,
  TableBlock,
  TableBorderEdge,
  TableCellBorders,
} from '../../types/document';
import { formatHyperlinkHref, ptToTwips } from '../../utils/documentHelpers';
import { escapeXml, NS_REL, NS_W, serializeXml, xmlChildren } from './ooxmlUtils';

const XML_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';

interface RelRegistry {
  nextId: number;
  entries: Array<{ id: string; type: string; target: string; targetMode?: string }>;
  urlToId: Map<string, string>;
}

function createRelRegistry(existingRelsXml?: string): RelRegistry {
  const entries: RelRegistry['entries'] = [];
  const urlToId = new Map<string, string>();
  let maxNum = 0;

  if (existingRelsXml) {
    const dom = new DOMParser().parseFromString(existingRelsXml, 'application/xml');
    const rels = dom.getElementsByTagName('Relationship');
    for (let i = 0; i < rels.length; i++) {
      const r = rels[i];
      const id = r.getAttribute('Id') || '';
      const type = r.getAttribute('Type') || '';
      const target = r.getAttribute('Target') || '';
      const targetMode = r.getAttribute('TargetMode') || undefined;
      if (!id) continue;
      const m = id.match(/^rId(\d+)$/);
      if (m) maxNum = Math.max(maxNum, Number(m[1]));
      entries.push({ id, type, target, targetMode });
      if (type.endsWith('/hyperlink') && targetMode === 'External') {
        urlToId.set(target, id);
      }
    }
  }

  return { nextId: maxNum + 1, entries, urlToId };
}

function registerHyperlink(reg: RelRegistry, url: string): string {
  const formatted = formatHyperlinkHref(url);
  const existing = reg.urlToId.get(formatted);
  if (existing) return existing;
  const id = `rId${reg.nextId++}`;
  reg.entries.push({
    id,
    type: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink',
    target: formatted,
    targetMode: 'External',
  });
  reg.urlToId.set(formatted, id);
  return id;
}

function ensureRelEntry(reg: RelRegistry, type: string, target: string): string {
  const found = reg.entries.find((e) => e.type === type && e.target === target);
  if (found) return found.id;
  const id = `rId${reg.nextId++}`;
  reg.entries.push({ id, type, target });
  return id;
}

function serializeRels(reg: RelRegistry): string {
  const body = reg.entries
    .map(
      (e) =>
        `<Relationship Id="${escapeXml(e.id)}" Type="${escapeXml(e.type)}" Target="${escapeXml(e.target)}"${
          e.targetMode ? ` TargetMode="${escapeXml(e.targetMode)}"` : ''
        }/>`
    )
    .join('');
  return `${XML_HEADER}<Relationships xmlns="${NS_REL}">${body}</Relationships>`;
}

function buildRPrXml(style: RunStyle, rawRPrXml?: string): string {
  // Parse existing rPr if available so untouched properties (e.g. rStyle, eastAsia fonts) survive
  let baseTags = '';
  if (rawRPrXml) {
    const dom = new DOMParser().parseFromString(rawRPrXml, 'application/xml');
    const root = dom.documentElement;
    if (root && root.localName === 'rPr') {
      const handled = new Set(['rFonts', 'b', 'i', 'u', 'caps', 'strike', 'color', 'sz', 'szCs', 'spacing']);
      for (const child of xmlChildren(root)) {
        if (!handled.has(child.localName)) {
          baseTags += serializeXml(child);
        }
      }
    }
  }

  const parts: string[] = [baseTags];
  if (style.fontFamily) {
    const f = escapeXml(style.fontFamily);
    parts.push(`<w:rFonts w:ascii="${f}" w:hAnsi="${f}" w:cs="${f}"/>`);
  }
  if (style.bold !== undefined) parts.push(style.bold ? '<w:b/>' : '<w:b w:val="0"/>');
  if (style.italic !== undefined) parts.push(style.italic ? '<w:i/>' : '<w:i w:val="0"/>');
  if (style.allCaps !== undefined) {
    parts.push(style.allCaps ? '<w:caps/>' : '<w:caps w:val="0"/>');
  }
  if (style.strike) parts.push('<w:strike/>');
  if (style.color) {
    parts.push(`<w:color w:val="${escapeXml(style.color.replace(/^#/, ''))}"/>`);
  }
  if (style.letterSpacingPt) {
    parts.push(`<w:spacing w:val="${ptToTwips(style.letterSpacingPt)}"/>`);
  }
  if (style.fontSizePt) {
    const hp = Math.round(style.fontSizePt * 2);
    parts.push(`<w:sz w:val="${hp}"/><w:szCs w:val="${hp}"/>`);
  }
  if (style.underline !== undefined) {
    parts.push(style.underline ? '<w:u w:val="single"/>' : '<w:u w:val="none"/>');
  }
  const inner = parts.join('');
  return inner ? `<w:rPr>${inner}</w:rPr>` : '';
}

function buildRunXml(run: InlineRun, reg: RelRegistry): string {
  if (run.kind === 'opaque' && run.rawNodeXml) {
    return run.rawNodeXml;
  }
  const rPr = buildRPrXml(run.style, run.rawRPrXml);
  if (run.kind === 'tab') {
    return `<w:r>${rPr}<w:tab/></w:r>`;
  }
  if (run.kind === 'break') {
    return `<w:r>${rPr}<w:br/></w:r>`;
  }
  const runXml = `<w:r>${rPr}<w:t xml:space="preserve">${escapeXml(run.text)}</w:t></w:r>`;
  if (run.hyperlink?.url) {
    const rId = registerHyperlink(reg, run.hyperlink.url);
    return `<w:hyperlink r:id="${escapeXml(rId)}" w:history="1">${runXml}</w:hyperlink>`;
  }
  return runXml;
}

function buildPPrXml(p: ParagraphBlock): string {
  let baseTags = '';
  if (p.rawPPrXml) {
    const dom = new DOMParser().parseFromString(p.rawPPrXml, 'application/xml');
    const root = dom.documentElement;
    if (root && root.localName === 'pPr') {
      const handled = new Set(['jc', 'spacing', 'ind', 'numPr', 'pBdr', 'shd', 'keepNext', 'keepLines', 'pageBreakBefore', 'tabs']);
      for (const child of xmlChildren(root)) {
        if (!handled.has(child.localName)) {
          baseTags += serializeXml(child);
        }
      }
    }
  }

  const s = p.style;
  const parts: string[] = [baseTags];
  if (s.keepNext) parts.push('<w:keepNext/>');
  if (s.keepLines) parts.push('<w:keepLines/>');
  if (s.pageBreakBefore) parts.push('<w:pageBreakBefore/>');

  if (s.listType === 'bullet' || s.listType === 'numbered') {
    const numId = s.listType === 'numbered' ? '2' : s.listNumId && s.listNumId !== '0' ? s.listNumId : '1';
    parts.push(`<w:numPr><w:ilvl w:val="${s.listLevel || 0}"/><w:numId w:val="${escapeXml(numId)}"/></w:numPr>`);
  }

  if (s.border?.top || s.border?.bottom) {
    const bTop = s.border.top
      ? `<w:top w:val="${escapeXml(s.border.top.style || 'single')}" w:sz="${Math.max(2, Math.round(s.border.top.sizePt * 8))}" w:space="1" w:color="${escapeXml(s.border.top.color.replace(/^#/, ''))}"/>`
      : '';
    const bBot = s.border.bottom
      ? `<w:bottom w:val="${escapeXml(s.border.bottom.style || 'single')}" w:sz="${Math.max(2, Math.round(s.border.bottom.sizePt * 8))}" w:space="2" w:color="${escapeXml(s.border.bottom.color.replace(/^#/, ''))}"/>`
      : '';
    parts.push(`<w:pBdr>${bTop}${bBot}</w:pBdr>`);
  }

  if (s.shadingColor) {
    parts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${escapeXml(s.shadingColor.replace(/^#/, ''))}"/>`);
  }

  if (s.tabStops?.length) {
    const tabsXml = s.tabStops
      .map(
        (t) =>
          `<w:tab w:val="${t.align}" w:pos="${ptToTwips(t.posPt)}"${t.leader ? ` w:leader="${escapeXml(t.leader)}"` : ''}/>`
      )
      .join('');
    parts.push(`<w:tabs>${tabsXml}</w:tabs>`);
  }

  const spAttrs: string[] = [];
  if (s.spaceBeforePt !== undefined) spAttrs.push(`w:before="${ptToTwips(s.spaceBeforePt)}"`);
  if (s.spaceAfterPt !== undefined) spAttrs.push(`w:after="${ptToTwips(s.spaceAfterPt)}"`);
  if (s.lineHeight !== undefined) {
    spAttrs.push(`w:line="${Math.round(s.lineHeight * 240)}" w:lineRule="auto"`);
  }
  if (spAttrs.length) parts.push(`<w:spacing ${spAttrs.join(' ')}/>`);

  const indAttrs: string[] = [];
  if (s.indentLeftPt !== undefined) indAttrs.push(`w:left="${ptToTwips(s.indentLeftPt)}"`);
  if (s.indentHangingPt !== undefined) indAttrs.push(`w:hanging="${ptToTwips(s.indentHangingPt)}"`);
  if (s.indentFirstLinePt !== undefined) indAttrs.push(`w:firstLine="${ptToTwips(s.indentFirstLinePt)}"`);
  if (indAttrs.length) parts.push(`<w:ind ${indAttrs.join(' ')}/>`);

  if (s.align) {
    const jcMap = { left: 'left', center: 'center', right: 'right', justify: 'both' } as const;
    parts.push(`<w:jc w:val="${jcMap[s.align]}"/>`);
  }

  const inner = parts.join('');
  return inner ? `<w:pPr>${inner}</w:pPr>` : '';
}

function buildParagraphXml(p: ParagraphBlock, reg: RelRegistry): string {
  const pPr = buildPPrXml(p);
  const runsXml = p.runs.map((r) => buildRunXml(r, reg)).join('');
  return `<w:p>${pPr}${runsXml}</w:p>`;
}

function buildBordersXml(tagName: string, borders?: TableCellBorders): string {
  if (!borders) return '';
  const sideXml = (side: 'top' | 'left' | 'bottom' | 'right', edge?: TableBorderEdge) => {
    if (!edge) return '';
    if (edge.style === 'none' || edge.sizePt <= 0) return `<w:${side} w:val="none"/>`;
    return `<w:${side} w:val="${edge.style}" w:sz="${Math.max(2, Math.round(edge.sizePt * 8))}" w:space="0" w:color="${escapeXml(
      edge.color.replace(/^#/, '')
    )}"/>`;
  };
  const inner = [
    sideXml('top', borders.top),
    sideXml('left', borders.left),
    sideXml('bottom', borders.bottom),
    sideXml('right', borders.right),
  ].join('');
  return inner ? `<w:${tagName}>${inner}</w:${tagName}>` : '';
}

function buildTableXml(tbl: TableBlock, reg: RelRegistry): string {
  let tblPrXml = tbl.rawTblPrXml || '';
  if (!tblPrXml) {
    const bordersXml = buildBordersXml('tblBorders', tbl.borders) || '<w:tblBorders><w:top w:val="none"/><w:left w:val="none"/><w:bottom w:val="none"/><w:right w:val="none"/><w:insideH w:val="none"/><w:insideV w:val="none"/></w:tblBorders>';
    tblPrXml = `<w:tblPr><w:tblW w:w="0" w:type="auto"/>${bordersXml}<w:tblLayout w:type="fixed"/></w:tblPr>`;
  }

  let tblGridXml = tbl.rawTblGridXml || '';
  if (!tblGridXml && tbl.colWidthsPt.length) {
    tblGridXml = `<w:tblGrid>${tbl.colWidthsPt.map((w) => `<w:gridCol w:w="${ptToTwips(w)}"/>`).join('')}</w:tblGrid>`;
  }

  const rowsXml = tbl.rows
    .map((row) => {
      const cellsXml = row.cells
        .map((cell) => {
          let tcPr = cell.rawTcPrXml || '';
          if (!tcPr) {
            const parts: string[] = [];
            if (cell.widthPt) parts.push(`<w:tcW w:w="${ptToTwips(cell.widthPt)}" w:type="dxa"/>`);
            if (cell.colSpan && cell.colSpan > 1) parts.push(`<w:gridSpan w:val="${cell.colSpan}"/>`);
            const bXml = buildBordersXml('tcBorders', cell.borders);
            if (bXml) parts.push(bXml);
            if (cell.backgroundColor) {
              parts.push(`<w:shd w:val="clear" w:color="auto" w:fill="${escapeXml(cell.backgroundColor.replace(/^#/, ''))}"/>`);
            }
            parts.push(
              `<w:tcMar><w:top w:w="${ptToTwips(cell.paddingTopPt ?? 3)}" w:type="dxa"/><w:left w:w="${ptToTwips(
                cell.paddingLeftPt ?? 5
              )}" w:type="dxa"/><w:bottom w:w="${ptToTwips(cell.paddingBottomPt ?? 3)}" w:type="dxa"/><w:right w:w="${ptToTwips(
                cell.paddingRightPt ?? 5
              )}" w:type="dxa"/></w:tcMar>`
            );
            if (cell.verticalAlign) parts.push(`<w:vAlign w:val="${cell.verticalAlign}"/>`);
            tcPr = `<w:tcPr>${parts.join('')}</w:tcPr>`;
          }
          const innerBlocks = cell.blocks.map((p) => buildParagraphXml(p, reg)).join('');
          return `<w:tc>${tcPr}${innerBlocks || '<w:p/>'}</w:tc>`;
        })
        .join('');
      return `<w:tr>${row.rawTrPrXml || ''}${cellsXml}</w:tr>`;
    })
    .join('');

  return `<w:tbl>${tblPrXml}${tblGridXml}${rowsXml}</w:tbl>`;
}

function buildDividerXml(div: DividerBlock): string {
  const before = ptToTwips(div.spaceBeforePt ?? 4);
  const after = ptToTwips(div.spaceAfterPt ?? 6);
  const sz = Math.max(4, Math.round((div.thicknessPt || 1) * 8));
  const val = div.lineStyle === 'dashed' ? 'dashed' : div.lineStyle === 'dotted' ? 'dotted' : 'single';
  const color = (div.color || '#CBD5E1').replace('#', '');
  const indXml =
    div.widthPct < 100
      ? (() => {
          const marginSpan = Math.max(0, Math.round(486 * ((100 - div.widthPct) / 100)));
          const leftPt = div.align === 'left' ? 0 : div.align === 'right' ? marginSpan : Math.round(marginSpan / 2);
          const rightPt = div.align === 'right' ? 0 : div.align === 'left' ? marginSpan : Math.round(marginSpan / 2);
          return `<w:ind w:left="${ptToTwips(leftPt)}" w:right="${ptToTwips(rightPt)}"/>`;
        })()
      : '';
  return `<w:p><w:pPr><w:spacing w:before="${before}" w:after="${after}" w:line="24" w:lineRule="exact"/>${indXml}<w:pBdr><w:bottom w:val="${val}" w:sz="${sz}" w:space="1" w:color="${escapeXml(
    color
  )}"/></w:pBdr></w:pPr></w:p>`;
}

function buildBlockXml(blk: BlockNode, reg: RelRegistry): string {
  if (blk.kind === 'paragraph') return buildParagraphXml(blk, reg);
  if (blk.kind === 'table') return buildTableXml(blk, reg);
  if (blk.kind === 'divider') return buildDividerXml(blk);
  if (blk.kind === 'pageBreak') return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
  if (blk.kind === 'opaque') return blk.rawXml;
  return '';
}

function buildSectPrXml(doc: ResumeDocument, headerRelId?: string, footerRelId?: string): string {
  const pgW = ptToTwips(doc.page.widthPt);
  const pgH = ptToTwips(doc.page.heightPt);
  const mTop = ptToTwips(doc.page.marginTopPt);
  const mRight = ptToTwips(doc.page.marginRightPt);
  const mBottom = ptToTwips(doc.page.marginBottomPt);
  const mLeft = ptToTwips(doc.page.marginLeftPt);
  const hdr = ptToTwips(doc.page.headerPt);
  const ftr = ptToTwips(doc.page.footerPt);

  let preservedTags = '';
  if (doc.docxMeta?.sectPrXml) {
    const dom = new DOMParser().parseFromString(doc.docxMeta.sectPrXml, 'application/xml');
    const root = dom.documentElement;
    const handled = new Set(['pgSz', 'pgMar', 'headerReference', 'footerReference']);
    for (const c of xmlChildren(root)) {
      if (!handled.has(c.localName)) preservedTags += serializeXml(c);
    }
    if (!headerRelId) {
      for (const c of xmlChildren(root)) {
        if (c.localName === 'headerReference') preservedTags += serializeXml(c);
      }
    }
    if (!footerRelId) {
      for (const c of xmlChildren(root)) {
        if (c.localName === 'footerReference') preservedTags += serializeXml(c);
      }
    }
  }

  const hdrRef = headerRelId ? `<w:headerReference w:type="default" r:id="${escapeXml(headerRelId)}"/>` : '';
  const ftrRef = footerRelId ? `<w:footerReference w:type="default" r:id="${escapeXml(footerRelId)}"/>` : '';

  return `<w:sectPr>${hdrRef}${ftrRef}<w:pgSz w:w="${pgW}" w:h="${pgH}"/><w:pgMar w:top="${mTop}" w:right="${mRight}" w:bottom="${mBottom}" w:left="${mLeft}" w:header="${hdr}" w:footer="${ftr}" w:gutter="0"/>${preservedTags}</w:sectPr>`;
}

function buildHeaderFooterPartXml(blocks: ParagraphBlock[], reg: RelRegistry, rootTag: 'hdr' | 'ftr', includePageNum = false): string {
  const ns = `xmlns:w="${NS_W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;
  let body = blocks.map((p) => buildParagraphXml(p, reg)).join('');
  if (includePageNum) {
    body += `<w:p><w:pPr><w:jc w:val="right"/></w:pPr><w:r><w:rPr><w:color w:val="6B7280"/><w:sz w:val="17"/></w:rPr><w:t xml:space="preserve">Page </w:t></w:r><w:fldSimple w:instr=" PAGE "/><w:r><w:rPr><w:color w:val="6B7280"/><w:sz w:val="17"/></w:rPr><w:t xml:space="preserve"> of </w:t></w:r><w:fldSimple w:instr=" NUMPAGES "/></w:p>`;
  }
  return `${XML_HEADER}<w:${rootTag} ${ns}>${body || '<w:p/>'}</w:${rootTag}>`;
}

export async function exportDocxBytes(doc: ResumeDocument): Promise<Uint8Array> {
  const zip = new JSZip();
  const nsAttrs = `xmlns:w="${NS_W}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"`;
  const hasExistingPackage = Boolean(doc.docxMeta && Object.keys(doc.docxMeta.zipEntries).length > 0);
  const relReg = createRelRegistry(doc.docxMeta?.relsXml);

  let headerRelId: string | undefined;
  let footerRelId: string | undefined;
  const headerPath = doc.header.partPath || 'word/header1.xml';
  const footerPath = doc.footer.partPath || 'word/footer1.xml';

  if (doc.header.enabled) {
    headerRelId = ensureRelEntry(
      relReg,
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header',
      headerPath.replace(/^word\//, '')
    );
  }
  if (doc.footer.enabled || doc.footer.showPageNumbers) {
    footerRelId = ensureRelEntry(
      relReg,
      'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer',
      footerPath.replace(/^word\//, '')
    );
  }

  // Serialize visible sections
  const bodyChunks: string[] = [];
  for (const sec of doc.sections) {
    if (!sec.visible) continue;
    if (sec.headingBlock) bodyChunks.push(buildParagraphXml(sec.headingBlock, relReg));
    for (const blk of sec.blocks) {
      bodyChunks.push(buildBlockXml(blk, relReg));
    }
  }

  const sectPrXml = buildSectPrXml(doc, headerRelId, footerRelId);
  const documentXml = `${XML_HEADER}<w:document ${nsAttrs}><w:body>${bodyChunks.join('')}${sectPrXml}</w:body></w:document>`;

  if (hasExistingPackage && doc.docxMeta) {
    for (const [path, bytes] of Object.entries(doc.docxMeta.zipEntries)) {
      if (
        path === 'word/document.xml' ||
        path === 'word/_rels/document.xml.rels' ||
        (doc.header.enabled && path === headerPath) ||
        ((doc.footer.enabled || doc.footer.showPageNumbers) && path === footerPath)
      ) {
        continue;
      }
      zip.file(path, bytes);
    }

    // Ensure [Content_Types].xml includes header/footer overrides if newly added
    const ctBytes = doc.docxMeta.zipEntries['[Content_Types].xml'];
    if (ctBytes && (doc.header.enabled || doc.footer.enabled || doc.footer.showPageNumbers)) {
      let ctStr = new TextDecoder().decode(ctBytes);
      if (doc.header.enabled && !ctStr.includes(`/${headerPath}`)) {
        ctStr = ctStr.replace(
          '</Types>',
          `<Override PartName="/${headerPath}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>`
        );
      }
      if ((doc.footer.enabled || doc.footer.showPageNumbers) && !ctStr.includes(`/${footerPath}`)) {
        ctStr = ctStr.replace(
          '</Types>',
          `<Override PartName="/${footerPath}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>`
        );
      }
      zip.file('[Content_Types].xml', ctStr);
    }
  } else {
    ensureRelEntry(relReg, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles', 'styles.xml');
    ensureRelEntry(relReg, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering', 'numbering.xml');

    const hdrOverride = doc.header.enabled
      ? `<Override PartName="/${headerPath}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`
      : '';
    const ftrOverride =
      doc.footer.enabled || doc.footer.showPageNumbers
        ? `<Override PartName="/${footerPath}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>`
        : '';

    zip.file(
      '[Content_Types].xml',
      `${XML_HEADER}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>${hdrOverride}${ftrOverride}</Types>`
    );

    zip.file(
      '_rels/.rels',
      `${XML_HEADER}<Relationships xmlns="${NS_REL}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    );

    const defFont = escapeXml(doc.defaults.fontFamily || 'Calibri');
    const defSz = Math.round((doc.defaults.fontSizePt || 10.5) * 2);
    const defLine = Math.round((doc.defaults.lineHeight || 1.15) * 240);
    const defAfter = ptToTwips(doc.defaults.spaceAfterPt ?? 3);

    zip.file(
      'word/styles.xml',
      `${XML_HEADER}<w:styles xmlns:w="${NS_W}"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="${defFont}" w:hAnsi="${defFont}" w:cs="${defFont}"/><w:sz w:val="${defSz}"/><w:szCs w:val="${defSz}"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="${defAfter}" w:line="${defLine}" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/></w:style></w:styles>`
    );

    zip.file(
      'word/numbering.xml',
      `${XML_HEADER}<w:numbering xmlns:w="${NS_W}"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="360" w:hanging="220"/></w:pPr></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/><w:pPr><w:ind w:left="360" w:hanging="260"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num><w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num></w:numbering>`
    );
  }

  zip.file('word/document.xml', documentXml);
  zip.file('word/_rels/document.xml.rels', serializeRels(relReg));

  if (doc.header.enabled) {
    const hRels = createRelRegistry();
    zip.file(headerPath, buildHeaderFooterPartXml(doc.header.blocks, hRels, 'hdr', false));
  }
  if (doc.footer.enabled || doc.footer.showPageNumbers) {
    const fRels = createRelRegistry();
    zip.file(
      footerPath,
      buildHeaderFooterPartXml(doc.footer.blocks, fRels, 'ftr', Boolean(doc.footer.showPageNumbers))
    );
  }

  return zip.generateAsync({
    type: 'uint8array',
    mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    compression: 'DEFLATE',
  });
}

export async function downloadDocxFile(doc: ResumeDocument): Promise<void> {
  const bytes = await exportDocxBytes(doc);
  const blob = new Blob([bytes as BlobPart], {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = `${(doc.fileName || 'Resume').trim()}.docx`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 2500);
}
