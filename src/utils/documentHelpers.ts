import {
  BlockNode,
  DividerBlock,
  DocumentDefaults,
  HyperlinkSummaryItem,
  InlineRun,
  ParagraphBlock,
  ResumeDocument,
  ResumeSection,
  RunStyle,
  TableBlock,
} from '../types/document';
import { createId } from './id';

export const ptToPx = (pt: number): number => (pt * 96) / 72;
export const pxToPt = (px: number): number => (px * 72) / 96;
export const twipsToPt = (twips: number): number => twips / 20;
export const ptToTwips = (pt: number): number => Math.round(pt * 20);

export function normalizeHexColor(val?: string | null): string | undefined {
  if (!val) return undefined;
  const cleaned = val.trim().replace(/^#/, '');
  if (!cleaned || cleaned.toLowerCase() === 'auto') return undefined;
  if (/^[0-9a-fA-F]{6}$/.test(cleaned)) return `#${cleaned.toUpperCase()}`;
  if (/^[0-9a-fA-F]{3}$/.test(cleaned)) {
    const [r, g, b] = cleaned.split('');
    return `#${r}${r}${g}${g}${b}${b}`.toUpperCase();
  }
  return undefined;
}

export function paragraphPlainText(p: ParagraphBlock): string {
  return p.runs
    .map((r) => {
      if (r.kind === 'tab') return '\t';
      if (r.kind === 'break') return '\n';
      return r.text;
    })
    .join('');
}

export function mergeAdjacentRuns(runs: InlineRun[]): InlineRun[] {
  const result: InlineRun[] = [];
  for (const run of runs) {
    const prev = result[result.length - 1];
    if (
      prev &&
      prev.kind === 'text' &&
      run.kind === 'text' &&
      !prev.rawNodeXml &&
      !run.rawNodeXml &&
      JSON.stringify(prev.style) === JSON.stringify(run.style) &&
      JSON.stringify(prev.hyperlink ?? null) === JSON.stringify(run.hyperlink ?? null)
    ) {
      prev.text += run.text;
    } else {
      result.push({ ...run, style: { ...run.style } });
    }
  }
  return result;
}

export function cloneRun(r: InlineRun, newId = false): InlineRun {
  return {
    ...r,
    id: newId ? createId('run') : r.id,
    style: { ...r.style },
    hyperlink: r.hyperlink ? { ...r.hyperlink } : undefined,
  };
}

export function cloneParagraph(p: ParagraphBlock, newIds = false): ParagraphBlock {
  return {
    ...p,
    id: newIds ? createId('p') : p.id,
    style: {
      ...p.style,
      border: p.style.border ? { ...p.style.border } : undefined,
      tabStops: p.style.tabStops ? p.style.tabStops.map((t) => ({ ...t })) : undefined,
    },
    runs: p.runs.map((r) => cloneRun(r, newIds)),
  };
}

export function cloneBlock(b: BlockNode, newIds = false): BlockNode {
  if (b.kind === 'paragraph') return cloneParagraph(b, newIds);
  if (b.kind === 'divider') return { ...b, id: newIds ? createId('div') : b.id };
  if (b.kind === 'pageBreak') return { id: newIds ? createId('pb') : b.id, kind: 'pageBreak' };
  if (b.kind === 'opaque') return { ...b, id: newIds ? createId('op') : b.id };
  const tbl: TableBlock = {
    ...b,
    id: newIds ? createId('tbl') : b.id,
    colWidthsPt: [...b.colWidthsPt],
    borders: b.borders ? { ...b.borders } : undefined,
    rows: b.rows.map((row) => ({
      ...row,
      id: newIds ? createId('tr') : row.id,
      cells: row.cells.map((cell) => ({
        ...cell,
        id: newIds ? createId('tc') : cell.id,
        borders: cell.borders ? { ...cell.borders } : undefined,
        blocks: cell.blocks.map((p) => cloneParagraph(p, newIds)),
      })),
    })),
  };
  return tbl;
}

export function cloneSection(sec: ResumeSection, newIds = false): ResumeSection {
  return {
    ...sec,
    id: newIds ? createId('sec') : sec.id,
    headingBlock: sec.headingBlock ? cloneParagraph(sec.headingBlock, newIds) : undefined,
    blocks: sec.blocks.map((b) => cloneBlock(b, newIds)),
  };
}

export function cloneDocument(doc: ResumeDocument): ResumeDocument {
  return {
    ...doc,
    page: { ...doc.page },
    defaults: { ...doc.defaults },
    header: {
      ...doc.header,
      blocks: doc.header.blocks.map((b) => cloneParagraph(b, false)),
    },
    footer: {
      ...doc.footer,
      blocks: doc.footer.blocks.map((b) => cloneParagraph(b, false)),
    },
    sections: doc.sections.map((s) => cloneSection(s, false)),
    warnings: doc.warnings.map((w) => ({ ...w })),
    // Note: docxMeta binary entries are immutable Uint8Arrays; shallow copy reference is safe & fast
    docxMeta: doc.docxMeta ? { ...doc.docxMeta } : undefined,
  };
}

export function categorizeUrl(url: string): HyperlinkSummaryItem['category'] {
  const lower = url.toLowerCase();
  if (lower.startsWith('mailto:')) return 'email';
  if (lower.startsWith('tel:')) return 'phone';
  if (lower.includes('linkedin.com')) return 'linkedin';
  if (lower.includes('github.com')) return 'github';
  if (/^https?:\/\//i.test(lower)) return 'portfolio';
  return 'other';
}

export function formatHyperlinkHref(url: string): string {
  const trimmed = url.trim();
  if (!trimmed) return '#';
  if (/^(https?:|mailto:|tel:)/i.test(trimmed)) return trimmed;
  if (/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(trimmed)) return `mailto:${trimmed}`;
  if (/^\+?[\d\s().-]{7,}$/.test(trimmed)) return `tel:${trimmed.replace(/[^\d+]/g, '')}`;
  return `https://${trimmed}`;
}

export function collectAllHyperlinks(doc: ResumeDocument): HyperlinkSummaryItem[] {
  const links: HyperlinkSummaryItem[] = [];

  const scanParagraph = (p: ParagraphBlock, section: ResumeSection) => {
    for (const run of p.runs) {
      if (run.hyperlink?.url) {
        links.push({
          blockId: p.id,
          runId: run.id,
          sectionId: section.id,
          sectionTitle: section.title,
          text: run.text || run.hyperlink.url,
          url: run.hyperlink.url,
          category: categorizeUrl(run.hyperlink.url),
        });
      }
    }
  };

  for (const sec of doc.sections) {
    if (sec.headingBlock) scanParagraph(sec.headingBlock, sec);
    for (const blk of sec.blocks) {
      if (blk.kind === 'paragraph') {
        scanParagraph(blk, sec);
      } else if (blk.kind === 'table') {
        for (const row of blk.rows) {
          for (const cell of row.cells) {
            for (const p of cell.blocks) {
              scanParagraph(p, sec);
            }
          }
        }
      }
    }
  }
  return links;
}

export function findParagraphById(
  doc: ResumeDocument,
  blockId: string
): { paragraph: ParagraphBlock; section?: ResumeSection; location: 'section' | 'heading' | 'table' | 'header' | 'footer' } | null {
  for (const p of doc.header.blocks) {
    if (p.id === blockId) return { paragraph: p, location: 'header' };
  }
  for (const p of doc.footer.blocks) {
    if (p.id === blockId) return { paragraph: p, location: 'footer' };
  }
  for (const sec of doc.sections) {
    if (sec.headingBlock && sec.headingBlock.id === blockId) {
      return { paragraph: sec.headingBlock, section: sec, location: 'heading' };
    }
    for (const blk of sec.blocks) {
      if (blk.kind === 'paragraph' && blk.id === blockId) {
        return { paragraph: blk, section: sec, location: 'section' };
      }
      if (blk.kind === 'table') {
        for (const row of blk.rows) {
          for (const cell of row.cells) {
            for (const p of cell.blocks) {
              if (p.id === blockId) return { paragraph: p, section: sec, location: 'table' };
            }
          }
        }
      }
    }
  }
  return null;
}

export function createParagraphBlock(
  text: string,
  style: Partial<ParagraphBlock['style']> = {},
  runStyle: RunStyle = {},
  role: ParagraphBlock['role'] = 'body'
): ParagraphBlock {
  return {
    id: createId('p'),
    kind: 'paragraph',
    role,
    style: {
      align: 'left',
      spaceBeforePt: 0,
      spaceAfterPt: 4,
      lineHeight: 1.2,
      ...style,
    },
    runs: [
      {
        id: createId('run'),
        kind: 'text',
        text,
        style: { ...runStyle },
      },
    ],
  };
}

/** Recomputes sequential listIndex values for numbered lists across all blocks */
export function computeNumberedListIndices(doc: ResumeDocument): void {
  const counters = new Map<string, number>();
  const processBlocks = (blocks: BlockNode[]) => {
    for (const blk of blocks) {
      if (blk.kind === 'paragraph') {
        if (blk.style.listType === 'numbered') {
          const key = `${blk.style.listNumId || 'default'}_${blk.style.listLevel || 0}`;
          const next = (counters.get(key) || 0) + 1;
          counters.set(key, next);
          blk.style.listIndex = next;
        } else if (blk.style.listType === 'none' || !blk.style.listType) {
          // Reset default counter on non-list headings/paragraphs
          if (blk.role === 'heading') counters.clear();
        }
      } else if (blk.kind === 'table') {
        for (const row of blk.rows) {
          for (const cell of row.cells) {
            processBlocks(cell.blocks);
          }
        }
      }
    }
  };
  for (const sec of doc.sections) {
    if (!sec.visible) continue;
    if (sec.headingBlock) counters.clear();
    processBlocks(sec.blocks);
  }
}

export function createDividerBlock(overrides: Partial<Omit<DividerBlock, 'id' | 'kind'>> = {}): DividerBlock {
  return {
    id: createId('div'),
    kind: 'divider',
    color: overrides.color || '#CBD5E1',
    thicknessPt: overrides.thicknessPt ?? 1,
    lineStyle: overrides.lineStyle || 'solid',
    widthPct: overrides.widthPct ?? 100,
    align: overrides.align || 'center',
    spaceBeforePt: overrides.spaceBeforePt ?? 4,
    spaceAfterPt: overrides.spaceAfterPt ?? 6,
  };
}

export function createDefaultSectionBlocks(title: string, defaults: DocumentDefaults): ResumeSection {
  const lower = title.toLowerCase();
  const accent = defaults.accentColor || '#1E3A5F';
  const headingBlock = createParagraphBlock(
    title,
    {
      spaceBeforePt: 10,
      spaceAfterPt: 4,
      keepNext: true,
      border: { bottom: { color: accent, sizePt: 1, style: 'single' } },
    },
    {
      bold: true,
      allCaps: true,
      fontSizePt: Math.max(10.5, defaults.fontSizePt + 1),
      color: accent,
      fontFamily: defaults.fontFamily,
    },
    'heading'
  );

  const blocks: BlockNode[] = [];
  if (lower.includes('summary') || lower.includes('profile')) {
    blocks.push(
      createParagraphBlock(
        'Results-driven professional with a proven track record of delivering high-impact outcomes across cross-functional teams.',
        { spaceAfterPt: 4 },
        { fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt, color: defaults.color }
      )
    );
  } else if (lower.includes('experience') || lower.includes('training')) {
    blocks.push(
      {
        id: createId('p'),
        kind: 'paragraph',
        role: 'role',
        style: {
          spaceBeforePt: 4,
          spaceAfterPt: 1,
          keepNext: true,
          tabStops: [{ posPt: 486, align: 'right' }],
        },
        runs: [
          {
            id: createId('run'),
            kind: 'text',
            text: 'Role Title — Organization Name',
            style: { bold: true, fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt },
          },
          { id: createId('run'), kind: 'tab', text: '\t', style: {} },
          {
            id: createId('run'),
            kind: 'text',
            text: 'Jan 2023 – Present',
            style: { italic: true, color: '#555555', fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt },
          },
        ],
      },
      createParagraphBlock(
        'Key accomplishment or measurable impact delivered in this role.',
        { listType: 'bullet', indentLeftPt: 18, indentHangingPt: 11, spaceAfterPt: 2 },
        { fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt, color: defaults.color },
        'bullet'
      )
    );
  } else if (lower.includes('skill') || lower.includes('language')) {
    blocks.push({
      id: createId('p'),
      kind: 'paragraph',
      role: 'skill',
      style: { spaceAfterPt: 3 },
      runs: [
        {
          id: createId('run'),
          kind: 'text',
          text: lower.includes('language') ? 'Languages: ' : 'Core Skills: ',
          style: { bold: true, fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt },
        },
        {
          id: createId('run'),
          kind: 'text',
          text: lower.includes('language') ? 'English (Native), Spanish (Professional)' : 'Skill 1, Skill 2, Skill 3',
          style: { fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt, color: defaults.color },
        },
      ],
    });
  } else if (lower.includes('education')) {
    blocks.push({
      id: createId('p'),
      kind: 'paragraph',
      role: 'role',
      style: { spaceBeforePt: 3, spaceAfterPt: 2, tabStops: [{ posPt: 486, align: 'right' }] },
      runs: [
        {
          id: createId('run'),
          kind: 'text',
          text: 'Degree & Major — University Name',
          style: { bold: true, fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt },
        },
        { id: createId('run'), kind: 'tab', text: '\t', style: {} },
        {
          id: createId('run'),
          kind: 'text',
          text: '2019 – 2023',
          style: { italic: true, color: '#555555', fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt },
        },
      ],
    });
  } else if (lower.includes('project')) {
    blocks.push(
      {
        id: createId('p'),
        kind: 'paragraph',
        role: 'role',
        style: { spaceBeforePt: 3, spaceAfterPt: 1, tabStops: [{ posPt: 486, align: 'right' }] },
        runs: [
          {
            id: createId('run'),
            kind: 'text',
            text: 'Project Name',
            style: { bold: true, fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt },
          },
          { id: createId('run'), kind: 'tab', text: '\t', style: {} },
          {
            id: createId('run'),
            kind: 'text',
            text: 'github.com/username/project',
            style: { color: '#1155CC', underline: true, fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt },
            hyperlink: { url: 'https://github.com/username/project' },
          },
        ],
      },
      createParagraphBlock(
        'Concise summary of architecture, technologies used, and measurable results.',
        { listType: 'bullet', indentLeftPt: 18, indentHangingPt: 11, spaceAfterPt: 2 },
        { fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt, color: defaults.color },
        'bullet'
      )
    );
  } else {
    blocks.push(
      createParagraphBlock(
        `${title} entry — click to edit details.`,
        { listType: 'bullet', indentLeftPt: 18, indentHangingPt: 11, spaceAfterPt: 2 },
        { fontFamily: defaults.fontFamily, fontSizePt: defaults.fontSizePt, color: defaults.color },
        'bullet'
      )
    );
  }

  blocks.push(
    createDividerBlock({
      color: defaults.accentColor ? '#CBD5E1' : '#D1D5DB',
      thicknessPt: 1,
      lineStyle: 'solid',
      widthPct: 100,
      spaceBeforePt: 4,
      spaceAfterPt: 6,
    })
  );

  return {
    id: createId('sec'),
    title,
    visible: true,
    headingBlock,
    blocks,
  };
}
