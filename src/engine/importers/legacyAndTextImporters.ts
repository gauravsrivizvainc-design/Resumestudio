import {
  ImportWarning,
  PAPER_PRESETS,
  ParagraphBlock,
  ResumeDocument,
  ResumeSection,
} from '../../types/document';
import { computeNumberedListIndices, createParagraphBlock, normalizeHexColor } from '../../utils/documentHelpers';
import { createId } from '../../utils/id';
import { isLikelyHeadingText } from '../docx/ooxmlUtils';

const DATE_SUFFIX_REGEX =
  /\b(?:(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?,?\s*)?(?:\d{1,2}[/.](?:19|20)\d\d|(?:19|20)\d\d|present|current|now)(?:\s*(?:-|–|—|to)\s*(?:(?:jan|feb|mar|apr|may|jun|jul|aug|sep|sept|oct|nov|dec)[a-z]*\.?,?\s*)?(?:\d{1,2}[/.](?:19|20)\d\d|(?:19|20)\d\d|present|current|now))?\s*$/i;

function makeRunsWithAutoLinks(text: string, fontFamily: string, fontSizePt: number, color: string) {
  const tokenRegex = /(https?:\/\/[^\s|,;]+|www\.[^\s|,;]+|[\w.+-]+@[\w-]+\.[\w.-]+)/gi;
  const runs: ParagraphBlock['runs'] = [];
  let lastIndex = 0;
  let match: RegExpExecArray | null;

  while ((match = tokenRegex.exec(text)) !== null) {
    if (match.index > lastIndex) {
      runs.push({
        id: createId('run'),
        kind: 'text',
        text: text.slice(lastIndex, match.index),
        style: { fontFamily, fontSizePt, color },
      });
    }
    const token = match[0];
    const url = token.includes('@') && !token.startsWith('http')
      ? `mailto:${token}`
      : token.startsWith('http')
        ? token
        : `https://${token}`;
    runs.push({
      id: createId('run'),
      kind: 'text',
      text: token,
      style: { fontFamily, fontSizePt, color: '#1155CC', underline: true },
      hyperlink: { url },
    });
    lastIndex = tokenRegex.lastIndex;
  }

  if (lastIndex < text.length) {
    runs.push({
      id: createId('run'),
      kind: 'text',
      text: text.slice(lastIndex),
      style: { fontFamily, fontSizePt, color },
    });
  }
  return runs.length ? runs : [{ id: createId('run'), kind: 'text' as const, text, style: { fontFamily, fontSizePt, color } }];
}

export function importPlainTextResume(
  rawText: string,
  fileName = 'Imported_Resume',
  sourceFormat: ResumeDocument['sourceFormat'] = 'txt',
  warnings: ImportWarning[] = []
): ResumeDocument {
  const fontFamily = 'Calibri';
  const fontSizePt = 10.5;
  const accentColor = '#1E3A5F';
  const bodyColor = '#1F2937';

  const lines = rawText
    .replace(/\r/g, '')
    .replace(/[\uf0b7\uf0a7\uf076\uf0d8]/g, '•')
    .split('\n')
    .map((l) => l.replace(/\u00a0/g, ' ').trimEnd())
    .filter((l) => l.trim().length > 0);

  const sections: ResumeSection[] = [
    { id: createId('sec'), title: 'Header & Contact', isHeaderGroup: true, visible: true, blocks: [] },
  ];

  let seenHeading = false;
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i].trim();
    const isBullet = /^[•·▪●◦‣*]\s+|^[-–—]\s+/.test(line);
    const isNumbered = /^\d{1,2}[.)]\s+/.test(line);

    if (!isBullet && !isNumbered && i > 0 && isLikelyHeadingText(line)) {
      seenHeading = true;
      const cleanTitle = line.replace(/^#+\s*/, '').replace(/[:：]+$/, '').trim();
      const headingBlock = createParagraphBlock(
        cleanTitle,
        { spaceBeforePt: 10, spaceAfterPt: 4, keepNext: true, border: { bottom: { color: accentColor, sizePt: 1, style: 'single' } } },
        { bold: true, allCaps: true, fontSizePt: 11.5, color: accentColor, fontFamily },
        'heading'
      );
      sections.push({
        id: createId('sec'),
        title: cleanTitle,
        visible: true,
        headingBlock,
        blocks: [],
      });
      continue;
    }

    if (!seenHeading) {
      if (sections[0].blocks.length === 0) {
        sections[0].blocks.push(
          createParagraphBlock(
            line,
            { align: 'center', spaceAfterPt: 2 },
            { bold: true, allCaps: true, fontSizePt: 20, color: accentColor, fontFamily },
            'name'
          )
        );
      } else if (/@|https?:|www\.|linkedin|github|\+?\d[\d\s().-]{6,}/i.test(line) || line.includes('|')) {
        sections[0].blocks.push({
          id: createId('p'),
          kind: 'paragraph',
          role: 'contact',
          style: { align: 'center', spaceAfterPt: 4 },
          runs: makeRunsWithAutoLinks(line, fontFamily, 9.5, '#374151'),
        });
      } else {
        sections[0].blocks.push(
          createParagraphBlock(
            line,
            { align: 'center', spaceAfterPt: 2 },
            { italic: sections[0].blocks.length === 1, fontSizePt: 11, color: '#4B5563', fontFamily },
            sections[0].blocks.length === 1 ? 'title' : 'body'
          )
        );
      }
      continue;
    }

    if (isBullet) {
      const clean = line.replace(/^[•·▪●◦‣*]\s+|^[-–—]\s+/, '');
      sections[sections.length - 1].blocks.push({
        id: createId('p'),
        kind: 'paragraph',
        role: 'bullet',
        style: { listType: 'bullet', indentLeftPt: 18, indentHangingPt: 11, spaceAfterPt: 2, lineHeight: 1.18 },
        runs: makeRunsWithAutoLinks(clean, fontFamily, fontSizePt, bodyColor),
      });
      continue;
    }

    if (isNumbered) {
      const clean = line.replace(/^\d{1,2}[.)]\s+/, '');
      sections[sections.length - 1].blocks.push({
        id: createId('p'),
        kind: 'paragraph',
        role: 'bullet',
        style: { listType: 'numbered', indentLeftPt: 20, indentHangingPt: 14, spaceAfterPt: 2, lineHeight: 1.18 },
        runs: makeRunsWithAutoLinks(clean, fontFamily, fontSizePt, bodyColor),
      });
      continue;
    }

    // Check right-aligned date tab
    const tabParts = line.split('\t');
    const dateMatch = tabParts.length === 1 && line.length <= 130 ? line.match(DATE_SUFFIX_REGEX) : null;
    if (tabParts.length > 1 || (dateMatch && (dateMatch.index ?? 0) > 3)) {
      const leftPart = tabParts.length > 1 ? tabParts[0].trim() : line.slice(0, dateMatch!.index).replace(/[\s|,–—-]+$/, '');
      const rightPart = tabParts.length > 1 ? tabParts.slice(1).join(' ').trim() : dateMatch![0].trim();
      sections[sections.length - 1].blocks.push({
        id: createId('p'),
        kind: 'paragraph',
        role: 'role',
        style: { spaceBeforePt: 4, spaceAfterPt: 1, keepNext: true, tabStops: [{ posPt: 512, align: 'right' }] },
        runs: [
          { id: createId('run'), kind: 'text', text: leftPart, style: { bold: true, fontFamily, fontSizePt } },
          { id: createId('run'), kind: 'tab', text: '\t', style: {} },
          { id: createId('run'), kind: 'text', text: rightPart, style: { italic: true, color: '#4B5563', fontFamily, fontSizePt } },
        ],
      });
      continue;
    }

    // Check Label: value pattern (e.g. Skills)
    const colonIdx = line.indexOf(':');
    if (colonIdx > 1 && colonIdx < 36 && !/^https?:/i.test(line)) {
      sections[sections.length - 1].blocks.push({
        id: createId('p'),
        kind: 'paragraph',
        role: 'skill',
        style: { spaceAfterPt: 3, lineHeight: 1.18 },
        runs: [
          { id: createId('run'), kind: 'text', text: line.slice(0, colonIdx + 1), style: { bold: true, fontFamily, fontSizePt } },
          ...makeRunsWithAutoLinks(line.slice(colonIdx + 1), fontFamily, fontSizePt, bodyColor),
        ],
      });
      continue;
    }

    sections[sections.length - 1].blocks.push({
      id: createId('p'),
      kind: 'paragraph',
      role: 'body',
      style: { spaceAfterPt: 3, lineHeight: 1.2 },
      runs: makeRunsWithAutoLinks(line, fontFamily, fontSizePt, bodyColor),
    });
  }

  if (sections[0].blocks.length === 0 && sections.length > 1) {
    sections.shift();
  }

  const doc: ResumeDocument = {
    id: createId('doc'),
    fileName,
    sourceFormat,
    lastModified: Date.now(),
    page: {
      preset: 'Letter',
      widthPt: PAPER_PRESETS.Letter.widthPt,
      heightPt: PAPER_PRESETS.Letter.heightPt,
      marginTopPt: 48,
      marginRightPt: 50,
      marginBottomPt: 48,
      marginLeftPt: 50,
      headerPt: 22,
      footerPt: 22,
    },
    defaults: { fontFamily, fontSizePt, color: bodyColor, lineHeight: 1.2, spaceAfterPt: 3, accentColor },
    header: { enabled: false, blocks: [], showPageNumbers: false, pageNumberPosition: 'right' },
    footer: { enabled: false, blocks: [], showPageNumbers: false, pageNumberPosition: 'right' },
    sections,
    warnings,
  };
  computeNumberedListIndices(doc);
  return doc;
}

/** Extracts readable text runs from legacy binary Word .doc (Word 97-2003 OLE CFB) */
export async function importLegacyDocFile(file: File): Promise<ResumeDocument> {
  const buf = new Uint8Array(await file.arrayBuffer());
  // Extract UTF-16LE sequences common in WordDocument stream + ASCII runs fallback
  const chunks: string[] = [];
  let cur = '';
  for (let i = 0; i + 1 < buf.length; i += 2) {
    const code = buf[i] | (buf[i + 1] << 8);
    if (
      (code >= 0x20 && code <= 0x7e) ||
      code === 0x0d ||
      code === 0x0a ||
      code === 0x09 ||
      code === 0x2022 ||
      code === 0x2013 ||
      code === 0x2014
    ) {
      cur += code === 0x0d ? '\n' : String.fromCharCode(code);
    } else {
      if (cur.trim().length >= 8 && /[a-zA-Z]{3}/.test(cur)) {
        chunks.push(cur);
      }
      cur = '';
    }
  }
  if (cur.trim().length >= 8) chunks.push(cur);

  // Also scan single-byte ASCII printable blocks if UTF-16LE yield is sparse
  let text = chunks.join('\n');
  if (text.replace(/\s/g, '').length < 80) {
    const asciiRuns: string[] = [];
    let a = '';
    for (let i = 0; i < buf.length; i++) {
      const b = buf[i];
      if ((b >= 0x20 && b <= 0x7e) || b === 0x0d || b === 0x0a || b === 0x09) {
        a += b === 0x0d ? '\n' : String.fromCharCode(b);
      } else {
        if (a.trim().length >= 12 && /[a-zA-Z]{3}/.test(a)) asciiRuns.push(a);
        a = '';
      }
    }
    text = asciiRuns.join('\n');
  }

  // Filter out common Word metadata noise lines
  const filteredLines = text
    .split('\n')
    .map((l) => l.trim())
    .filter(
      (l) =>
        l.length > 0 &&
        !/^(Microsoft Word|Normal\.dot|Root Entry|WordDocument|1Table|0Table|SummaryInformation|CompObj|Times New Roman|Calibri|Cambria|Arial)$/i.test(
          l
        )
    );

  const warnings: ImportWarning[] = [
    {
      id: createId('warn'),
      severity: 'warning',
      title: 'Legacy Binary .doc Format Limitation',
      detail:
        'Legacy Word 97–2003 (.doc) files use a proprietary binary format that does not preserve full XML styling in the browser. Text and structure were recovered; for 100% layout preservation, save as .docx in Word first.',
    },
  ];

  return importPlainTextResume(
    filteredLines.join('\n'),
    file.name.replace(/\.doc$/i, ''),
    'doc',
    warnings
  );
}

/** Parses HTML resumes preserving inline formatting (b, i, u, a, color, headings, lists) */
export function importHtmlResume(html: string, fileName = 'HTML_Resume'): ResumeDocument {
  const dom = new DOMParser().parseFromString(html, 'text/html');
  const sections: ResumeSection[] = [
    { id: createId('sec'), title: 'Header & Contact', isHeaderGroup: true, visible: true, blocks: [] },
  ];

  const extractRuns = (node: Node, inherited: ParagraphBlock['runs'][0]['style'] = {}, linkUrl?: string): ParagraphBlock['runs'] => {
    const runs: ParagraphBlock['runs'] = [];
    if (node.nodeType === Node.TEXT_NODE) {
      const t = (node.textContent || '').replace(/\s+/g, ' ');
      if (t) runs.push({ id: createId('run'), kind: 'text', text: t, style: { ...inherited }, hyperlink: linkUrl ? { url: linkUrl } : undefined });
      return runs;
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return runs;
    const el = node as HTMLElement;
    const tag = el.tagName.toLowerCase();
    const nextStyle = { ...inherited };
    if (tag === 'b' || tag === 'strong') nextStyle.bold = true;
    if (tag === 'i' || tag === 'em') nextStyle.italic = true;
    if (tag === 'u') nextStyle.underline = true;
    if (el.style?.color) {
      const hex = normalizeHexColor(el.style.color);
      if (hex) nextStyle.color = hex;
    }
    const href = tag === 'a' ? el.getAttribute('href') || undefined : linkUrl;
    if (href) {
      nextStyle.color = nextStyle.color || '#1155CC';
      nextStyle.underline = true;
    }
    if (tag === 'br') {
      runs.push({ id: createId('run'), kind: 'break', text: '\n', style: {} });
      return runs;
    }
    for (let i = 0; i < el.childNodes.length; i++) {
      runs.push(...extractRuns(el.childNodes[i], nextStyle, href));
    }
    return runs;
  };

  const blocksEls = dom.body.querySelectorAll('h1, h2, h3, h4, p, li, div');
  const visited = new Set<Element>();
  blocksEls.forEach((el) => {
    // Skip container divs that wrap other block elements
    if (el.tagName.toLowerCase() === 'div' && el.querySelector('h1,h2,h3,h4,p,li,div')) return;
    if (visited.has(el)) return;
    visited.add(el);

    const tag = el.tagName.toLowerCase();
    const runs = extractRuns(el);
    const text = runs.map((r) => r.text).join('').trim();
    if (!text) return;

    if (tag === 'h2' || tag === 'h3' || (isLikelyHeadingText(text) && text.length <= 50)) {
      const blk: ParagraphBlock = {
        id: createId('p'),
        kind: 'paragraph',
        role: 'heading',
        style: { spaceBeforePt: 10, spaceAfterPt: 4, keepNext: true, border: { bottom: { color: '#1E3A5F', sizePt: 1, style: 'single' } } },
        runs: runs.map((r) => ({ ...r, style: { ...r.style, bold: true, color: r.style.color || '#1E3A5F' } })),
      };
      sections.push({ id: createId('sec'), title: text, visible: true, headingBlock: blk, blocks: [] });
      return;
    }

    sections[sections.length - 1].blocks.push({
      id: createId('p'),
      kind: 'paragraph',
      role: tag === 'li' ? 'bullet' : tag === 'h1' ? 'name' : 'body',
      style: {
        listType: tag === 'li' ? 'bullet' : 'none',
        indentLeftPt: tag === 'li' ? 18 : undefined,
        indentHangingPt: tag === 'li' ? 11 : undefined,
        spaceAfterPt: 3,
        align: tag === 'h1' ? 'center' : 'left',
      },
      runs: tag === 'h1' ? runs.map((r) => ({ ...r, style: { ...r.style, bold: true, fontSizePt: 20 } })) : runs,
    });
  });

  if (sections[0].blocks.length === 0 && sections.length > 1) sections.shift();

  const doc: ResumeDocument = {
    id: createId('doc'),
    fileName,
    sourceFormat: 'html',
    lastModified: Date.now(),
    page: {
      preset: 'Letter',
      widthPt: PAPER_PRESETS.Letter.widthPt,
      heightPt: PAPER_PRESETS.Letter.heightPt,
      marginTopPt: 48,
      marginRightPt: 50,
      marginBottomPt: 48,
      marginLeftPt: 50,
      headerPt: 22,
      footerPt: 22,
    },
    defaults: { fontFamily: 'Calibri', fontSizePt: 10.5, color: '#1F2937', lineHeight: 1.2, spaceAfterPt: 3, accentColor: '#1E3A5F' },
    header: { enabled: false, blocks: [], showPageNumbers: false, pageNumberPosition: 'right' },
    footer: { enabled: false, blocks: [], showPageNumbers: false, pageNumberPosition: 'right' },
    sections,
    warnings: [],
  };
  computeNumberedListIndices(doc);
  return doc;
}

/** Basic RTF text & paragraph extractor */
export function importRtfResume(rtfRaw: string, fileName = 'RTF_Resume'): ResumeDocument {
  // Strip RTF control groups like {\fonttbl ...}, {\colortbl ...}, {\stylesheet ...}
  let cleaned = rtfRaw.replace(/\{\\(?:fonttbl|colortbl|stylesheet|info|pict|object|header|footer)[^{}]*(?:\{[^{}]*\}[^{}]*)*\}/gi, '');
  cleaned = cleaned
    .replace(/\\par\b/g, '\n')
    .replace(/\\line\b/g, '\n')
    .replace(/\\tab\b/g, '\t')
    .replace(/\\'([0-9a-fA-F]{2})/g, (_, hex) => String.fromCharCode(parseInt(hex, 16)))
    .replace(/\\u(-?\d+)\??/g, (_, code) => String.fromCharCode(Number(code) < 0 ? Number(code) + 65536 : Number(code)))
    .replace(/\\[a-z]+-?\d*\s?/gi, '')
    .replace(/[{}]/g, '');

  const warnings: ImportWarning[] = [
    {
      id: createId('warn'),
      severity: 'info',
      title: 'RTF Imported',
      detail: 'Rich Text Format (.rtf) text and paragraphs were imported into structured resume sections.',
    },
  ];
  return importPlainTextResume(cleaned, fileName, 'rtf', warnings);
}
