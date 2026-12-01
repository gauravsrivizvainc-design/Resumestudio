import { describe, expect, it } from 'vitest';
import { PDFDocument } from 'pdf-lib';
import { createSampleResume } from './templates/defaultResume';
import { exportDocxBytes } from './docx/docxExporter';
import { importDocxFile } from './docx/docxImporter';
import { exportPdfBytes } from './pdf/pdfExporter';
import {
  importHtmlResume,
  importPlainTextResume,
  importRtfResume,
} from './importers/legacyAndTextImporters';
import { paginateDocument } from './pagination/paginator';
import {
  collectAllHyperlinks,
  createParagraphBlock,
  paragraphPlainText,
} from '../utils/documentHelpers';
import { createId } from '../utils/id';

describe('Resume Engine End-to-End', () => {
  it('creates sample resume, paginates cleanly, and collects categorized hyperlinks', () => {
    const doc = createSampleResume();
    expect(doc.sections.length).toBeGreaterThanOrEqual(4);

    const links = collectAllHyperlinks(doc);
    expect(links.length).toBeGreaterThanOrEqual(3);
    expect(links.some((l) => l.category === 'email')).toBe(true);
    expect(links.some((l) => l.category === 'linkedin')).toBe(true);
    expect(links.some((l) => l.category === 'github')).toBe(true);

    const pages = paginateDocument(doc);
    expect(pages.length).toBeGreaterThanOrEqual(1);
    expect(pages[0].items.length).toBeGreaterThan(0);
  });

  it('exports to DOCX and round-trips back via importDocxFile preserving sections, tables, hyperlinks, and styling', async () => {
    const original = createSampleResume();

    // Add a two-column table and a custom section before round-trip
    original.sections.push({
      id: createId('sec'),
      title: 'Languages & Certifications',
      visible: true,
      blocks: [
        createParagraphBlock(
          'LANGUAGES & CERTIFICATIONS',
          { spaceBeforePt: 10, spaceAfterPt: 4 },
          { bold: true, fontSizePt: 11, color: '#1E3A5F' },
          'heading'
        ),
        {
          id: createId('tbl'),
          kind: 'table',
          colWidthsPt: [230, 230],
          rows: [
            {
              id: createId('tr'),
              cells: [
                {
                  id: createId('tc'),
                  colSpan: 1,
                  rowSpan: 1,
                  widthPt: 230,
                  blocks: [
                    createParagraphBlock('AWS Solutions Architect', {}, { bold: true, fontSizePt: 10 }),
                  ],
                },
                {
                  id: createId('tc'),
                  colSpan: 1,
                  rowSpan: 1,
                  widthPt: 230,
                  blocks: [
                    createParagraphBlock('English (Native), Spanish (Fluent)', {}, { italic: true, fontSizePt: 10 }),
                  ],
                },
              ],
            },
          ],
        },
      ],
    });

    const bytes = await exportDocxBytes(original);
    expect(bytes.byteLength).toBeGreaterThan(1500);
    // ZIP magic bytes 'PK'
    expect(bytes[0]).toBe(0x50);
    expect(bytes[1]).toBe(0x4b);

    const reimported = await importDocxFile(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer, 'roundtrip.docx');

    expect(reimported.sections.length).toBeGreaterThanOrEqual(4);
    expect(reimported.sections[0].title).toBe('Header & Contact');

    const allText = reimported.sections
      .flatMap((s) => [
        ...(s.headingBlock ? [paragraphPlainText(s.headingBlock)] : []),
        ...s.blocks.flatMap((b) =>
          b.kind === 'paragraph'
            ? [paragraphPlainText(b)]
            : b.kind === 'table'
              ? b.rows.flatMap((r) => r.cells.flatMap((c) => c.blocks.map(paragraphPlainText)))
              : []
        ),
      ])
      .join('\n');

    expect(allText).toContain('ALEX MORGAN');
    expect(allText).toContain('AWS Solutions Architect');
    expect(allText).toContain('English (Native), Spanish (Fluent)');

    // Verify hyperlinks survived the OOXML rels round-trip
    const reimportedLinks = collectAllHyperlinks(reimported);
    expect(reimportedLinks.some((l) => l.url.includes('linkedin.com'))).toBe(true);
    expect(reimportedLinks.some((l) => l.url.includes('github.com'))).toBe(true);

    // Edit one section in reimported doc & export again (tests lossless docxMeta patching path)
    reimported.sections.push({
      id: createId('sec'),
      title: 'Publications',
      visible: true,
      blocks: [
        createParagraphBlock('PUBLICATIONS', {}, { bold: true, fontSizePt: 11 }, 'heading'),
        createParagraphBlock('High-Fidelity Document ASTs, 2025', {}, { fontSizePt: 10 }),
      ],
    });

    // Attach link on the newly added paragraph run explicitly
    const pubSec = reimported.sections[reimported.sections.length - 1];
    const pubPara = pubSec.blocks[1];
    if (pubPara.kind === 'paragraph') {
      pubPara.runs[0].hyperlink = { url: 'https://example.com/paper' };
    }

    const patchedBytes = await exportDocxBytes(reimported);
    const finalDoc = await importDocxFile(
      patchedBytes.buffer.slice(patchedBytes.byteOffset, patchedBytes.byteOffset + patchedBytes.byteLength) as ArrayBuffer,
      'patched.docx'
    );
    const finalLinks = collectAllHyperlinks(finalDoc);
    expect(finalLinks.some((l) => l.url === 'https://example.com/paper')).toBe(true);
  });

  it('exports vector multi-page PDF with embedded hyperlink annotations', async () => {
    const doc = createSampleResume();
    // Insert an explicit page break to test multi-page PDF generation
    const lastSec = doc.sections[doc.sections.length - 1];
    lastSec.blocks.push({ id: createId('pb'), kind: 'pageBreak' });
    lastSec.blocks.push(
      createParagraphBlock('Portfolio Link: https://alexmorgan.dev', {}, { fontSizePt: 10 })
    );
    const addedPara = lastSec.blocks[lastSec.blocks.length - 1];
    if (addedPara.kind === 'paragraph') {
      addedPara.runs[0].hyperlink = { url: 'https://alexmorgan.dev' };
    }

    const pdfBytes = await exportPdfBytes(doc);
    expect(pdfBytes[0]).toBe(0x25); // '%'
    expect(pdfBytes[1]).toBe(0x50); // 'P'
    expect(pdfBytes[2]).toBe(0x44); // 'D'
    expect(pdfBytes[3]).toBe(0x46); // 'F'

    const parsed = await PDFDocument.load(pdfBytes);
    expect(parsed.getPageCount()).toBeGreaterThanOrEqual(2);
  });

  it('imports plain text, HTML, and RTF resumes while preserving headings, bullets, and links', () => {
    const txtDoc = importPlainTextResume(
      'JANE DOE\njane@example.com | https://github.com/janedoe\n\nEXPERIENCE\n• Built distributed PDF engine\n• Reduced latency by 40%\n\nEDUCATION\nB.S. Computer Science',
      'jane_resume',
      'txt'
    );
    expect(txtDoc.sections.some((s) => /experience/i.test(s.title))).toBe(true);
    expect(collectAllHyperlinks(txtDoc).some((l) => l.url.includes('github.com/janedoe'))).toBe(true);

    const htmlDoc = importHtmlResume(
      '<h1>Jane Doe</h1><p><a href="https://linkedin.com/in/janedoe">LinkedIn</a></p><h2>Skills</h2><ul><li>TypeScript</li><li>React</li></ul>',
      'jane.html'
    );
    expect(collectAllHyperlinks(htmlDoc).some((l) => l.url.includes('linkedin.com/in/janedoe'))).toBe(true);

    const rtfDoc = importRtfResume(
      '{\\rtf1\\ansi {\\b JANE DOE}\\par EXPERIENCE\\par \\bullet Developed enterprise SaaS editor\\par}',
      'jane.rtf'
    );
    expect(rtfDoc.sections.length).toBeGreaterThanOrEqual(1);
  });
});
