import { PAPER_PRESETS, ResumeDocument } from '../../types/document';
import { createDefaultSectionBlocks, createDividerBlock, createParagraphBlock } from '../../utils/documentHelpers';
import { createId } from '../../utils/id';

export function createBlankResume(): ResumeDocument {
  const defaults = {
    fontFamily: 'Calibri',
    fontSizePt: 10.5,
    color: '#1F2937',
    lineHeight: 1.2,
    spaceAfterPt: 4,
    accentColor: '#1E3A5F',
  };

  return {
    id: createId('doc'),
    fileName: 'Untitled_Resume',
    sourceFormat: 'blank',
    lastModified: Date.now(),
    page: {
      preset: 'Letter',
      widthPt: PAPER_PRESETS.Letter.widthPt,
      heightPt: PAPER_PRESETS.Letter.heightPt,
      marginTopPt: 48,
      marginRightPt: 50,
      marginBottomPt: 48,
      marginLeftPt: 50,
      headerPt: 24,
      footerPt: 24,
    },
    defaults,
    header: { enabled: false, blocks: [], showPageNumbers: false, pageNumberPosition: 'right' },
    footer: { enabled: false, blocks: [], showPageNumbers: true, pageNumberPosition: 'right' },
    warnings: [],
    sections: [
      {
        id: createId('sec'),
        title: 'Header & Contact',
        isHeaderGroup: true,
        visible: true,
        blocks: [
          createParagraphBlock(
            'YOUR FULL NAME',
            { align: 'center', spaceAfterPt: 2 },
            { bold: true, allCaps: true, fontSizePt: 20, color: '#1E3A5F', fontFamily: 'Calibri' },
            'name'
          ),
          createParagraphBlock(
            'Senior Software Engineer',
            { align: 'center', spaceAfterPt: 3 },
            { italic: true, fontSizePt: 11.5, color: '#4B5563', fontFamily: 'Calibri' },
            'title'
          ),
          {
            id: createId('p'),
            kind: 'paragraph',
            role: 'contact',
            style: { align: 'center', spaceAfterPt: 6 },
            runs: [
              { id: createId('r'), kind: 'text', text: 'email@example.com', style: { color: '#1155CC', underline: true, fontSizePt: 9.5 }, hyperlink: { url: 'mailto:email@example.com' } },
              { id: createId('r'), kind: 'text', text: '  |  ', style: { color: '#6B7280', fontSizePt: 9.5 } },
              { id: createId('r'), kind: 'text', text: '+1 (555) 123-4567', style: { color: '#1155CC', underline: true, fontSizePt: 9.5 }, hyperlink: { url: 'tel:+15551234567' } },
              { id: createId('r'), kind: 'text', text: '  |  San Francisco, CA  |  ', style: { color: '#4B5563', fontSizePt: 9.5 } },
              { id: createId('r'), kind: 'text', text: 'linkedin.com/in/yourprofile', style: { color: '#1155CC', underline: true, fontSizePt: 9.5 }, hyperlink: { url: 'https://linkedin.com/in/yourprofile' } },
              { id: createId('r'), kind: 'text', text: '  |  ', style: { color: '#6B7280', fontSizePt: 9.5 } },
              { id: createId('r'), kind: 'text', text: 'github.com/username', style: { color: '#1155CC', underline: true, fontSizePt: 9.5 }, hyperlink: { url: 'https://github.com/username' } },
            ],
          },
          createDividerBlock({ color: '#1E3A5F', thicknessPt: 1.5, spaceBeforePt: 4, spaceAfterPt: 6 }),
        ],
      },
      createDefaultSectionBlocks('Professional Summary', defaults),
      createDefaultSectionBlocks('Work Experience', defaults),
      createDefaultSectionBlocks('Technical Skills', defaults),
      createDefaultSectionBlocks('Education', defaults),
    ],
  };
}

export function createSampleResume(): ResumeDocument {
  const doc = createBlankResume();
  doc.fileName = 'Alex_Morgan_Resume';
  doc.sourceFormat = 'template';
  doc.sections[0].blocks = [
    createParagraphBlock(
      'ALEX MORGAN',
      { align: 'center', spaceAfterPt: 2 },
      { bold: true, allCaps: true, fontSizePt: 21, color: '#1E3A5F', fontFamily: 'Calibri', letterSpacingPt: 0.8 },
      'name'
    ),
    createParagraphBlock(
      'Staff Full-Stack Engineer & Product Architect',
      { align: 'center', spaceAfterPt: 3 },
      { italic: true, fontSizePt: 11.5, color: '#4B5563', fontFamily: 'Calibri' },
      'title'
    ),
    {
      id: createId('p'),
      kind: 'paragraph',
      role: 'contact',
      style: { align: 'center', spaceAfterPt: 6 },
      runs: [
        { id: createId('r'), kind: 'text', text: 'alex.morgan@example.com', style: { color: '#1155CC', underline: true, fontSizePt: 9.5 }, hyperlink: { url: 'mailto:alex.morgan@example.com' } },
        { id: createId('r'), kind: 'text', text: '  •  ', style: { color: '#6B7280', fontSizePt: 9.5 } },
        { id: createId('r'), kind: 'text', text: '+1 (415) 555-0192', style: { color: '#1155CC', underline: true, fontSizePt: 9.5 }, hyperlink: { url: 'tel:+14155550192' } },
        { id: createId('r'), kind: 'text', text: '  •  Seattle, WA  •  ', style: { color: '#4B5563', fontSizePt: 9.5 } },
        { id: createId('r'), kind: 'text', text: 'linkedin.com/in/alexmorgan', style: { color: '#1155CC', underline: true, fontSizePt: 9.5 }, hyperlink: { url: 'https://linkedin.com/in/alexmorgan' } },
        { id: createId('r'), kind: 'text', text: '  •  ', style: { color: '#6B7280', fontSizePt: 9.5 } },
        { id: createId('r'), kind: 'text', text: 'github.com/alexmorgan', style: { color: '#1155CC', underline: true, fontSizePt: 9.5 }, hyperlink: { url: 'https://github.com/alexmorgan' } },
      ],
    },
  ];
  return doc;
}
