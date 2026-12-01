export type SourceFormat = 'docx' | 'doc' | 'pdf' | 'rtf' | 'html' | 'txt' | 'blank' | 'template';

export type PaperSizePreset = 'Letter' | 'A4' | 'Legal' | 'Custom';

export interface PageDimensions {
  preset: PaperSizePreset;
  widthPt: number;   // 612 for Letter, 595.28 for A4
  heightPt: number;  // 792 for Letter, 841.89 for A4
  marginTopPt: number;
  marginRightPt: number;
  marginBottomPt: number;
  marginLeftPt: number;
  headerPt: number;
  footerPt: number;
}

export type TextAlign = 'left' | 'center' | 'right' | 'justify';
export type ListType = 'none' | 'bullet' | 'numbered';

export interface RunStyle {
  fontFamily?: string;
  fontSizePt?: number;
  color?: string; // Hex without '#' or with '#', normalized to '#RRGGBB'
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strike?: boolean;
  allCaps?: boolean;
  letterSpacingPt?: number;
  backgroundColor?: string;
}

export interface InlineRun {
  id: string;
  kind: 'text' | 'tab' | 'break' | 'opaque';
  text: string;
  style: RunStyle;
  hyperlink?: {
    url: string;
    tooltip?: string;
    relId?: string;
  };
  /** Preserved raw OOXML <w:rPr> XML string when loaded from DOCX */
  rawRPrXml?: string;
  /** Preserved raw OOXML node XML for opaque/unsupported inline elements (e.g. drawing/fldChar) */
  rawNodeXml?: string;
}

export interface TabStop {
  posPt: number;
  align: 'left' | 'center' | 'right' | 'decimal';
  leader?: string;
}

export interface ParagraphBorder {
  bottom?: {
    color: string;
    sizePt: number;
    style: string;
  };
  top?: {
    color: string;
    sizePt: number;
    style: string;
  };
}

export interface ParagraphStyle {
  align?: TextAlign;
  spaceBeforePt?: number;
  spaceAfterPt?: number;
  lineHeight?: number; // Multiplier, e.g. 1.15
  indentLeftPt?: number;
  indentHangingPt?: number;
  indentFirstLinePt?: number;
  listType?: ListType;
  listLevel?: number;
  listNumId?: string;
  listIndex?: number; // Computed 1-based index for ordered lists
  keepNext?: boolean;
  keepLines?: boolean;
  pageBreakBefore?: boolean;
  shadingColor?: string;
  border?: ParagraphBorder;
  tabStops?: TabStop[];
  styleId?: string; // OOXML pStyle id
}

export interface ParagraphBlock {
  id: string;
  kind: 'paragraph';
  role?: 'name' | 'title' | 'contact' | 'heading' | 'role' | 'subrole' | 'bullet' | 'skill' | 'body';
  style: ParagraphStyle;
  runs: InlineRun[];
  /** Preserved raw OOXML <w:pPr> XML string for lossless round-trip */
  rawPPrXml?: string;
}

export interface TableBorderEdge {
  color: string;
  sizePt: number;
  style: 'single' | 'dashed' | 'dotted' | 'double' | 'none';
}

export interface TableCellBorders {
  top?: TableBorderEdge;
  right?: TableBorderEdge;
  bottom?: TableBorderEdge;
  left?: TableBorderEdge;
}

export interface TableCell {
  id: string;
  widthPct?: number;
  widthPt?: number;
  colSpan?: number;
  rowSpan?: number;
  vMergeRestart?: boolean;
  vMergeContinue?: boolean;
  backgroundColor?: string;
  verticalAlign?: 'top' | 'center' | 'bottom';
  paddingTopPt?: number;
  paddingRightPt?: number;
  paddingBottomPt?: number;
  paddingLeftPt?: number;
  borders?: TableCellBorders;
  blocks: ParagraphBlock[];
  rawTcPrXml?: string;
}

export interface TableRow {
  id: string;
  cells: TableCell[];
  rawTrPrXml?: string;
}

export interface TableBlock {
  id: string;
  kind: 'table';
  colWidthsPt: number[];
  rows: TableRow[];
  borders?: TableCellBorders;
  rawTblPrXml?: string;
  rawTblGridXml?: string;
}

export interface DividerBlock {
  id: string;
  kind: 'divider';
  color: string;
  thicknessPt: number;
  lineStyle: 'solid' | 'dashed' | 'dotted';
  widthPct: number;
  align: 'left' | 'center' | 'right';
  spaceBeforePt: number;
  spaceAfterPt: number;
}

export interface PageBreakBlock {
  id: string;
  kind: 'pageBreak';
}

export interface OpaqueBlock {
  id: string;
  kind: 'opaque';
  label: string;
  rawXml: string;
}

export type BlockNode = ParagraphBlock | TableBlock | DividerBlock | PageBreakBlock | OpaqueBlock;

export interface ResumeSection {
  id: string;
  title: string;
  /** True for top contact/header section that has no section heading block */
  isHeaderGroup?: boolean;
  visible: boolean;
  headingBlock?: ParagraphBlock;
  blocks: BlockNode[];
}

export interface HeaderFooterArea {
  enabled: boolean;
  showPageNumbers?: boolean;
  pageNumberPosition?: 'left' | 'center' | 'right';
  blocks: ParagraphBlock[];
  rawXml?: string;
  partPath?: string;
}

export interface DocumentDefaults {
  fontFamily: string;
  fontSizePt: number;
  color: string;
  lineHeight: number;
  spaceAfterPt: number;
  accentColor: string;
}

export interface ImportWarning {
  id: string;
  severity: 'info' | 'warning';
  title: string;
  detail: string;
}

export interface DocxPackageMeta {
  /** Base64 or serialized zip entries kept in memory for lossless DOCX export */
  zipEntries: Record<string, Uint8Array>;
  documentXml: string;
  stylesXml?: string;
  numberingXml?: string;
  relsXml?: string;
  themeXml?: string;
  sectPrXml?: string;
  headerPaths: string[];
  footerPaths: string[];
  /** True if document was heavily restructured (e.g. sections reordered/added) */
  hasStructuralChanges?: boolean;
}

export interface HyperlinkSummaryItem {
  blockId: string;
  runId: string;
  sectionId: string;
  sectionTitle: string;
  text: string;
  url: string;
  category: 'linkedin' | 'github' | 'portfolio' | 'email' | 'phone' | 'other';
}

export interface ResumeDocument {
  id: string;
  fileName: string;
  sourceFormat: SourceFormat;
  lastModified: number;
  page: PageDimensions;
  defaults: DocumentDefaults;
  header: HeaderFooterArea;
  footer: HeaderFooterArea;
  sections: ResumeSection[];
  warnings: ImportWarning[];
  /** Present when imported from a .docx so exports can patch the original package */
  docxMeta?: DocxPackageMeta;
}

export const DEFAULT_SECTION_TITLES = [
  'Professional Summary',
  'Work Experience',
  'Technical Skills',
  'Education',
  'Projects',
  'Certifications',
  'Achievements',
  'Publications',
  'Languages',
  'Professional Training',
] as const;

export const PAPER_PRESETS: Record<Exclude<PaperSizePreset, 'Custom'>, { widthPt: number; heightPt: number; label: string }> = {
  Letter: { widthPt: 612, heightPt: 792, label: 'US Letter (8.5" × 11")' },
  A4: { widthPt: 595.28, heightPt: 841.89, label: 'A4 (210 × 297 mm)' },
  Legal: { widthPt: 612, heightPt: 1008, label: 'US Legal (8.5" × 14")' },
};
