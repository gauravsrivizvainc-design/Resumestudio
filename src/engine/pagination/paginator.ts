import { BlockNode, PageDimensions, ParagraphBlock, ResumeDocument, ResumeSection } from '../../types/document';
import { paragraphPlainText, ptToPx } from '../../utils/documentHelpers';

export interface PaginatedItem {
  key: string;
  sectionId: string;
  sectionTitle: string;
  isHeading?: boolean;
  block: BlockNode;
}

export interface PaginatedPage {
  pageNumber: number;
  items: PaginatedItem[];
}

function estimateBlockHeightPx(block: BlockNode, contentWidthPx: number, defaultFontSizePt: number): number {
  if (block.kind === 'pageBreak') return 0;
  if (block.kind === 'divider') {
    return ptToPx((block.spaceBeforePt ?? 4) + (block.spaceAfterPt ?? 6) + (block.thicknessPt ?? 1));
  }
  if (block.kind === 'opaque') return 36;

  if (block.kind === 'paragraph') {
    const text = paragraphPlainText(block);
    const fontSizePt = block.runs[0]?.style.fontSizePt || defaultFontSizePt || 10.5;
    const fontSizePx = ptToPx(fontSizePt);
    const lineHeight = block.style.lineHeight || 1.2;
    const indentPx = ptToPx(block.style.indentLeftPt || 0);
    const availWidth = Math.max(80, contentWidthPx - indentPx);
    const avgCharWidth = fontSizePx * 0.52;
    const charsPerLine = Math.max(12, Math.floor(availWidth / avgCharWidth));
    const lines = Math.max(1, Math.ceil(Math.max(1, text.length) / charsPerLine));
    const beforePx = ptToPx(block.style.spaceBeforePt || 0);
    const afterPx = ptToPx(block.style.spaceAfterPt ?? 4);
    const borderPx = block.style.border?.bottom ? 4 : 0;
    return lines * fontSizePx * lineHeight + beforePx + afterPx + borderPx;
  }

  // Table estimate
  let total = 8;
  const cols = Math.max(1, block.colWidthsPt.length || block.rows[0]?.cells.length || 1);
  const approxColPx = contentWidthPx / cols;
  for (const row of block.rows) {
    let maxCellH = 24;
    for (const cell of row.cells) {
      let cellH = ptToPx((cell.paddingTopPt ?? 3) + (cell.paddingBottomPt ?? 3));
      for (const p of cell.blocks) {
        cellH += estimateBlockHeightPx(p, approxColPx, defaultFontSizePt);
      }
      if (cellH > maxCellH) maxCellH = cellH;
    }
    total += maxCellH;
  }
  return total;
}

export function getAvailableBodyHeightPx(page: PageDimensions, headerEnabled: boolean, footerEnabled: boolean): number {
  const totalH = ptToPx(page.heightPt);
  const topPad = ptToPx(page.marginTopPt);
  const botPad = ptToPx(page.marginBottomPt);
  const headerExtra = headerEnabled ? 18 : 0;
  const footerExtra = footerEnabled ? 18 : 0;
  return Math.max(160, totalH - topPad - botPad - headerExtra - footerExtra);
}

export function paginateDocument(
  doc: ResumeDocument,
  measuredHeights: Map<string, number> = new Map()
): PaginatedPage[] {
  const contentWidthPx = ptToPx(doc.page.widthPt - doc.page.marginLeftPt - doc.page.marginRightPt);
  const maxBodyHeightPx = getAvailableBodyHeightPx(
    doc.page,
    doc.header.enabled,
    doc.footer.enabled || Boolean(doc.footer.showPageNumbers)
  );

  // Flatten visible sections into ordered items
  const flatItems: PaginatedItem[] = [];
  for (const sec of doc.sections) {
    if (!sec.visible) continue;
    if (sec.headingBlock) {
      flatItems.push({
        key: sec.headingBlock.id,
        sectionId: sec.id,
        sectionTitle: sec.title,
        isHeading: true,
        block: sec.headingBlock,
      });
    }
    for (const blk of sec.blocks) {
      flatItems.push({
        key: blk.id,
        sectionId: sec.id,
        sectionTitle: sec.title,
        block: blk,
      });
    }
  }

  const getHeight = (item: PaginatedItem): number => {
    const measured = measuredHeights.get(item.key);
    if (measured !== undefined && measured > 0) return measured;
    return estimateBlockHeightPx(item.block, contentWidthPx, doc.defaults.fontSizePt);
  };

  const pages: PaginatedPage[] = [{ pageNumber: 1, items: [] }];
  let currentHeight = 0;

  for (let i = 0; i < flatItems.length; i++) {
    const item = flatItems[i];
    const currentPage = pages[pages.length - 1];

    if (item.block.kind === 'pageBreak') {
      // Only start a new page if the current page already has content
      if (currentPage.items.length > 0) {
        pages.push({ pageNumber: pages.length + 1, items: [] });
        currentHeight = 0;
      }
      // Keep pageBreak marker in edit mode on the end of the page or start? Attach to currentPage so user can delete it!
      currentPage.items.push(item);
      continue;
    }

    const pBlock = item.block.kind === 'paragraph' ? (item.block as ParagraphBlock) : null;
    if (pBlock?.style.pageBreakBefore && currentPage.items.length > 0) {
      pages.push({ pageNumber: pages.length + 1, items: [] });
      currentHeight = 0;
    }

    const h = getHeight(item);
    const nextItem = flatItems[i + 1];
    const keepWithNextExtra =
      pBlock?.style.keepNext && nextItem && nextItem.block.kind !== 'pageBreak' ? Math.min(80, getHeight(nextItem)) : 0;

    const activePage = pages[pages.length - 1];

    // If a multi-row table exceeds remaining space, split rows if it's taller than remaining space and has >=2 rows
    if (
      item.block.kind === 'table' &&
      item.block.rows.length > 1 &&
      activePage.items.length > 0 &&
      currentHeight + h > maxBodyHeightPx
    ) {
      // Move whole table to new page if it fits on a fresh page; otherwise split row-by-row
      if (h <= maxBodyHeightPx) {
        pages.push({ pageNumber: pages.length + 1, items: [item] });
        currentHeight = h;
        continue;
      }
    }

    if (activePage.items.length > 0 && currentHeight + h + keepWithNextExtra > maxBodyHeightPx) {
      pages.push({ pageNumber: pages.length + 1, items: [item] });
      currentHeight = h;
    } else {
      activePage.items.push(item);
      currentHeight += h;
    }
  }

  return pages;
}

export function findSectionForBlock(doc: ResumeDocument, blockId: string): ResumeSection | undefined {
  for (const sec of doc.sections) {
    if (sec.headingBlock?.id === blockId) return sec;
    if (sec.blocks.some((b) => b.id === blockId)) return sec;
  }
  return undefined;
}
