import React, { useCallback, useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react';
import { AlignCenter, AlignLeft, AlignRight, Copy, Minus, Plus, Scissors, Trash2 } from 'lucide-react';
import { BlockNode, DividerBlock, InlineRun, ParagraphBlock } from '../types/document';
import { ptToPx } from '../utils/documentHelpers';
import { createId } from '../utils/id';
import { paginateDocument } from '../engine/pagination/paginator';
import { useDocumentStore } from '../store/documentStore';
import { RichBlockEditor } from './RichBlockEditor';
import { TableBlockEditor } from './TableBlockEditor';
import { HorizontalRuler, VerticalRuler } from './PageRulers';

interface WorkspaceCanvasProps {
  onEditLinkRequest: (blockId: string, runId?: string, url?: string, text?: string) => void;
}

export const WorkspaceCanvas: React.FC<WorkspaceCanvasProps> = ({ onEditLinkRequest }) => {
  const {
    doc,
    mode,
    zoom,
    zoomMode,
    setZoom,
    setTotalPages,
    setCurrentPage,
    selection,
    setSelection,
    deleteBlock,
    duplicateBlock,
    addDividerToSection,
    updateDivider,
    mutateRaw,
  } = useDocumentStore();

  const containerRef = useRef<HTMLDivElement | null>(null);
  const measuredHeightsRef = useRef<Map<string, number>>(new Map());
  const [, forceRepaginate] = useState(0);

  // Fit-to-width / Fit-to-page auto-zoom calculation
  useEffect(() => {
    if (!doc || zoomMode === 'custom') return;
    const recalc = () => {
      const el = containerRef.current;
      if (!el) return;
      const availW = Math.max(80, el.clientWidth - 40);
      const availH = Math.max(80, el.clientHeight - 48);
      const pageW = ptToPx(doc.page.widthPt);
      const pageH = ptToPx(doc.page.heightPt);
      if (zoomMode === 'fit-width' && availW > 80) {
        setZoom(Math.min(1.35, Math.max(0.25, Number((availW / pageW).toFixed(2)))), 'fit-width');
      } else if (zoomMode === 'fit-page' && availH > 80 && availW > 80) {
        const ratio = Math.min(availW / pageW, availH / pageH);
        setZoom(Math.min(1.35, Math.max(0.25, Number(ratio.toFixed(2)))), 'fit-page');
      }
    };
    recalc();
    const ro = new ResizeObserver(recalc);
    if (containerRef.current) ro.observe(containerRef.current);
    return () => ro.disconnect();
  }, [doc?.page.widthPt, doc?.page.heightPt, zoomMode, setZoom]);

  const pages = useMemo(() => {
    if (!doc) return [];
    return paginateDocument(doc, measuredHeightsRef.current);
  }, [doc]);

  useEffect(() => {
    setTotalPages(pages.length || 1);
  }, [pages.length, setTotalPages]);

  // Measure actual rendered block heights and trigger repagination only if page breaks shift
  useLayoutEffect(() => {
    if (!doc) return;
    let changed = false;
    const nodes = document.querySelectorAll<HTMLElement>('.resume-page-body [data-block-id]');
    nodes.forEach((node) => {
      const id = node.dataset.blockId;
      if (!id) return;
      const style = window.getComputedStyle(node);
      const mt = parseFloat(style.marginTop) || 0;
      const mb = parseFloat(style.marginBottom) || 0;
      const h = node.offsetHeight + mt + mb;
      const prev = measuredHeightsRef.current.get(id);
      if (prev === undefined || Math.abs(prev - h) > 2) {
        measuredHeightsRef.current.set(id, h);
        changed = true;
      }
    });
    if (changed) {
      const nextPages = paginateDocument(doc, measuredHeightsRef.current);
      const curSig = pages.map((p) => p.items.map((i) => i.key).join(',')).join('|');
      const nextSig = nextPages.map((p) => p.items.map((i) => i.key).join(',')).join('|');
      if (curSig !== nextSig) {
        forceRepaginate((v) => v + 1);
      }
    }
  });

  // Track visible page on scroll
  const handleScroll = useCallback(() => {
    const el = containerRef.current;
    if (!el) return;
    const pageEls = el.querySelectorAll<HTMLElement>('.resume-page-wrapper');
    const center = el.scrollTop + el.clientHeight / 3;
    pageEls.forEach((pe, idx) => {
      if (pe.offsetTop <= center && pe.offsetTop + pe.offsetHeight >= el.scrollTop) {
        setCurrentPage(idx + 1);
      }
    });
  }, [setCurrentPage]);

  const handleEnterSplit = useCallback(
    (blockId: string, beforeRuns: InlineRun[], afterRuns: InlineRun[]) => {
      mutateRaw((draft) => {
        for (const sec of draft.sections) {
          if (sec.headingBlock?.id === blockId) {
            sec.headingBlock.runs = beforeRuns;
            const newP: ParagraphBlock = {
              id: createId('p'),
              kind: 'paragraph',
              role: 'body',
              style: { spaceAfterPt: draft.defaults.spaceAfterPt, lineHeight: draft.defaults.lineHeight },
              runs: afterRuns,
            };
            sec.blocks.unshift(newP);
            setTimeout(() => {
              const target = document.querySelector(`[data-block-id="${newP.id}"] .resume-editable`) as HTMLElement | null;
              target?.focus();
            }, 20);
            return;
          }

          const idx = sec.blocks.findIndex((b) => b.id === blockId);
          if (idx >= 0 && sec.blocks[idx].kind === 'paragraph') {
            const orig = sec.blocks[idx] as ParagraphBlock;
            orig.runs = beforeRuns;
            const isEmptyList =
              (orig.style.listType === 'bullet' || orig.style.listType === 'numbered') &&
              beforeRuns.every((r) => r.text.trim() === '');

            if (isEmptyList) {
              orig.style.listType = 'none';
              orig.style.indentLeftPt = undefined;
              orig.style.indentHangingPt = undefined;
              orig.role = 'body';
              return;
            }

            const newP: ParagraphBlock = {
              id: createId('p'),
              kind: 'paragraph',
              role: orig.role === 'heading' ? 'body' : orig.role,
              style: {
                ...orig.style,
                spaceBeforePt: orig.role === 'heading' ? 0 : orig.style.spaceBeforePt,
                border: undefined,
                keepNext: false,
                pageBreakBefore: false,
              },
              runs: afterRuns,
            };
            sec.blocks.splice(idx + 1, 0, newP);
            setTimeout(() => {
              const target = document.querySelector(`[data-block-id="${newP.id}"] .resume-editable`) as HTMLElement | null;
              target?.focus();
            }, 20);
            return;
          }
        }
      }, true);
    },
    [mutateRaw]
  );

  const handleBackspaceEmpty = useCallback(
    (blockId: string) => {
      mutateRaw((draft) => {
        for (const sec of draft.sections) {
          const idx = sec.blocks.findIndex((b) => b.id === blockId);
          if (idx >= 0 && sec.blocks[idx].kind === 'paragraph') {
            const target = sec.blocks[idx] as ParagraphBlock;
            if (target.style.listType === 'bullet' || target.style.listType === 'numbered') {
              target.style.listType = 'none';
              target.style.indentLeftPt = undefined;
              target.style.indentHangingPt = undefined;
              target.role = 'body';
              return;
            }
            if (sec.blocks.length > 1 || sec.headingBlock) {
              const prevBlock = idx > 0 ? sec.blocks[idx - 1] : sec.headingBlock;
              sec.blocks.splice(idx, 1);
              if (prevBlock) {
                setTimeout(() => {
                  const prevEl = document.querySelector(`[data-block-id="${prevBlock.id}"] .resume-editable`) as HTMLElement | null;
                  prevEl?.focus();
                }, 20);
              }
            }
            return;
          }
        }
      }, true);
    },
    [mutateRaw]
  );

  const handleIndentChange = useCallback(
    (blockId: string, deltaPt: number) => {
      mutateRaw((draft) => {
        for (const sec of draft.sections) {
          const blk = sec.blocks.find((b) => b.id === blockId);
          if (blk && blk.kind === 'paragraph') {
            blk.style.indentLeftPt = Math.max(0, Math.min(144, (blk.style.indentLeftPt || 18) + deltaPt));
            return;
          }
        }
      });
    },
    [mutateRaw]
  );

  const handleAddParagraphToSection = useCallback(
    (sectionId: string) => {
      mutateRaw((draft) => {
        const sec = draft.sections.find((s) => s.id === sectionId);
        if (!sec) return;
        const newP: ParagraphBlock = {
          id: createId('p'),
          kind: 'paragraph',
          role: 'bullet',
          style: {
            listType: 'bullet',
            indentLeftPt: 18,
            indentHangingPt: 11,
            spaceAfterPt: 2.5,
            lineHeight: draft.defaults.lineHeight,
          },
          runs: [
            {
              id: createId('run'),
              kind: 'text',
              text: 'New bullet point — click to edit',
              style: { fontFamily: draft.defaults.fontFamily, fontSizePt: draft.defaults.fontSizePt, color: draft.defaults.color },
            },
          ],
        };
        const last = sec.blocks[sec.blocks.length - 1];
        if (last?.kind === 'divider') {
          sec.blocks.splice(sec.blocks.length - 1, 0, newP);
        } else {
          sec.blocks.push(newP);
        }
      }, true);
    },
    [mutateRaw]
  );

  if (!doc) return null;

  const pageWidthPx = ptToPx(doc.page.widthPt);
  const pageHeightPx = ptToPx(doc.page.heightPt);
  const padTopPx = ptToPx(doc.page.marginTopPt);
  const padRightPx = ptToPx(doc.page.marginRightPt);
  const padBottomPx = ptToPx(doc.page.marginBottomPt);
  const padLeftPx = ptToPx(doc.page.marginLeftPt);
  const readOnly = mode === 'preview';

  const renderBlock = (block: BlockNode, sectionId: string, isHeading?: boolean) => {
    if (block.kind === 'pageBreak') {
      if (readOnly) return null;
      return (
        <div
          key={block.id}
          data-block-id={block.id}
          className="page-break-banner"
          title="Explicit page break"
        >
          <Scissors size={12} />
          <span>Page Break</span>
          <button
            type="button"
            className="page-break-remove"
            onClick={() => deleteBlock(block.id)}
            title="Remove page break"
          >
            <Trash2 size={12} />
          </button>
        </div>
      );
    }

    if (block.kind === 'divider') {
      const isSelected = !readOnly && selection.blockId === block.id;
      const alignMargins =
        block.align === 'left'
          ? { marginLeft: 0, marginRight: 'auto' }
          : block.align === 'right'
            ? { marginLeft: 'auto', marginRight: 0 }
            : { marginLeft: 'auto', marginRight: 'auto' };

      return (
        <div
          key={block.id}
          data-block-id={block.id}
          className={`resume-divider-host ${isSelected ? 'is-focused' : ''} ${readOnly ? 'is-readonly' : ''}`}
          style={{
            paddingTop: `${ptToPx(block.spaceBeforePt)}px`,
            paddingBottom: `${ptToPx(block.spaceAfterPt)}px`,
          }}
          onClick={(e) => {
            if (readOnly) return;
            e.stopPropagation();
            setSelection({
              blockId: block.id,
              sectionId,
              location: 'section',
              startOffset: 0,
              endOffset: 0,
              selectedText: '',
              activeLinkUrl: undefined,
              activeRunId: undefined,
            });
          }}
          title={readOnly ? undefined : 'Click to edit section divider'}
        >
          <div
            className="resume-divider-line"
            style={{
              width: `${block.widthPct}%`,
              borderBottomWidth: `${ptToPx(block.thicknessPt)}px`,
              borderBottomStyle: block.lineStyle,
              borderBottomColor: block.color,
              ...alignMargins,
            }}
          />
          {isSelected && (
            <div
              className="divider-editor-bar"
              contentEditable={false}
              onClick={(e) => e.stopPropagation()}
            >
              <label className="divider-color-btn" title="Divider Color">
                <span className="divider-color-swatch" style={{ backgroundColor: block.color }} />
                <input
                  type="color"
                  value={block.color}
                  onChange={(e) => updateDivider(block.id, { color: e.target.value })}
                />
              </label>

              <select
                value={block.lineStyle}
                onChange={(e) =>
                  updateDivider(block.id, { lineStyle: e.target.value as DividerBlock['lineStyle'] })
                }
                title="Line Style"
              >
                <option value="solid">Solid</option>
                <option value="dashed">Dashed</option>
                <option value="dotted">Dotted</option>
              </select>

              <select
                value={String(block.thicknessPt)}
                onChange={(e) => updateDivider(block.id, { thicknessPt: Number(e.target.value) })}
                title="Line Thickness"
              >
                <option value="0.5">0.5 pt</option>
                <option value="1">1 pt</option>
                <option value="1.5">1.5 pt</option>
                <option value="2">2 pt</option>
                <option value="3">3 pt</option>
              </select>

              <select
                value={String(block.widthPct)}
                onChange={(e) => updateDivider(block.id, { widthPct: Number(e.target.value) })}
                title="Divider Width"
              >
                <option value="100">100%</option>
                <option value="85">85%</option>
                <option value="75">75%</option>
                <option value="50">50%</option>
                <option value="25">25%</option>
              </select>

              <button
                type="button"
                className={block.align === 'left' ? 'active' : ''}
                onClick={() => updateDivider(block.id, { align: 'left' })}
                title="Align Left"
              >
                <AlignLeft size={12} />
              </button>
              <button
                type="button"
                className={block.align === 'center' ? 'active' : ''}
                onClick={() => updateDivider(block.id, { align: 'center' })}
                title="Align Center"
              >
                <AlignCenter size={12} />
              </button>
              <button
                type="button"
                className={block.align === 'right' ? 'active' : ''}
                onClick={() => updateDivider(block.id, { align: 'right' })}
                title="Align Right"
              >
                <AlignRight size={12} />
              </button>

              <button
                type="button"
                onClick={() => duplicateBlock(block.id)}
                title="Duplicate Divider"
              >
                <Copy size={12} />
              </button>
              <button
                type="button"
                className="danger"
                onClick={() => deleteBlock(block.id)}
                title="Remove Divider"
              >
                <Trash2 size={12} />
              </button>
            </div>
          )}
        </div>
      );
    }

    if (block.kind === 'opaque') {
      return (
        <div key={block.id} data-block-id={block.id} className="opaque-block-pill">
          <span>[{block.label} — preserved in DOCX export]</span>
        </div>
      );
    }

    if (block.kind === 'table') {
      return (
        <TableBlockEditor
          key={block.id}
          table={block}
          sectionId={sectionId}
          defaults={doc.defaults}
          readOnly={readOnly}
          onEditLinkRequest={onEditLinkRequest}
        />
      );
    }

    const showActions = !readOnly && !isHeading && selection.blockId === block.id;

    const handleBlockSelectModifier = (e: React.MouseEvent) => {
      if (readOnly) return;
      if (e.ctrlKey || e.metaKey) {
        e.preventDefault();
        const cur = selection.selectedBlockIds.length
          ? selection.selectedBlockIds
          : selection.blockId
            ? [selection.blockId]
            : [];
        const exists = cur.includes(block.id);
        const nextIds = exists ? cur.filter((id) => id !== block.id) : [...cur, block.id];
        setSelection({
          blockId: nextIds[nextIds.length - 1] || null,
          sectionId,
          selectedBlockIds: nextIds,
          selectAll: false,
        });
      } else if (e.shiftKey && selection.blockId) {
        e.preventDefault();
        const allIds: string[] = [];
        for (const s of doc.sections) {
          if (!s.visible) continue;
          if (s.headingBlock) allIds.push(s.headingBlock.id);
          for (const b of s.blocks) {
            if (b.kind === 'paragraph') allIds.push(b.id);
          }
        }
        const a = allIds.indexOf(selection.blockId);
        const b = allIds.indexOf(block.id);
        if (a >= 0 && b >= 0) {
          const [lo, hi] = a <= b ? [a, b] : [b, a];
          setSelection({
            blockId: block.id,
            sectionId,
            selectedBlockIds: allIds.slice(lo, hi + 1),
            selectAll: false,
          });
        }
      }
    };

    return (
      <div key={block.id} className="block-host" onMouseDownCapture={handleBlockSelectModifier}>
        <RichBlockEditor
          block={block}
          sectionId={sectionId}
          location={isHeading ? 'heading' : 'section'}
          defaults={doc.defaults}
          readOnly={readOnly}
          onEnterSplit={handleEnterSplit}
          onBackspaceEmpty={handleBackspaceEmpty}
          onIndentChange={handleIndentChange}
          onEditLinkRequest={onEditLinkRequest}
        />
        {showActions && (
          <div className="block-floating-actions" contentEditable={false}>
            <button type="button" onClick={() => duplicateBlock(block.id)} title="Duplicate line">
              <Copy size={12} />
            </button>
            <button type="button" onClick={() => deleteBlock(block.id)} title="Delete line" className="danger">
              <Trash2 size={12} />
            </button>
          </div>
        )}
      </div>
    );
  };

  return (
    <div ref={containerRef} className="workspace-scroll" onScroll={handleScroll}>
      <div className="pages-stack">
        {pages.map((page) => (
          <div
            key={page.pageNumber}
            className="resume-page-wrapper"
            data-page-number={page.pageNumber}
            style={{
              width: `${pageWidthPx * zoom}px`,
              height: `${pageHeightPx * zoom}px`,
            }}
          >
            {!readOnly && page.pageNumber === 1 && (
              <>
                <HorizontalRuler page={doc.page} zoom={zoom} />
                <VerticalRuler page={doc.page} zoom={zoom} />
              </>
            )}
            <div
              className={`resume-page ${readOnly ? 'preview-mode' : 'edit-mode'}`}
              data-page-index={page.pageNumber}
              style={{
                width: `${pageWidthPx}px`,
                height: `${pageHeightPx}px`,
                transform: `scale(${zoom})`,
                transformOrigin: 'top left',
                paddingTop: `${padTopPx}px`,
                paddingRight: `${padRightPx}px`,
                paddingBottom: `${padBottomPx}px`,
                paddingLeft: `${padLeftPx}px`,
                fontFamily: `"${doc.defaults.fontFamily}", "Segoe UI", Arial, sans-serif`,
                fontSize: `${ptToPx(doc.defaults.fontSizePt)}px`,
                color: doc.defaults.color,
              }}
            >
              {/* Header Zone */}
              {doc.header.enabled && (
                <div
                  className="resume-header-zone"
                  style={{
                    position: 'absolute',
                    top: `${ptToPx(doc.page.headerPt)}px`,
                    left: `${padLeftPx}px`,
                    right: `${padRightPx}px`,
                  }}
                >
                  {doc.header.blocks.map((hb) => (
                    <RichBlockEditor
                      key={hb.id}
                      block={hb}
                      sectionId="header"
                      location="header"
                      defaults={doc.defaults}
                      readOnly={readOnly}
                      onEditLinkRequest={onEditLinkRequest}
                    />
                  ))}
                </div>
              )}

              {/* Body Content */}
              <div className="resume-page-body">
                {page.items.map((item, idx) => {
                  const nextItem = page.items[idx + 1];
                  const isLastInSection =
                    !readOnly &&
                    item.block.kind !== 'pageBreak' &&
                    (!nextItem || nextItem.sectionId !== item.sectionId);

                  return (
                    <React.Fragment key={item.key}>
                      {renderBlock(item.block, item.sectionId, item.isHeading)}
                      {isLastInSection && (
                        <div className="section-inline-add">
                          <button
                            type="button"
                            onClick={() => handleAddParagraphToSection(item.sectionId)}
                            title="Add line / bullet to this section"
                          >
                            <Plus size={11} /> Add bullet
                          </button>
                          {!doc.sections.find((s) => s.id === item.sectionId)?.blocks.some((b) => b.kind === 'divider') && (
                            <button
                              type="button"
                              onClick={() => addDividerToSection(item.sectionId)}
                              title="Add editable divider line below section name"
                            >
                              <Minus size={11} /> Add divider
                            </button>
                          )}
                        </div>
                      )}
                    </React.Fragment>
                  );
                })}
              </div>

              {/* Footer Zone */}
              {(doc.footer.enabled || doc.footer.showPageNumbers) && (
                <div
                  className="resume-footer-zone"
                  style={{
                    position: 'absolute',
                    bottom: `${ptToPx(doc.page.footerPt)}px`,
                    left: `${padLeftPx}px`,
                    right: `${padRightPx}px`,
                    display: 'flex',
                    justifyContent: 'space-between',
                    alignItems: 'center',
                    gap: '12px',
                  }}
                >
                  <div style={{ flex: 1 }}>
                    {doc.footer.enabled &&
                      doc.footer.blocks.map((fb) => (
                        <RichBlockEditor
                          key={fb.id}
                          block={fb}
                          sectionId="footer"
                          location="footer"
                          defaults={doc.defaults}
                          readOnly={readOnly}
                          onEditLinkRequest={onEditLinkRequest}
                        />
                      ))}
                  </div>
                  {doc.footer.showPageNumbers && (
                    <div
                      className="resume-page-number"
                      style={{
                        fontSize: `${ptToPx(8.5)}px`,
                        color: '#6B7280',
                        marginLeft: doc.footer.pageNumberPosition === 'right' ? 'auto' : undefined,
                      }}
                    >
                      Page {page.pageNumber} of {pages.length}
                    </div>
                  )}
                </div>
              )}
            </div>
            <div className="page-badge">
              Page {page.pageNumber} of {pages.length}
            </div>
          </div>
        ))}
      </div>
    </div>
  );
};
