import React from 'react';
import { DocumentDefaults, InlineRun, ParagraphBlock, TableBlock, TableCellBorders } from '../types/document';
import { ptToPx } from '../utils/documentHelpers';
import { createId } from '../utils/id';
import { useDocumentStore } from '../store/documentStore';
import { RichBlockEditor } from './RichBlockEditor';

interface TableBlockEditorProps {
  table: TableBlock;
  sectionId: string;
  defaults: DocumentDefaults;
  readOnly: boolean;
  onEditLinkRequest?: (blockId: string, runId?: string, url?: string, text?: string) => void;
}

function borderCss(edge?: { color: string; sizePt: number; style: string }): string | undefined {
  if (!edge || edge.style === 'none' || edge.sizePt <= 0) return 'none';
  const style = edge.style === 'dashed' ? 'dashed' : edge.style === 'dotted' ? 'dotted' : edge.style === 'double' ? 'double' : 'solid';
  return `${Math.max(0.75, ptToPx(edge.sizePt))}px ${style} ${edge.color}`;
}

function cellBorderStyle(borders?: TableCellBorders): React.CSSProperties {
  if (!borders) return {};
  return {
    borderTop: borderCss(borders.top),
    borderRight: borderCss(borders.right),
    borderBottom: borderCss(borders.bottom),
    borderLeft: borderCss(borders.left),
  };
}

export const TableBlockEditor: React.FC<TableBlockEditorProps> = ({
  table,
  sectionId,
  defaults,
  readOnly,
  onEditLinkRequest,
}) => {
  const { mutateRaw } = useDocumentStore();

  const totalWidthPt = table.colWidthsPt.reduce((a, b) => a + b, 0);

  const handleCellEnterSplit = (cellId: string, blockId: string, beforeRuns: InlineRun[], afterRuns: InlineRun[]) => {
    mutateRaw((draft) => {
      for (const sec of draft.sections) {
        for (const blk of sec.blocks) {
          if (blk.id === table.id && blk.kind === 'table') {
            for (const row of blk.rows) {
              const cell = row.cells.find((c) => c.id === cellId);
              if (!cell) continue;
              const idx = cell.blocks.findIndex((p) => p.id === blockId);
              if (idx < 0) continue;
              const orig = cell.blocks[idx];
              orig.runs = beforeRuns;
              const isEmptyList =
                (orig.style.listType === 'bullet' || orig.style.listType === 'numbered') &&
                beforeRuns.every((r) => r.text.trim() === '');
              if (isEmptyList) {
                orig.style.listType = 'none';
                orig.style.indentLeftPt = undefined;
                orig.style.indentHangingPt = undefined;
                return;
              }
              const nextP: ParagraphBlock = {
                id: createId('p'),
                kind: 'paragraph',
                role: orig.role,
                style: { ...orig.style, spaceBeforePt: 0 },
                runs: afterRuns,
              };
              cell.blocks.splice(idx + 1, 0, nextP);
              setTimeout(() => {
                const target = document.querySelector(`[data-block-id="${nextP.id}"] .resume-editable`) as HTMLElement | null;
                target?.focus();
              }, 20);
              return;
            }
          }
        }
      }
    }, true);
  };

  const handleCellBackspaceEmpty = (cellId: string, blockId: string) => {
    mutateRaw((draft) => {
      for (const sec of draft.sections) {
        for (const blk of sec.blocks) {
          if (blk.id === table.id && blk.kind === 'table') {
            for (const row of blk.rows) {
              const cell = row.cells.find((c) => c.id === cellId);
              if (!cell) continue;
              const idx = cell.blocks.findIndex((p) => p.id === blockId);
              if (idx < 0) continue;
              const target = cell.blocks[idx];
              if (target.style.listType === 'bullet' || target.style.listType === 'numbered') {
                target.style.listType = 'none';
                target.style.indentLeftPt = undefined;
                target.style.indentHangingPt = undefined;
                return;
              }
              if (cell.blocks.length > 1) {
                const prevId = cell.blocks[Math.max(0, idx - 1)].id;
                cell.blocks.splice(idx, 1);
                setTimeout(() => {
                  const prevEl = document.querySelector(`[data-block-id="${prevId}"] .resume-editable`) as HTMLElement | null;
                  prevEl?.focus();
                }, 20);
              }
              return;
            }
          }
        }
      }
    }, true);
  };

  const handleCellIndentChange = (cellId: string, blockId: string, deltaPt: number) => {
    mutateRaw((draft) => {
      for (const sec of draft.sections) {
        for (const blk of sec.blocks) {
          if (blk.id === table.id && blk.kind === 'table') {
            for (const row of blk.rows) {
              const cell = row.cells.find((c) => c.id === cellId);
              const p = cell?.blocks.find((x) => x.id === blockId);
              if (p) {
                p.style.indentLeftPt = Math.max(0, Math.min(120, (p.style.indentLeftPt || 18) + deltaPt));
                return;
              }
            }
          }
        }
      }
    });
  };

  return (
    <div data-block-id={table.id} data-block-kind="table" className="resume-table-wrap" style={{ margin: '4px 0' }}>
      <table
        style={{
          width: '100%',
          borderCollapse: 'collapse',
          tableLayout: 'fixed',
        }}
      >
        {table.colWidthsPt.length > 0 && totalWidthPt > 0 && (
          <colgroup>
            {table.colWidthsPt.map((w, idx) => (
              <col key={idx} style={{ width: `${(w / totalWidthPt) * 100}%` }} />
            ))}
          </colgroup>
        )}
        <tbody>
          {table.rows.map((row) => (
            <tr key={row.id}>
              {row.cells.map((cell) => {
                if (cell.vMergeContinue) return null;
                return (
                  <td
                    key={cell.id}
                    colSpan={cell.colSpan}
                    rowSpan={cell.rowSpan}
                    style={{
                      verticalAlign: cell.verticalAlign === 'center' ? 'middle' : cell.verticalAlign === 'bottom' ? 'bottom' : 'top',
                      backgroundColor: cell.backgroundColor || 'transparent',
                      paddingTop: `${ptToPx(cell.paddingTopPt ?? 3)}px`,
                      paddingRight: `${ptToPx(cell.paddingRightPt ?? 6)}px`,
                      paddingBottom: `${ptToPx(cell.paddingBottomPt ?? 3)}px`,
                      paddingLeft: `${ptToPx(cell.paddingLeftPt ?? 6)}px`,
                      ...cellBorderStyle(cell.borders || table.borders),
                      outline: readOnly ? 'none' : '1px dashed rgba(148, 163, 184, 0.25)',
                    }}
                  >
                    {cell.blocks.map((p) => (
                      <RichBlockEditor
                        key={p.id}
                        block={p}
                        sectionId={sectionId}
                        location="table"
                        defaults={defaults}
                        readOnly={readOnly}
                        onEnterSplit={(bId, bRuns, aRuns) => handleCellEnterSplit(cell.id, bId, bRuns, aRuns)}
                        onBackspaceEmpty={(bId) => handleCellBackspaceEmpty(cell.id, bId)}
                        onIndentChange={(bId, d) => handleCellIndentChange(cell.id, bId, d)}
                        onEditLinkRequest={onEditLinkRequest}
                      />
                    ))}
                  </td>
                );
              })}
            </tr>
          ))}
        </tbody>
      </table>
    </div>
  );
};
