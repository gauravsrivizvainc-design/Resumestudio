import React, { createContext, useCallback, useContext, useEffect, useReducer, useRef, useState } from 'react';
import {
  BlockNode,
  DividerBlock,
  DocumentDefaults,
  HeaderFooterArea,
  PageDimensions,
  ParagraphBlock,
  ResumeDocument,
  RunStyle,
} from '../types/document';
import {
  cloneDocument,
  cloneSection,
  computeNumberedListIndices,
  createDefaultSectionBlocks,
  createDividerBlock,
  createParagraphBlock,
  findParagraphById,
  mergeAdjacentRuns,
} from '../utils/documentHelpers';
import { createId } from '../utils/id';
import { clearStoredDocument, loadDocumentFromStorage, saveDocumentToStorage } from '../utils/storage';

export interface SelectionState {
  blockId: string | null;
  selectedBlockIds: string[];
  sectionId: string | null;
  location: 'section' | 'heading' | 'table' | 'header' | 'footer' | null;
  startOffset: number;
  endOffset: number;
  selectedText: string;
  activeLinkUrl?: string;
  activeRunId?: string;
  selectAll?: boolean;
}

export type EditorMode = 'edit' | 'preview';
export type ZoomMode = 'custom' | 'fit-width' | 'fit-page';

interface HistoryState {
  doc: ResumeDocument | null;
  originalDoc: ResumeDocument | null;
  past: ResumeDocument[];
  future: ResumeDocument[];
  lastCoalesceKey: string | null;
  lastCoalesceTime: number;
}

type Action =
  | { type: 'LOAD_DOC'; doc: ResumeDocument; isInitialOriginal?: boolean }
  | { type: 'CLOSE_DOC' }
  | { type: 'RESET_TO_ORIGINAL' }
  | { type: 'MUTATE_DOC'; updater: (draft: ResumeDocument) => void; coalesceKey?: string; structural?: boolean }
  | { type: 'UNDO' }
  | { type: 'REDO' };

const MAX_HISTORY = 80;

function historyReducer(state: HistoryState, action: Action): HistoryState {
  switch (action.type) {
    case 'LOAD_DOC': {
      const cloned = cloneDocument(action.doc);
      computeNumberedListIndices(cloned);
      return {
        doc: cloned,
        originalDoc: action.isInitialOriginal !== false ? cloneDocument(cloned) : state.originalDoc,
        past: [],
        future: [],
        lastCoalesceKey: null,
        lastCoalesceTime: 0,
      };
    }
    case 'CLOSE_DOC':
      return {
        doc: null,
        originalDoc: null,
        past: [],
        future: [],
        lastCoalesceKey: null,
        lastCoalesceTime: 0,
      };
    case 'RESET_TO_ORIGINAL': {
      if (!state.originalDoc || !state.doc) return state;
      const restored = cloneDocument(state.originalDoc);
      restored.lastModified = Date.now();
      computeNumberedListIndices(restored);
      return {
        ...state,
        past: [...state.past.slice(-(MAX_HISTORY - 1)), cloneDocument(state.doc)],
        future: [],
        doc: restored,
        lastCoalesceKey: null,
        lastCoalesceTime: 0,
      };
    }
    case 'MUTATE_DOC': {
      if (!state.doc) return state;
      const now = Date.now();
      const canCoalesce =
        Boolean(action.coalesceKey) &&
        action.coalesceKey === state.lastCoalesceKey &&
        now - state.lastCoalesceTime < 1200;

      const snapshot = canCoalesce ? state.past : [...state.past.slice(-(MAX_HISTORY - 1)), cloneDocument(state.doc)];
      const draft = cloneDocument(state.doc);
      action.updater(draft);
      draft.lastModified = now;
      if (action.structural && draft.docxMeta) {
        draft.docxMeta.hasStructuralChanges = true;
      }
      computeNumberedListIndices(draft);

      return {
        ...state,
        doc: draft,
        past: snapshot,
        future: [],
        lastCoalesceKey: action.coalesceKey || null,
        lastCoalesceTime: now,
      };
    }
    case 'UNDO': {
      if (!state.doc || state.past.length === 0) return state;
      const previous = state.past[state.past.length - 1];
      const newPast = state.past.slice(0, -1);
      return {
        ...state,
        doc: previous,
        past: newPast,
        future: [cloneDocument(state.doc), ...state.future.slice(0, MAX_HISTORY - 1)],
        lastCoalesceKey: null,
        lastCoalesceTime: 0,
      };
    }
    case 'REDO': {
      if (!state.doc || state.future.length === 0) return state;
      const next = state.future[0];
      const newFuture = state.future.slice(1);
      return {
        ...state,
        doc: next,
        past: [...state.past.slice(-(MAX_HISTORY - 1)), cloneDocument(state.doc)],
        future: newFuture,
        lastCoalesceKey: null,
        lastCoalesceTime: 0,
      };
    }
    default:
      return state;
  }
}

interface DocumentContextValue {
  doc: ResumeDocument | null;
  canUndo: boolean;
  canRedo: boolean;
  hasOriginal: boolean;
  saveStatus: 'saved' | 'saving' | 'idle';
  mode: EditorMode;
  setMode: (mode: EditorMode) => void;
  zoom: number;
  zoomMode: ZoomMode;
  setZoom: (zoom: number, mode?: ZoomMode) => void;
  selection: SelectionState;
  setSelection: (sel: Partial<SelectionState>) => void;
  selectAllDocument: () => void;
  currentPage: number;
  totalPages: number;
  setCurrentPage: (p: number) => void;
  setTotalPages: (total: number) => void;
  loadDocument: (doc: ResumeDocument) => void;
  closeDocument: () => void;
  resetToOriginal: () => void;
  undo: () => void;
  redo: () => void;
  renameFile: (name: string) => void;
  updatePageSettings: (patch: Partial<PageDimensions>) => void;
  updateDefaults: (patch: Partial<DocumentDefaults>) => void;
  updateHeaderFooter: (area: 'header' | 'footer', patch: Partial<HeaderFooterArea>) => void;
  addSection: (title: string, afterSectionId?: string) => string;
  renameSection: (sectionId: string, newTitle: string) => void;
  toggleSectionVisibility: (sectionId: string) => void;
  duplicateSection: (sectionId: string) => void;
  deleteSection: (sectionId: string) => void;
  reorderSections: (fromIndex: number, toIndex: number) => void;
  addBlockToSection: (sectionId: string, block: BlockNode, afterBlockId?: string) => void;
  deleteBlock: (blockId: string) => void;
  duplicateBlock: (blockId: string) => void;
  moveBlock: (sectionId: string, blockId: string, direction: -1 | 1) => void;
  updateParagraphRuns: (blockId: string, runs: ParagraphBlock['runs'], coalesce?: boolean) => void;
  applyRunStyleToSelection: (stylePatch: Partial<RunStyle>, toggleKeys?: Array<'bold' | 'italic' | 'underline' | 'allCaps'>) => void;
  applyParagraphStyle: (blockId: string, stylePatch: Partial<ParagraphBlock['style']>) => void;
  setHyperlinkOnSelection: (url: string, displayText?: string) => void;
  removeHyperlinkOnSelection: () => void;
  updateHyperlinkByRunId: (blockId: string, runId: string, newUrl: string, newText?: string) => void;
  deleteHyperlinkByRunId: (blockId: string, runId: string) => void;
  insertPageBreakAfter: (blockId: string) => void;
  insertDividerAfter: (blockId: string) => void;
  addDividerToSection: (sectionId: string) => void;
  updateDivider: (blockId: string, patch: Partial<DividerBlock>) => void;
  setAllSectionDividers: (enabled: boolean) => void;
  mutateRaw: (updater: (draft: ResumeDocument) => void, structural?: boolean) => void;
}

const DocumentContext = createContext<DocumentContextValue | null>(null);

export const DocumentProvider: React.FC<{ children: React.ReactNode }> = ({ children }) => {
  const [state, dispatch] = useReducer(historyReducer, {
    doc: null,
    originalDoc: null,
    past: [],
    future: [],
    lastCoalesceKey: null,
    lastCoalesceTime: 0,
  });

  const [mode, setMode] = useState<EditorMode>('edit');
  const [zoom, setZoomVal] = useState<number>(1);
  const [zoomMode, setZoomMode] = useState<ZoomMode>('fit-width');
  const [saveStatus, setSaveStatus] = useState<'saved' | 'saving' | 'idle'>('idle');
  const [currentPage, setCurrentPage] = useState<number>(1);
  const [totalPages, setTotalPages] = useState<number>(1);
  const [selection, setSelectionState] = useState<SelectionState>({
    blockId: null,
    selectedBlockIds: [],
    sectionId: null,
    location: null,
    startOffset: 0,
    endOffset: 0,
    selectedText: '',
  });

  const autosaveTimer = useRef<number | null>(null);

  // Restore autosaved doc on initial mount
  useEffect(() => {
    const saved = loadDocumentFromStorage();
    if (saved) {
      dispatch({ type: 'LOAD_DOC', doc: saved, isInitialOriginal: true });
      setSaveStatus('saved');
    }
  }, []);

  // Debounced autosave
  useEffect(() => {
    if (!state.doc) return;
    setSaveStatus('saving');
    if (autosaveTimer.current) window.clearTimeout(autosaveTimer.current);
    autosaveTimer.current = window.setTimeout(() => {
      if (state.doc) {
        saveDocumentToStorage(state.doc);
        setSaveStatus('saved');
      }
    }, 500);
    return () => {
      if (autosaveTimer.current) window.clearTimeout(autosaveTimer.current);
    };
  }, [state.doc]);

  const setZoom = useCallback((z: number, m: ZoomMode = 'custom') => {
    setZoomVal(Math.min(2, Math.max(0.4, z)));
    setZoomMode(m);
  }, []);

  const setSelection = useCallback((sel: Partial<SelectionState>) => {
    setSelectionState((prev) => ({
      ...prev,
      ...sel,
      selectedBlockIds:
        sel.selectedBlockIds !== undefined
          ? sel.selectedBlockIds
          : sel.blockId
            ? [sel.blockId]
            : prev.selectedBlockIds,
      selectAll: sel.selectAll ?? false,
    }));
  }, []);

  const selectAllDocument = useCallback(() => {
    setSelectionState((prev) => ({
      ...prev,
      selectAll: !prev.selectAll,
      selectedBlockIds: [],
    }));
  }, []);

  const loadDocument = useCallback((doc: ResumeDocument) => {
    dispatch({ type: 'LOAD_DOC', doc, isInitialOriginal: true });
    setCurrentPage(1);
    setSelectionState({
      blockId: null,
      selectedBlockIds: [],
      sectionId: null,
      location: null,
      startOffset: 0,
      endOffset: 0,
      selectedText: '',
    });
  }, []);

  const closeDocument = useCallback(() => {
    clearStoredDocument();
    dispatch({ type: 'CLOSE_DOC' });
    setSaveStatus('idle');
  }, []);

  const resetToOriginal = useCallback(() => {
    dispatch({ type: 'RESET_TO_ORIGINAL' });
  }, []);

  const undo = useCallback(() => dispatch({ type: 'UNDO' }), []);
  const redo = useCallback(() => dispatch({ type: 'REDO' }), []);

  const renameFile = useCallback((name: string) => {
    dispatch({
      type: 'MUTATE_DOC',
      coalesceKey: 'renameFile',
      updater: (d) => {
        d.fileName = name;
      },
    });
  }, []);

  const updatePageSettings = useCallback((patch: Partial<PageDimensions>) => {
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        d.page = { ...d.page, ...patch };
      },
    });
  }, []);

  const updateDefaults = useCallback((patch: Partial<DocumentDefaults>) => {
    dispatch({
      type: 'MUTATE_DOC',
      updater: (d) => {
        d.defaults = { ...d.defaults, ...patch };
      },
    });
  }, []);

  const updateHeaderFooter = useCallback((area: 'header' | 'footer', patch: Partial<HeaderFooterArea>) => {
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        d[area] = { ...d[area], ...patch };
        if (patch.enabled && d[area].blocks.length === 0) {
          d[area].blocks = [
            createParagraphBlock(
              area === 'header' ? 'Resume — Confidential' : 'Available upon request',
              { align: area === 'header' ? 'right' : 'left', spaceAfterPt: 0 },
              { fontSizePt: 8.5, color: '#6B7280', fontFamily: d.defaults.fontFamily }
            ),
          ];
        }
      },
    });
  }, []);

  const addSection = useCallback(
    (title: string, afterSectionId?: string): string => {
      const defaults = state.doc?.defaults || {
        fontFamily: 'Calibri',
        fontSizePt: 10.5,
        color: '#1F2937',
        lineHeight: 1.2,
        spaceAfterPt: 4,
        accentColor: '#1E3A5F',
      };
      const newSec = createDefaultSectionBlocks(title, defaults);
      dispatch({
        type: 'MUTATE_DOC',
        structural: true,
        updater: (d) => {
          if (afterSectionId) {
            const idx = d.sections.findIndex((s) => s.id === afterSectionId);
            if (idx >= 0) {
              d.sections.splice(idx + 1, 0, newSec);
              return;
            }
          }
          d.sections.push(newSec);
        },
      });
      return newSec.id;
    },
    [state.doc?.defaults]
  );

  const renameSection = useCallback((sectionId: string, newTitle: string) => {
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        const sec = d.sections.find((s) => s.id === sectionId);
        if (!sec) return;
        sec.title = newTitle;
        if (sec.headingBlock) {
          const firstStyle = sec.headingBlock.runs[0]?.style || {};
          sec.headingBlock.runs = [{ id: createId('run'), kind: 'text', text: newTitle, style: { ...firstStyle } }];
        }
      },
    });
  }, []);

  const toggleSectionVisibility = useCallback((sectionId: string) => {
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        const sec = d.sections.find((s) => s.id === sectionId);
        if (sec) sec.visible = !sec.visible;
      },
    });
  }, []);

  const duplicateSection = useCallback((sectionId: string) => {
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        const idx = d.sections.findIndex((s) => s.id === sectionId);
        if (idx < 0) return;
        const copy = cloneSection(d.sections[idx], true);
        copy.title = `${copy.title} (Copy)`;
        if (copy.headingBlock && copy.headingBlock.runs[0]) {
          copy.headingBlock.runs[0].text = copy.title;
        }
        d.sections.splice(idx + 1, 0, copy);
      },
    });
  }, []);

  const deleteSection = useCallback((sectionId: string) => {
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        d.sections = d.sections.filter((s) => s.id !== sectionId);
      },
    });
  }, []);

  const reorderSections = useCallback((fromIndex: number, toIndex: number) => {
    if (fromIndex === toIndex) return;
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        if (fromIndex < 0 || fromIndex >= d.sections.length || toIndex < 0 || toIndex >= d.sections.length) return;
        const [moved] = d.sections.splice(fromIndex, 1);
        d.sections.splice(toIndex, 0, moved);
      },
    });
  }, []);

  const addBlockToSection = useCallback((sectionId: string, block: BlockNode, afterBlockId?: string) => {
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        const sec = d.sections.find((s) => s.id === sectionId);
        if (!sec) return;
        if (afterBlockId) {
          const idx = sec.blocks.findIndex((b) => b.id === afterBlockId);
          if (idx >= 0) {
            sec.blocks.splice(idx + 1, 0, block);
            return;
          }
        }
        sec.blocks.push(block);
      },
    });
  }, []);

  const deleteBlock = useCallback((blockId: string) => {
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        for (const sec of d.sections) {
          const idx = sec.blocks.findIndex((b) => b.id === blockId);
          if (idx >= 0) {
            sec.blocks.splice(idx, 1);
            return;
          }
          for (const blk of sec.blocks) {
            if (blk.kind === 'table') {
              for (const row of blk.rows) {
                for (const cell of row.cells) {
                  const cIdx = cell.blocks.findIndex((p) => p.id === blockId);
                  if (cIdx >= 0 && cell.blocks.length > 1) {
                    cell.blocks.splice(cIdx, 1);
                    return;
                  }
                }
              }
            }
          }
        }
      },
    });
  }, []);

  const duplicateBlock = useCallback((blockId: string) => {
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        for (const sec of d.sections) {
          const idx = sec.blocks.findIndex((b) => b.id === blockId);
          if (idx >= 0) {
            const orig = sec.blocks[idx];
            if (orig.kind === 'paragraph') {
              sec.blocks.splice(idx + 1, 0, {
                ...orig,
                id: createId('p'),
                runs: orig.runs.map((r) => ({ ...r, id: createId('run'), style: { ...r.style } })),
                style: { ...orig.style },
              });
            } else if (orig.kind === 'divider') {
              sec.blocks.splice(idx + 1, 0, { ...orig, id: createId('div') });
            }
            return;
          }
        }
      },
    });
  }, []);

  const moveBlock = useCallback((sectionId: string, blockId: string, direction: -1 | 1) => {
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        const sec = d.sections.find((s) => s.id === sectionId);
        if (!sec) return;
        const idx = sec.blocks.findIndex((b) => b.id === blockId);
        const target = idx + direction;
        if (idx < 0 || target < 0 || target >= sec.blocks.length) return;
        const [item] = sec.blocks.splice(idx, 1);
        sec.blocks.splice(target, 0, item);
      },
    });
  }, []);

  const updateParagraphRuns = useCallback((blockId: string, runs: ParagraphBlock['runs'], coalesce = true) => {
    dispatch({
      type: 'MUTATE_DOC',
      coalesceKey: coalesce ? `edit_${blockId}` : undefined,
      updater: (d) => {
        const found = findParagraphById(d, blockId);
        if (!found) return;
        found.paragraph.runs = mergeAdjacentRuns(runs);
        if (found.location === 'heading' && found.section) {
          const text = found.paragraph.runs.map((r) => r.text).join('').trim();
          if (text) found.section.title = text;
        }
      },
    });
  }, []);

  const applyRunStyleToSelection = useCallback(
    (stylePatch: Partial<RunStyle>, toggleKeys?: Array<'bold' | 'italic' | 'underline' | 'allCaps'>) => {
      if (selection.selectAll || selection.selectedBlockIds.length > 1) {
        const targetIds = selection.selectAll ? null : new Set(selection.selectedBlockIds);
        dispatch({
          type: 'MUTATE_DOC',
          updater: (d) => {
            const applyToPara = (p: ParagraphBlock) => {
              if (targetIds && !targetIds.has(p.id)) return;
              const firstRun = p.runs.find((r) => r.kind === 'text');
              const toggleTargets: Partial<RunStyle> = {};
              if (toggleKeys && firstRun) {
                for (const k of toggleKeys) toggleTargets[k] = !firstRun.style[k];
              }
              p.runs = p.runs.map((r) =>
                r.kind === 'text' ? { ...r, style: { ...r.style, ...stylePatch, ...toggleTargets } } : r
              );
            };
            for (const sec of d.sections) {
              if (!sec.visible) continue;
              if (sec.headingBlock) applyToPara(sec.headingBlock);
              for (const b of sec.blocks) {
                if (b.kind === 'paragraph') applyToPara(b);
                else if (b.kind === 'table') {
                  for (const r of b.rows) for (const c of r.cells) for (const p of c.blocks) applyToPara(p);
                }
              }
            }
          },
        });
        return;
      }

      if (!selection.blockId) return;
      const targetBlockId = selection.blockId;
      const start = Math.min(selection.startOffset, selection.endOffset);
      const end = Math.max(selection.startOffset, selection.endOffset);

      dispatch({
        type: 'MUTATE_DOC',
        updater: (d) => {
          const found = findParagraphById(d, targetBlockId);
          if (!found) return;
          const p = found.paragraph;
          const hasRange = end > start;

          const computeNextStyle = (cur: RunStyle): RunStyle => {
            const next: RunStyle = { ...cur, ...stylePatch };
            if (toggleKeys) {
              for (const k of toggleKeys) {
                next[k] = !cur[k];
              }
            }
            return next;
          };

          if (!hasRange) {
            // Apply to entire paragraph's runs
            // Determine toggle baseline from first text run
            const firstRun = p.runs.find((r) => r.kind === 'text');
            const toggleTargets: Partial<RunStyle> = {};
            if (toggleKeys && firstRun) {
              for (const k of toggleKeys) {
                toggleTargets[k] = !firstRun.style[k];
              }
            }
            p.runs = p.runs.map((r) =>
              r.kind === 'text' ? { ...r, style: { ...r.style, ...stylePatch, ...toggleTargets } } : r
            );
            return;
          }

          // Split runs across [start, end)
          const newRuns: ParagraphBlock['runs'] = [];
          let cursor = 0;

          // First determine toggle targets from first overlapping run
          let toggleTargets: Partial<RunStyle> = {};
          if (toggleKeys) {
            let scan = 0;
            for (const r of p.runs) {
              const len = r.kind === 'tab' ? 1 : r.kind === 'break' ? 1 : r.text.length;
              const rEnd = scan + len;
              if (r.kind === 'text' && rEnd > start && scan < end) {
                for (const k of toggleKeys) {
                  toggleTargets[k] = !r.style[k];
                }
                break;
              }
              scan = rEnd;
            }
          }

          for (const r of p.runs) {
            const len = r.kind === 'tab' ? 1 : r.kind === 'break' ? 1 : r.text.length;
            const rStart = cursor;
            const rEnd = cursor + len;
            cursor = rEnd;

            if (r.kind !== 'text' || rEnd <= start || rStart >= end) {
              newRuns.push(r);
              continue;
            }

            const sliceStart = Math.max(0, start - rStart);
            const sliceEnd = Math.min(len, end - rStart);

            if (sliceStart > 0) {
              newRuns.push({
                ...r,
                id: createId('run'),
                text: r.text.slice(0, sliceStart),
                style: { ...r.style },
              });
            }
            const midStyle = toggleKeys ? { ...r.style, ...stylePatch, ...toggleTargets } : computeNextStyle(r.style);
            newRuns.push({
              ...r,
              id: createId('run'),
              text: r.text.slice(sliceStart, sliceEnd),
              style: midStyle,
            });
            if (sliceEnd < len) {
              newRuns.push({
                ...r,
                id: createId('run'),
                text: r.text.slice(sliceEnd),
                style: { ...r.style },
              });
            }
          }
          p.runs = mergeAdjacentRuns(newRuns);
        },
      });
    },
    [selection.blockId, selection.startOffset, selection.endOffset]
  );

  const applyParagraphStyle = useCallback((blockId: string, stylePatch: Partial<ParagraphBlock['style']>) => {
    dispatch({
      type: 'MUTATE_DOC',
      updater: (d) => {
        const found = findParagraphById(d, blockId);
        if (!found) return;
        found.paragraph.style = { ...found.paragraph.style, ...stylePatch };
      },
    });
  }, []);

  const setHyperlinkOnSelection = useCallback(
    (url: string, displayText?: string) => {
      if (!selection.blockId) return;
      const targetBlockId = selection.blockId;
      const start = Math.min(selection.startOffset, selection.endOffset);
      const end = Math.max(selection.startOffset, selection.endOffset);

      dispatch({
        type: 'MUTATE_DOC',
        updater: (d) => {
          const found = findParagraphById(d, targetBlockId);
          if (!found) return;
          const p = found.paragraph;
          const cleanUrl = url.trim();
          if (!cleanUrl) return;

          if (end <= start) {
            // If cursor is inside an existing hyperlink run, update it; otherwise append new link run
            if (selection.activeRunId) {
              const targetRun = p.runs.find((r) => r.id === selection.activeRunId);
              if (targetRun && targetRun.hyperlink) {
                targetRun.hyperlink = { ...targetRun.hyperlink, url: cleanUrl };
                if (displayText && displayText.trim()) targetRun.text = displayText.trim();
                p.runs = mergeAdjacentRuns(p.runs);
                return;
              }
            }
            const linkText = (displayText && displayText.trim()) || cleanUrl;
            const hasContent = p.runs.some((r) => r.text.trim().length > 0);
            if (hasContent) {
              p.runs.push({ id: createId('run'), kind: 'text', text: '  ', style: { ...(p.runs[0]?.style || {}) } });
            }
            p.runs.push({
              id: createId('run'),
              kind: 'text',
              text: linkText,
              style: { ...(p.runs[0]?.style || {}), color: '#1155CC', underline: true },
              hyperlink: { url: cleanUrl },
            });
            p.runs = mergeAdjacentRuns(p.runs);
            return;
          }

          const newRuns: ParagraphBlock['runs'] = [];
          let cursor = 0;
          let insertedCustomText = false;

          for (const r of p.runs) {
            const len = r.kind === 'tab' ? 1 : r.kind === 'break' ? 1 : r.text.length;
            const rStart = cursor;
            const rEnd = cursor + len;
            cursor = rEnd;

            if (r.kind !== 'text' || rEnd <= start || rStart >= end) {
              newRuns.push(r);
              continue;
            }

            const sliceStart = Math.max(0, start - rStart);
            const sliceEnd = Math.min(len, end - rStart);

            if (sliceStart > 0) {
              newRuns.push({ ...r, id: createId('run'), text: r.text.slice(0, sliceStart), style: { ...r.style } });
            }
            if (!insertedCustomText) {
              const selectedSlice = displayText && displayText.trim() ? displayText : r.text.slice(sliceStart, sliceEnd);
              newRuns.push({
                ...r,
                id: createId('run'),
                text: selectedSlice,
                style: { ...r.style, color: r.style.color || '#1155CC', underline: true },
                hyperlink: { url: cleanUrl },
              });
              if (displayText && displayText.trim()) insertedCustomText = true;
            }
            if (sliceEnd < len) {
              newRuns.push({ ...r, id: createId('run'), text: r.text.slice(sliceEnd), style: { ...r.style } });
            }
          }
          p.runs = mergeAdjacentRuns(newRuns);
        },
      });
    },
    [selection.blockId, selection.startOffset, selection.endOffset, selection.activeRunId]
  );

  const removeHyperlinkOnSelection = useCallback(() => {
    if (!selection.blockId) return;
    const targetBlockId = selection.blockId;
    const start = Math.min(selection.startOffset, selection.endOffset);
    const end = Math.max(selection.startOffset, selection.endOffset);

    dispatch({
      type: 'MUTATE_DOC',
      updater: (d) => {
        const found = findParagraphById(d, targetBlockId);
        if (!found) return;
        const p = found.paragraph;
        if (selection.activeRunId && end <= start) {
          for (const r of p.runs) {
            if (r.id === selection.activeRunId) {
              delete r.hyperlink;
              if (r.style.color === '#1155CC') delete r.style.color;
              r.style.underline = false;
            }
          }
        } else {
          let cursor = 0;
          for (const r of p.runs) {
            const len = r.kind === 'tab' ? 1 : r.kind === 'break' ? 1 : r.text.length;
            const rStart = cursor;
            const rEnd = cursor + len;
            cursor = rEnd;
            if (end <= start || (rEnd > start && rStart < end)) {
              if (r.hyperlink) {
                delete r.hyperlink;
                if (r.style.color === '#1155CC') delete r.style.color;
                r.style.underline = false;
              }
            }
          }
        }
        p.runs = mergeAdjacentRuns(p.runs);
      },
    });
  }, [selection.blockId, selection.startOffset, selection.endOffset, selection.activeRunId]);

  const updateHyperlinkByRunId = useCallback((blockId: string, runId: string, newUrl: string, newText?: string) => {
    dispatch({
      type: 'MUTATE_DOC',
      updater: (d) => {
        const found = findParagraphById(d, blockId);
        if (!found) return;
        const run = found.paragraph.runs.find((r) => r.id === runId);
        if (!run) return;
        run.hyperlink = { ...run.hyperlink, url: newUrl.trim() };
        if (newText !== undefined) run.text = newText;
        run.style = { ...run.style, color: run.style.color || '#1155CC', underline: true };
        found.paragraph.runs = mergeAdjacentRuns(found.paragraph.runs);
      },
    });
  }, []);

  const deleteHyperlinkByRunId = useCallback((blockId: string, runId: string) => {
    dispatch({
      type: 'MUTATE_DOC',
      updater: (d) => {
        const found = findParagraphById(d, blockId);
        if (!found) return;
        const run = found.paragraph.runs.find((r) => r.id === runId);
        if (!run) return;
        delete run.hyperlink;
        if (run.style.color === '#1155CC') delete run.style.color;
        run.style.underline = false;
        found.paragraph.runs = mergeAdjacentRuns(found.paragraph.runs);
      },
    });
  }, []);

  const insertPageBreakAfter = useCallback((blockId: string) => {
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        for (const sec of d.sections) {
          const idx = sec.blocks.findIndex((b) => b.id === blockId);
          if (idx >= 0) {
            sec.blocks.splice(idx + 1, 0, { id: createId('pb'), kind: 'pageBreak' });
            return;
          }
        }
      },
    });
  }, []);

  const insertDividerAfter = useCallback((blockId: string) => {
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        const div = createDividerBlock({ color: '#CBD5E1' });
        for (const sec of d.sections) {
          if (sec.headingBlock?.id === blockId) {
            sec.blocks.unshift(div);
            return;
          }
          const idx = sec.blocks.findIndex((b) => b.id === blockId);
          if (idx >= 0) {
            sec.blocks.splice(idx + 1, 0, div);
            return;
          }
        }
      },
    });
  }, []);

  const addDividerToSection = useCallback((sectionId: string) => {
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        const sec = d.sections.find((s) => s.id === sectionId);
        if (!sec) return;
        const hasDivider = sec.blocks.some((b) => b.kind === 'divider');
        if (hasDivider) return;
        const div = createDividerBlock({
          color: sec.isHeaderGroup ? d.defaults.accentColor : d.defaults.accentColor || '#1E3A5F',
          thicknessPt: sec.isHeaderGroup ? 1.5 : 1,
          spaceBeforePt: 1,
          spaceAfterPt: 5,
        });
        if (sec.isHeaderGroup) {
          sec.blocks.push(div);
        } else {
          // Place just below the section name (headingBlock)
          sec.blocks.unshift(div);
        }
      },
    });
  }, []);

  const updateDivider = useCallback((blockId: string, patch: Partial<DividerBlock>) => {
    dispatch({
      type: 'MUTATE_DOC',
      coalesceKey: `div_${blockId}`,
      updater: (d) => {
        for (const sec of d.sections) {
          const blk = sec.blocks.find((b) => b.id === blockId);
          if (blk && blk.kind === 'divider') {
            Object.assign(blk, patch);
            return;
          }
        }
      },
    });
  }, []);

  const setAllSectionDividers = useCallback((enabled: boolean) => {
    dispatch({
      type: 'MUTATE_DOC',
      structural: true,
      updater: (d) => {
        for (const sec of d.sections) {
          if (enabled) {
            const hasDivider = sec.blocks.some((b) => b.kind === 'divider');
            if (!hasDivider) {
              const div = createDividerBlock({
                color: d.defaults.accentColor || '#1E3A5F',
                thicknessPt: sec.isHeaderGroup ? 1.5 : 1,
                spaceBeforePt: 1,
                spaceAfterPt: 5,
              });
              if (sec.isHeaderGroup) {
                sec.blocks.push(div);
              } else {
                sec.blocks.unshift(div);
              }
            }
          } else {
            sec.blocks = sec.blocks.filter((b) => b.kind !== 'divider');
          }
        }
      },
    });
  }, []);

  const mutateRaw = useCallback((updater: (draft: ResumeDocument) => void, structural = false) => {
    dispatch({ type: 'MUTATE_DOC', updater, structural });
  }, []);

  return (
    <DocumentContext.Provider
      value={{
        doc: state.doc,
        canUndo: state.past.length > 0,
        canRedo: state.future.length > 0,
        hasOriginal: Boolean(state.originalDoc),
        saveStatus,
        mode,
        setMode,
        zoom,
        zoomMode,
        setZoom,
        selection,
        setSelection,
        selectAllDocument,
        currentPage,
        totalPages,
        setCurrentPage,
        setTotalPages,
        loadDocument,
        closeDocument,
        resetToOriginal,
        undo,
        redo,
        renameFile,
        updatePageSettings,
        updateDefaults,
        updateHeaderFooter,
        addSection,
        renameSection,
        toggleSectionVisibility,
        duplicateSection,
        deleteSection,
        reorderSections,
        addBlockToSection,
        deleteBlock,
        duplicateBlock,
        moveBlock,
        updateParagraphRuns,
        applyRunStyleToSelection,
        applyParagraphStyle,
        setHyperlinkOnSelection,
        removeHyperlinkOnSelection,
        updateHyperlinkByRunId,
        deleteHyperlinkByRunId,
        insertPageBreakAfter,
        insertDividerAfter,
        addDividerToSection,
        updateDivider,
        setAllSectionDividers,
        mutateRaw,
      }}
    >
      {children}
    </DocumentContext.Provider>
  );
};

export function useDocumentStore(): DocumentContextValue {
  const ctx = useContext(DocumentContext);
  if (!ctx) throw new Error('useDocumentStore must be used inside DocumentProvider');
  return ctx;
}
