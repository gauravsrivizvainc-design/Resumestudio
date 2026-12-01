import { useCallback, useEffect, useRef, useState } from 'react';
import { DocumentProvider, useDocumentStore } from './store/documentStore';
import { TopBar } from './components/TopBar';
import { FormatToolbar } from './components/FormatToolbar';
import { LeftSidebar } from './components/LeftSidebar';
import { RightSidebar } from './components/RightSidebar';
import { WorkspaceCanvas } from './components/WorkspaceCanvas';
import { UploadScreen } from './components/UploadScreen';
import { LinkModal } from './components/LinkModal';
import { downloadDocxFile } from './engine/docx/docxExporter';
import { downloadPdfFile } from './engine/pdf/pdfExporter';

interface LinkModalState {
  open: boolean;
  blockId?: string;
  runId?: string;
  url?: string;
  text?: string;
}

/** Inner component — must be rendered inside DocumentProvider */
function AppInner() {
  const {
    doc,
    mode,
    selection,
    undo,
    redo,
    selectAllDocument,
    setHyperlinkOnSelection,
    removeHyperlinkOnSelection,
    updateHyperlinkByRunId,
  } = useDocumentStore();

  const [showUpload, setShowUpload] = useState<boolean>(!doc);
  const [showLeft, setShowLeft] = useState<boolean>(() =>
    typeof window === 'undefined' ? true : window.innerWidth >= 900
  );
  const [showRight, setShowRight] = useState<boolean>(() =>
    typeof window === 'undefined' ? true : window.innerWidth >= 1120
  );
  const [linkModal, setLinkModal] = useState<LinkModalState>({ open: false });
  const [isExportingDocx, setIsExportingDocx] = useState(false);
  const [isExportingPdf, setIsExportingPdf] = useState(false);

  // Show upload screen when doc is cleared
  useEffect(() => {
    if (!doc) setShowUpload(true);
  }, [doc]);

  // Keyboard shortcuts
  const undoRef = useRef(undo);
  const redoRef = useRef(redo);
  const selectAllRef = useRef(selectAllDocument);
  undoRef.current = undo;
  redoRef.current = redo;
  selectAllRef.current = selectAllDocument;

  useEffect(() => {
    const handleKeyDown = (e: KeyboardEvent) => {
      const ctrl = e.ctrlKey || e.metaKey;
      if (!ctrl) return;

      // Don't intercept shortcuts when focus is in an input / textarea
      const tag = (e.target as HTMLElement)?.tagName?.toLowerCase();
      if (tag === 'input' || tag === 'textarea') return;

      if (e.key.toLowerCase() === 'a') {
        e.preventDefault();
        selectAllRef.current();
      } else if (e.key === 'z' && !e.shiftKey) {
        e.preventDefault();
        undoRef.current();
      } else if ((e.key === 'y') || (e.key === 'z' && e.shiftKey)) {
        e.preventDefault();
        redoRef.current();
      }
    };
    window.addEventListener('keydown', handleKeyDown);
    return () => window.removeEventListener('keydown', handleKeyDown);
  }, []);

  // ── Link modal helpers ──────────────────────────────────────────────────
  const handleEditLinkRequest = useCallback(
    (blockId: string, runId?: string, url?: string, text?: string) => {
      setLinkModal({ open: true, blockId, runId, url, text });
    },
    []
  );

  const handleOpenLinkModalForSelection = useCallback(() => {
    setLinkModal({
      open: true,
      url: selection.activeLinkUrl,
      text: selection.selectedText,
    });
  }, [selection.activeLinkUrl, selection.selectedText]);

  const handleLinkSave = useCallback(
    (url: string, displayText?: string) => {
      if (linkModal.blockId && linkModal.runId) {
        // Editing an existing link from the sidebar
        updateHyperlinkByRunId(linkModal.blockId, linkModal.runId, url, displayText);
      } else {
        // Applying to current selection
        setHyperlinkOnSelection(url, displayText);
      }
      setLinkModal({ open: false });
    },
    [linkModal.blockId, linkModal.runId, setHyperlinkOnSelection, updateHyperlinkByRunId]
  );

  const handleLinkRemove = useCallback(() => {
    removeHyperlinkOnSelection();
    setLinkModal({ open: false });
  }, [removeHyperlinkOnSelection]);

  const handleLinkClose = useCallback(() => {
    setLinkModal({ open: false });
  }, []);

  // ── Export handlers ─────────────────────────────────────────────────────
  const handleExportDocx = useCallback(async () => {
    if (!doc || isExportingDocx) return;
    setIsExportingDocx(true);
    try {
      await downloadDocxFile(doc);
    } catch (err) {
      console.error('DOCX export failed:', err);
      alert('DOCX export failed. See console for details.');
    } finally {
      setIsExportingDocx(false);
    }
  }, [doc, isExportingDocx]);

  const handleExportPdf = useCallback(async () => {
    if (!doc || isExportingPdf) return;
    setIsExportingPdf(true);
    try {
      await downloadPdfFile(doc);
    } catch (err) {
      console.error('PDF export failed:', err);
      alert('PDF export failed. See console for details.');
    } finally {
      setIsExportingPdf(false);
    }
  }, [doc, isExportingPdf]);

  // ── Render ──────────────────────────────────────────────────────────────
  if (showUpload || !doc) {
    return (
      <UploadScreen
        canReturnToEditor={Boolean(doc)}
        onCancel={() => setShowUpload(false)}
      />
    );
  }

  return (
    <div className="app-shell">
      <TopBar
        onOpenUpload={() => setShowUpload(true)}
        onExportDocx={handleExportDocx}
        onExportPdf={handleExportPdf}
        showLeft={showLeft}
        setShowLeft={setShowLeft}
        showRight={showRight}
        setShowRight={setShowRight}
      />

      {mode === 'edit' && (
        <FormatToolbar onOpenLinkModal={handleOpenLinkModalForSelection} />
      )}

      <div className="editor-layout">
        {showLeft && <LeftSidebar />}

        <main className="canvas-area">
          <WorkspaceCanvas onEditLinkRequest={handleEditLinkRequest} />
        </main>

        {showRight && (
          <RightSidebar
            onOpenLinkModalForNew={handleOpenLinkModalForSelection}
          />
        )}
      </div>

      <LinkModal
        isOpen={linkModal.open}
        initialUrl={linkModal.url ?? ''}
        initialText={linkModal.text ?? ''}
        isEditingExisting={Boolean(linkModal.url)}
        onSave={handleLinkSave}
        onRemove={linkModal.url ? handleLinkRemove : undefined}
        onClose={handleLinkClose}
      />

      <footer className="app-footer">
        <span>ResumeStudio Pro — Document-First Resume Editor</span>
        <span>
          Credits: <strong>Gaurav Srivastava</strong>
        </span>
      </footer>
    </div>
  );
}

/** Root app — wraps everything in the document store provider */
export default function App() {
  return (
    <DocumentProvider>
      <AppInner />
    </DocumentProvider>
  );
}
