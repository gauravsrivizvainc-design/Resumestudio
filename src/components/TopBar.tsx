import React, { useState } from 'react';
import {
  CheckCircle2,
  Download,
  Eye,
  FileText,
  FileUp,
  Loader2,
  Maximize2,
  PanelLeft,
  PanelRight,
  Pencil,
  Redo2,
  RotateCcw,
  Undo2,
  ZoomIn,
  ZoomOut,
} from 'lucide-react';
import { useDocumentStore } from '../store/documentStore';

interface TopBarProps {
  onOpenUpload: () => void;
  onExportDocx: () => Promise<void>;
  onExportPdf: () => Promise<void>;
  showLeft: boolean;
  setShowLeft: (v: boolean) => void;
  showRight: boolean;
  setShowRight: (v: boolean) => void;
}

export const TopBar: React.FC<TopBarProps> = ({
  onOpenUpload,
  onExportDocx,
  onExportPdf,
  showLeft,
  setShowLeft,
  showRight,
  setShowRight,
}) => {
  const {
    doc,
    canUndo,
    canRedo,
    hasOriginal,
    saveStatus,
    mode,
    setMode,
    zoom,
    zoomMode,
    setZoom,
    undo,
    redo,
    renameFile,
    resetToOriginal,
  } = useDocumentStore();

  const [exporting, setExporting] = useState<'pdf' | 'docx' | null>(null);

  if (!doc) return null;

  const handleExport = async (kind: 'pdf' | 'docx') => {
    setExporting(kind);
    try {
      if (kind === 'pdf') await onExportPdf();
      else await onExportDocx();
    } finally {
      setExporting(null);
    }
  };

  return (
    <header className="topbar">
      <div className="topbar-left">
        <button
          type="button"
          className={`icon-btn ${showLeft ? 'active' : ''}`}
          onClick={() => setShowLeft(!showLeft)}
          title="Toggle Outline Sidebar"
        >
          <PanelLeft size={16} />
        </button>

        <div className="brand-badge">
          <FileText size={16} />
          <span>ResumeStudio</span>
        </div>

        <input
          className="doc-title-input"
          type="text"
          value={doc.fileName}
          onChange={(e) => renameFile(e.target.value)}
          aria-label="Document file name"
          title="Rename output file"
        />

        <span className="format-pill">{doc.sourceFormat.toUpperCase()}</span>

        <span className="save-status" title="Autosaved locally in browser">
          {saveStatus === 'saving' ? (
            <>
              <Loader2 size={12} className="spin" /> Saving...
            </>
          ) : (
            <>
              <CheckCircle2 size={12} /> Saved
            </>
          )}
        </span>
      </div>

      <div className="topbar-center">
        <div className="btn-group">
          <button type="button" className="icon-btn" onClick={undo} disabled={!canUndo} title="Undo (Ctrl+Z)">
            <Undo2 size={15} />
          </button>
          <button type="button" className="icon-btn" onClick={redo} disabled={!canRedo} title="Redo (Ctrl+Y)">
            <Redo2 size={15} />
          </button>
        </div>

        <div className="mode-segmented" role="group" aria-label="Editor Mode">
          <button
            type="button"
            className={mode === 'edit' ? 'active' : ''}
            onClick={() => setMode('edit')}
          >
            <Pencil size={13} /> Edit
          </button>
          <button
            type="button"
            className={mode === 'preview' ? 'active' : ''}
            onClick={() => setMode('preview')}
          >
            <Eye size={13} /> Preview
          </button>
        </div>

        <div className="zoom-group">
          <button
            type="button"
            className="icon-btn"
            onClick={() => setZoom(zoom - 0.1, 'custom')}
            title="Zoom Out"
          >
            <ZoomOut size={14} />
          </button>
          <span className="zoom-readout">{Math.round(zoom * 100)}%</span>
          <button
            type="button"
            className="icon-btn"
            onClick={() => setZoom(zoom + 0.1, 'custom')}
            title="Zoom In"
          >
            <ZoomIn size={14} />
          </button>
          <button
            type="button"
            className={`mini-btn ${zoomMode === 'fit-width' ? 'active' : ''}`}
            onClick={() => setZoom(zoom, 'fit-width')}
            title="Fit to Width"
          >
            Fit Width
          </button>
          <button
            type="button"
            className={`mini-btn ${zoomMode === 'fit-page' ? 'active' : ''}`}
            onClick={() => setZoom(zoom, 'fit-page')}
            title="Fit to Page"
          >
            <Maximize2 size={12} /> Fit Page
          </button>
        </div>
      </div>

      <div className="topbar-right">
        <button type="button" className="btn secondary sm" onClick={onOpenUpload} title="Upload another file or start new">
          <FileUp size={14} /> Import
        </button>

        {hasOriginal && (
          <button
            type="button"
            className="btn secondary sm"
            onClick={() => {
              if (window.confirm('Reset all edits back to the originally loaded resume?')) {
                resetToOriginal();
              }
            }}
            title="Reset to original uploaded document"
          >
            <RotateCcw size={13} /> Reset
          </button>
        )}

        <button
          type="button"
          className="btn secondary sm export-pdf-btn"
          disabled={exporting !== null}
          onClick={() => handleExport('pdf')}
          title="Export as vector PDF with clickable hyperlinks"
        >
          {exporting === 'pdf' ? <Loader2 size={14} className="spin" /> : <Download size={14} />}
          <span>PDF</span>
        </button>

        <button
          type="button"
          className="btn primary sm export-docx-btn"
          disabled={exporting !== null}
          onClick={() => handleExport('docx')}
          title="Export as editable Microsoft Word (.docx)"
        >
          {exporting === 'docx' ? <Loader2 size={14} className="spin" /> : <Download size={14} />}
          <span>DOCX</span>
        </button>

        <button
          type="button"
          className={`icon-btn ${showRight ? 'active' : ''}`}
          onClick={() => setShowRight(!showRight)}
          title="Toggle Settings & Links Sidebar"
        >
          <PanelRight size={16} />
        </button>
      </div>
    </header>
  );
};
