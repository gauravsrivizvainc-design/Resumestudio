import React, { useRef, useState } from 'react';
import {
  AlertCircle,
  ArrowLeft,
  FileCode2,
  FilePlus2,
  FileText,
  FileUp,
  Loader2,
  Sparkles,
} from 'lucide-react';
import { SUPPORTED_EXTENSIONS, importResumeFile } from '../engine/importers';
import { importPlainTextResume } from '../engine/importers/legacyAndTextImporters';
import { createBlankResume, createSampleResume } from '../engine/templates/defaultResume';
import { useDocumentStore } from '../store/documentStore';

interface UploadScreenProps {
  canReturnToEditor: boolean;
  onCancel: () => void;
}

export const UploadScreen: React.FC<UploadScreenProps> = ({ canReturnToEditor, onCancel }) => {
  const { loadDocument } = useDocumentStore();
  const fileInputRef = useRef<HTMLInputElement | null>(null);
  const [dragging, setDragging] = useState(false);
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState<string | null>(null);
  const [pasteText, setPasteText] = useState('');
  const [activeTab, setActiveTab] = useState<'upload' | 'paste'>('upload');

  const handleFile = async (file: File) => {
    setError(null);
    setLoading(true);
    try {
      const doc = await importResumeFile(file);
      loadDocument(doc);
      onCancel();
    } catch (err) {
      setError(err instanceof Error ? err.message : 'Failed to parse document.');
    } finally {
      setLoading(false);
    }
  };

  const handleDrop = (e: React.DragEvent) => {
    e.preventDefault();
    setDragging(false);
    const file = e.dataTransfer.files?.[0];
    if (file) void handleFile(file);
  };

  const handlePasteBuild = () => {
    if (pasteText.trim().length < 20) {
      setError('Please paste at least a few lines of your resume text.');
      return;
    }
    const doc = importPlainTextResume(pasteText, 'Pasted_Resume', 'txt');
    loadDocument(doc);
    onCancel();
  };

  return (
    <div className="upload-screen">
      <div className="upload-hero">
        {canReturnToEditor && (
          <button type="button" className="btn secondary sm back-editor-btn" onClick={onCancel}>
            <ArrowLeft size={14} /> Back to current resume
          </button>
        )}

        <div className="hero-badge">Enterprise Document-First Resume Editor</div>
        <h1>Edit your existing resume without losing formatting</h1>
        <p className="hero-subtitle">
          Upload a <strong>.docx</strong>, <strong>.pdf</strong>, <strong>.doc</strong>, <strong>.rtf</strong>,{' '}
          <strong>.html</strong>, or <strong>.txt</strong> resume. Fonts, tables, columns, hyperlinks, margins,
          and multi-page structure are preserved and directly editable.
        </p>

        <div className="upload-card">
          <div className="upload-tabs">
            <button
              type="button"
              className={activeTab === 'upload' ? 'active' : ''}
              onClick={() => {
                setActiveTab('upload');
                setError(null);
              }}
            >
              <FileUp size={15} /> Upload Document
            </button>
            <button
              type="button"
              className={activeTab === 'paste' ? 'active' : ''}
              onClick={() => {
                setActiveTab('paste');
                setError(null);
              }}
            >
              <FileCode2 size={15} /> Paste Resume Text
            </button>
          </div>

          {activeTab === 'upload' ? (
            <div
              className={`dropzone ${dragging ? 'is-over' : ''}`}
              onDragOver={(e) => {
                e.preventDefault();
                setDragging(true);
              }}
              onDragLeave={() => setDragging(false)}
              onDrop={handleDrop}
              onClick={() => fileInputRef.current?.click()}
              role="button"
              tabIndex={0}
              onKeyDown={(e) => {
                if (e.key === 'Enter' || e.key === ' ') fileInputRef.current?.click();
              }}
            >
              <input
                ref={fileInputRef}
                type="file"
                accept={SUPPORTED_EXTENSIONS.join(',')}
                hidden
                onChange={(e) => {
                  const file = e.target.files?.[0];
                  if (file) void handleFile(file);
                  e.target.value = '';
                }}
              />
              {loading ? (
                <div className="drop-loading">
                  <Loader2 size={32} className="spin" />
                  <p>Analyzing layout, styles, tables, and hyperlinks...</p>
                </div>
              ) : (
                <>
                  <div className="drop-icon">
                    <FileText size={28} />
                  </div>
                  <h3>Drop your resume here or click to browse</h3>
                  <p>Supports DOCX, PDF, DOC, RTF, HTML, TXT, MD (up to 20 MB)</p>
                </>
              )}
            </div>
          ) : (
            <div className="paste-panel">
              <textarea
                rows={10}
                value={pasteText}
                onChange={(e) => setPasteText(e.target.value)}
                placeholder={
                  'ALEX MORGAN\nalex@example.com | +1 555-0192 | linkedin.com/in/alexmorgan\n\nPROFESSIONAL SUMMARY\nSenior engineer with 10+ years of experience...\n\nWORK EXPERIENCE\nStaff Engineer, Acme Corp\tJan 2022 – Present\n• Architected scalable document processing engine...'
                }
              />
              <button type="button" className="btn primary" onClick={handlePasteBuild}>
                <Sparkles size={15} /> Build Editable Resume
              </button>
            </div>
          )}

          {error && (
            <div className="upload-error" role="alert">
              <AlertCircle size={16} />
              <span>{error}</span>
            </div>
          )}

          <div className="upload-quick-starts">
            <span>Or start quickly:</span>
            <button
              type="button"
              className="btn secondary sm"
              onClick={() => {
                loadDocument(createSampleResume());
                onCancel();
              }}
            >
              <Sparkles size={14} /> Open Sample Resume
            </button>
            <button
              type="button"
              className="btn secondary sm"
              onClick={() => {
                loadDocument(createBlankResume());
                onCancel();
              }}
            >
              <FilePlus2 size={14} /> Blank Resume
            </button>
          </div>
        </div>

        <footer className="upload-credits">
          Credits: Designed &amp; Developed by <strong>Gaurav Srivastava</strong>
        </footer>
      </div>
    </div>
  );
};
