import React, { useMemo, useState } from 'react';
import {
  AlertTriangle,
  ExternalLink,
  Info,
  Layout,
  Link2,
  Pencil,
  Plus,
  Sparkles,
  Trash2,
  Type,
} from 'lucide-react';
import { PAPER_PRESETS, PaperSizePreset } from '../types/document';
import { collectAllHyperlinks, formatHyperlinkHref } from '../utils/documentHelpers';
import { useDocumentStore } from '../store/documentStore';
import { QuickAddPanel } from './QuickAddPanel';

interface RightSidebarProps {
  onOpenLinkModalForNew: () => void;
}

type InspectorTab = 'quick' | 'layout' | 'typography' | 'links' | 'diagnostics';

export const RightSidebar: React.FC<RightSidebarProps> = ({ onOpenLinkModalForNew }) => {
  const {
    doc,
    updatePageSettings,
    updateDefaults,
    updateHeaderFooter,
    updateHyperlinkByRunId,
    deleteHyperlinkByRunId,
    setAllSectionDividers,
    mutateRaw,
  } = useDocumentStore();

  const [tab, setTab] = useState<InspectorTab>('layout');
  const [editingLinkKey, setEditingLinkKey] = useState<string | null>(null);
  const [editLinkUrl, setEditLinkUrl] = useState('');
  const [editLinkText, setEditLinkText] = useState('');

  const hyperlinks = useMemo(() => (doc ? collectAllHyperlinks(doc) : []), [doc]);

  if (!doc) return null;

  const handlePresetChange = (preset: Exclude<PaperSizePreset, 'Custom'>) => {
    const dim = PAPER_PRESETS[preset];
    updatePageSettings({
      preset,
      widthPt: dim.widthPt,
      heightPt: dim.heightPt,
    });
  };

  const applyMarginPreset = (pt: number) => {
    updatePageSettings({
      marginTopPt: pt,
      marginRightPt: pt,
      marginBottomPt: pt,
      marginLeftPt: pt,
    });
  };

  const applyGlobalFont = (fontFamily: string) => {
    updateDefaults({ fontFamily });
    mutateRaw((draft) => {
      const updatePara = (p: typeof draft.sections[0]['blocks'][0]) => {
        if (p.kind !== 'paragraph') return;
        p.runs.forEach((r) => {
          if (r.kind === 'text') r.style.fontFamily = fontFamily;
        });
      };
      draft.sections.forEach((s) => {
        if (s.headingBlock) updatePara(s.headingBlock);
        s.blocks.forEach((b) => {
          if (b.kind === 'paragraph') updatePara(b);
          else if (b.kind === 'table') {
            b.rows.forEach((row) => row.cells.forEach((cell) => cell.blocks.forEach(updatePara)));
          }
        });
      });
    });
  };

  return (
    <aside className="sidebar-right" aria-label="Document Settings and Hyperlinks">
      <div className="inspector-tabs">
        <button type="button" className={tab === 'quick' ? 'active' : ''} onClick={() => setTab('quick')}>
          <Sparkles size={13} /> Quick
        </button>
        <button type="button" className={tab === 'layout' ? 'active' : ''} onClick={() => setTab('layout')}>
          <Layout size={13} /> Page
        </button>
        <button type="button" className={tab === 'typography' ? 'active' : ''} onClick={() => setTab('typography')}>
          <Type size={13} /> Style
        </button>
        <button type="button" className={tab === 'links' ? 'active' : ''} onClick={() => setTab('links')}>
          <Link2 size={13} /> Links ({hyperlinks.length})
        </button>
        <button type="button" className={tab === 'diagnostics' ? 'active' : ''} onClick={() => setTab('diagnostics')}>
          <Info size={13} />
          {doc.warnings.length > 0 && <span className="warn-dot">{doc.warnings.length}</span>}
        </button>
      </div>

      <div className="inspector-body">
        {tab === 'quick' && <QuickAddPanel />}

        {tab === 'layout' && (
          <div className="inspector-stack">
            <div className="inspector-group">
              <div className="group-title">Paper Size</div>
              <select
                value={doc.page.preset === 'Custom' ? 'Letter' : doc.page.preset}
                onChange={(e) => handlePresetChange(e.target.value as Exclude<PaperSizePreset, 'Custom'>)}
              >
                <option value="Letter">{PAPER_PRESETS.Letter.label}</option>
                <option value="A4">{PAPER_PRESETS.A4.label}</option>
                <option value="Legal">{PAPER_PRESETS.Legal.label}</option>
              </select>
              <div className="hint-text">
                {Math.round(doc.page.widthPt)} × {Math.round(doc.page.heightPt)} pt
              </div>
            </div>

            <div className="inspector-group">
              <div className="group-title-row">
                <span className="group-title">Margins (pt)</span>
                <div className="mini-pills">
                  <button type="button" onClick={() => applyMarginPreset(32)}>Narrow</button>
                  <button type="button" onClick={() => applyMarginPreset(48)}>Normal</button>
                  <button type="button" onClick={() => applyMarginPreset(64)}>Wide</button>
                </div>
              </div>
              <div className="grid-2">
                <label className="num-field">
                  <span>Top</span>
                  <input
                    type="number"
                    min={12}
                    max={120}
                    value={Math.round(doc.page.marginTopPt)}
                    onChange={(e) => updatePageSettings({ marginTopPt: Number(e.target.value) || 36 })}
                  />
                </label>
                <label className="num-field">
                  <span>Bottom</span>
                  <input
                    type="number"
                    min={12}
                    max={120}
                    value={Math.round(doc.page.marginBottomPt)}
                    onChange={(e) => updatePageSettings({ marginBottomPt: Number(e.target.value) || 36 })}
                  />
                </label>
                <label className="num-field">
                  <span>Left</span>
                  <input
                    type="number"
                    min={12}
                    max={120}
                    value={Math.round(doc.page.marginLeftPt)}
                    onChange={(e) => updatePageSettings({ marginLeftPt: Number(e.target.value) || 36 })}
                  />
                </label>
                <label className="num-field">
                  <span>Right</span>
                  <input
                    type="number"
                    min={12}
                    max={120}
                    value={Math.round(doc.page.marginRightPt)}
                    onChange={(e) => updatePageSettings({ marginRightPt: Number(e.target.value) || 36 })}
                  />
                </label>
              </div>
            </div>

            <div className="inspector-group">
              <div className="group-title">Header & Footer</div>
              <label className="toggle-row">
                <input
                  type="checkbox"
                  checked={doc.header.enabled}
                  onChange={(e) => updateHeaderFooter('header', { enabled: e.target.checked })}
                />
                <span>Show Document Header</span>
              </label>
              <label className="toggle-row">
                <input
                  type="checkbox"
                  checked={doc.footer.enabled}
                  onChange={(e) => updateHeaderFooter('footer', { enabled: e.target.checked })}
                />
                <span>Show Document Footer</span>
              </label>
              <label className="toggle-row">
                <input
                  type="checkbox"
                  checked={Boolean(doc.footer.showPageNumbers)}
                  onChange={(e) => updateHeaderFooter('footer', { showPageNumbers: e.target.checked })}
                />
                <span>Show Page Numbers (Page X of Y)</span>
              </label>
              {(doc.header.enabled || doc.footer.enabled) && (
                <div className="hint-text">Click directly inside the top/bottom page zone on the canvas to edit header/footer text.</div>
              )}
            </div>
          </div>
        )}

        {tab === 'typography' && (
          <div className="inspector-stack">
            <div className="inspector-group">
              <div className="group-title">Document Font Family</div>
              <select value={doc.defaults.fontFamily} onChange={(e) => applyGlobalFont(e.target.value)}>
                {['Calibri', 'Arial', 'Inter', 'Georgia', 'Times New Roman', 'Cambria', 'Garamond', 'Roboto', 'Lato'].map((f) => (
                  <option key={f} value={f}>{f}</option>
                ))}
              </select>
              <div className="hint-text">Applies cleanly across document body & headings while keeping bold/italic/colors.</div>
            </div>

            <div className="inspector-group">
              <div className="group-title">Base Font Size ({doc.defaults.fontSizePt} pt)</div>
              <input
                type="range"
                min={8.5}
                max={13}
                step={0.5}
                value={doc.defaults.fontSizePt}
                onChange={(e) => updateDefaults({ fontSizePt: Number(e.target.value) })}
              />
            </div>

            <div className="inspector-group">
              <div className="group-title">Default Line Height ({doc.defaults.lineHeight}×)</div>
              <input
                type="range"
                min={1.0}
                max={1.8}
                step={0.05}
                value={doc.defaults.lineHeight}
                onChange={(e) => updateDefaults({ lineHeight: Number(e.target.value) })}
              />
            </div>

            <div className="inspector-group">
              <div className="group-title">Primary Accent Color</div>
              <div className="swatch-row">
                {['#1E3A5F', '#0F766E', '#1D4ED8', '#7C3AED', '#B91C1C', '#111827'].map((c) => (
                  <button
                    key={c}
                    type="button"
                    className={`color-swatch ${doc.defaults.accentColor === c ? 'active' : ''}`}
                    style={{ backgroundColor: c }}
                    onClick={() => updateDefaults({ accentColor: c })}
                    title={c}
                  />
                ))}
                <input
                  type="color"
                  value={doc.defaults.accentColor}
                  onChange={(e) => updateDefaults({ accentColor: e.target.value.toUpperCase() })}
                />
              </div>
            </div>

            <div className="inspector-group">
              <div className="group-title">Section Dividers</div>
              <div className="mini-pills">
                <button type="button" onClick={() => setAllSectionDividers(true)}>
                  Add After Each Section
                </button>
                <button type="button" onClick={() => setAllSectionDividers(false)}>
                  Remove All Dividers
                </button>
              </div>
              <div className="hint-text">
                Optional dividers can be added per section on the canvas. Click any divider line to edit its color, style, thickness, width, or alignment.
              </div>
            </div>
          </div>
        )}

        {tab === 'links' && (
          <div className="inspector-stack">
            <div className="sidebar-heading-row">
              <span className="group-title">Active Hyperlinks</span>
              <button type="button" className="btn primary xs" onClick={onOpenLinkModalForNew}>
                <Plus size={12} /> Add Link
              </button>
            </div>

            {hyperlinks.length === 0 ? (
              <div className="empty-box">
                No hyperlinks detected yet. Select text in the resume and click the Link icon in the toolbar, or click Add Link.
              </div>
            ) : (
              <div className="link-list">
                {hyperlinks.map((item) => {
                  const key = `${item.blockId}_${item.runId}`;
                  const isEditing = editingLinkKey === key;
                  return (
                    <div key={key} className="link-item-card">
                      <div className="link-item-meta">
                        <span className={`cat-badge cat-${item.category}`}>{item.category}</span>
                        <span className="sec-label">{item.sectionTitle}</span>
                      </div>

                      {isEditing ? (
                        <div className="link-edit-fields">
                          <input
                            type="text"
                            value={editLinkText}
                            onChange={(e) => setEditLinkText(e.target.value)}
                            placeholder="Display text"
                          />
                          <input
                            type="text"
                            value={editLinkUrl}
                            onChange={(e) => setEditLinkUrl(e.target.value)}
                            placeholder="https://..."
                          />
                          <div className="link-edit-btns">
                            <button
                              type="button"
                              className="btn primary xs"
                              onClick={() => {
                                updateHyperlinkByRunId(item.blockId, item.runId, editLinkUrl, editLinkText);
                                setEditingLinkKey(null);
                              }}
                            >
                              Save
                            </button>
                            <button type="button" className="btn secondary xs" onClick={() => setEditingLinkKey(null)}>
                              Cancel
                            </button>
                          </div>
                        </div>
                      ) : (
                        <>
                          <div className="link-display-text">{item.text}</div>
                          <div className="link-url-text">{item.url}</div>
                          <div className="link-item-actions">
                            <a href={formatHyperlinkHref(item.url)} target="_blank" rel="noopener noreferrer" title="Test link">
                              <ExternalLink size={12} /> Open
                            </a>
                            <button
                              type="button"
                              onClick={() => {
                                setEditingLinkKey(key);
                                setEditLinkText(item.text);
                                setEditLinkUrl(item.url);
                              }}
                            >
                              <Pencil size={12} /> Edit
                            </button>
                            <button
                              type="button"
                              className="danger"
                              onClick={() => deleteHyperlinkByRunId(item.blockId, item.runId)}
                            >
                              <Trash2 size={12} /> Remove
                            </button>
                          </div>
                        </>
                      )}
                    </div>
                  );
                })}
              </div>
            )}
          </div>
        )}

        {tab === 'diagnostics' && (
          <div className="inspector-stack">
            <div className="group-title">Document Fidelity Diagnostics</div>
            {doc.warnings.length === 0 ? (
              <div className="ok-box">
                All document elements, styles, sections, and hyperlinks were imported cleanly with no detected warnings.
              </div>
            ) : (
              doc.warnings.map((w) => (
                <div key={w.id} className={`warn-card ${w.severity}`}>
                  <div className="warn-title">
                    {w.severity === 'warning' ? <AlertTriangle size={14} /> : <Info size={14} />}
                    <span>{w.title}</span>
                  </div>
                  <p>{w.detail}</p>
                </div>
              ))
            )}
          </div>
        )}
      </div>
    </aside>
  );
};
