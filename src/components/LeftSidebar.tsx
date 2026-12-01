import React, { useState } from 'react';
import {
  Check,
  Copy,
  Eye,
  EyeOff,
  GripVertical,
  Pencil,
  Plus,
  Trash2,
  X,
} from 'lucide-react';
import { DEFAULT_SECTION_TITLES } from '../types/document';
import { useDocumentStore } from '../store/documentStore';
import { createId } from '../utils/id';

export const LeftSidebar: React.FC = () => {
  const {
    doc,
    currentPage,
    totalPages,
    addSection,
    renameSection,
    toggleSectionVisibility,
    duplicateSection,
    deleteSection,
    reorderSections,
    addBlockToSection,
  } = useDocumentStore();

  const [dragIdx, setDragIdx] = useState<number | null>(null);
  const [overIdx, setOverIdx] = useState<number | null>(null);
  const [editingId, setEditingId] = useState<string | null>(null);
  const [editingTitle, setEditingTitle] = useState('');
  const [showAddMenu, setShowAddMenu] = useState(false);
  const [customTitle, setCustomTitle] = useState('');

  if (!doc) return null;

  const scrollToPage = (pageNum: number) => {
    const el = document.querySelector(`.resume-page-wrapper[data-page-number="${pageNum}"]`);
    el?.scrollIntoView({ behavior: 'smooth', block: 'start' });
  };

  const scrollToSection = (sectionId: string) => {
    const sec = doc.sections.find((s) => s.id === sectionId);
    const targetId = sec?.headingBlock?.id || sec?.blocks[0]?.id;
    if (!targetId) return;
    const el = document.querySelector(`[data-block-id="${targetId}"]`);
    el?.scrollIntoView({ behavior: 'smooth', block: 'center' });
    const editable = el?.querySelector('.resume-editable') as HTMLElement | null;
    editable?.focus();
  };

  const handleAddEntry = (sectionId: string) => {
    const d = doc.defaults;
    const sec = doc.sections.find((s) => s.id === sectionId);
    // Insert before a trailing divider if present so the section divider stays at the bottom
    const nonDividerLast = sec
      ? [...sec.blocks].reverse().find((b) => b.kind !== 'divider')
      : undefined;
    const roleId = createId('p');
    addBlockToSection(
      sectionId,
      {
        id: roleId,
        kind: 'paragraph',
        role: 'role',
        style: { spaceBeforePt: 6, spaceAfterPt: 2, keepNext: true, tabStops: [{ posPt: 486, align: 'right' }] },
        runs: [
          { id: createId('run'), kind: 'text', text: 'New Entry Title — Organization', style: { bold: true, fontFamily: d.fontFamily, fontSizePt: d.fontSizePt } },
          { id: createId('run'), kind: 'tab', text: '\t', style: {} },
          { id: createId('run'), kind: 'text', text: '2024 – Present', style: { italic: true, color: '#555555', fontFamily: d.fontFamily, fontSizePt: d.fontSizePt } },
        ],
      },
      nonDividerLast?.id
    );
    addBlockToSection(
      sectionId,
      {
        id: createId('p'),
        kind: 'paragraph',
        role: 'bullet',
        style: { listType: 'bullet', indentLeftPt: 18, indentHangingPt: 11, spaceAfterPt: 2, lineHeight: d.lineHeight },
        runs: [
          { id: createId('run'), kind: 'text', text: 'Describe impact, deliverables, and metrics.', style: { fontFamily: d.fontFamily, fontSizePt: d.fontSizePt, color: d.color } },
        ],
      },
      roleId
    );
  };

  const commitRename = (sectionId: string) => {
    if (editingTitle.trim()) {
      renameSection(sectionId, editingTitle.trim());
    }
    setEditingId(null);
  };

  const handleCreateCustom = (e: React.FormEvent) => {
    e.preventDefault();
    if (!customTitle.trim()) return;
    const id = addSection(customTitle.trim());
    setCustomTitle('');
    setShowAddMenu(false);
    setTimeout(() => scrollToSection(id), 60);
  };

  return (
    <aside className="sidebar-left" aria-label="Document Outline and Section Manager">
      <div className="sidebar-section">
        <div className="sidebar-heading">Pages ({totalPages})</div>
        <div className="page-pills">
          {Array.from({ length: totalPages }, (_, i) => i + 1).map((p) => (
            <button
              key={p}
              type="button"
              className={`page-pill ${currentPage === p ? 'active' : ''}`}
              onClick={() => scrollToPage(p)}
            >
              Page {p}
            </button>
          ))}
        </div>
      </div>

      <div className="sidebar-section flex-grow">
        <div className="sidebar-heading-row">
          <span className="sidebar-heading">Resume Sections ({doc.sections.length})</span>
          <button
            type="button"
            className="btn primary xs"
            onClick={() => setShowAddMenu(!showAddMenu)}
            title="Add a new resume section"
          >
            <Plus size={12} /> Add Section
          </button>
        </div>

        {showAddMenu && (
          <div className="add-section-drawer">
            <form onSubmit={handleCreateCustom} className="custom-section-form">
              <input
                type="text"
                placeholder="Custom section heading..."
                value={customTitle}
                onChange={(e) => setCustomTitle(e.target.value)}
              />
              <button type="submit" className="btn primary xs">
                Add
              </button>
            </form>
            <div className="preset-section-list">
              {DEFAULT_SECTION_TITLES.map((title) => (
                <button
                  key={title}
                  type="button"
                  className="preset-section-btn"
                  onClick={() => {
                    const id = addSection(title);
                    setShowAddMenu(false);
                    setTimeout(() => scrollToSection(id), 60);
                  }}
                >
                  <Plus size={11} /> {title}
                </button>
              ))}
            </div>
          </div>
        )}

        <div className="section-outline-list">
          {doc.sections.map((sec, idx) => (
            <div
              key={sec.id}
              draggable
              onDragStart={(e) => {
                setDragIdx(idx);
                e.dataTransfer.effectAllowed = 'move';
                e.dataTransfer.setData('text/plain', sec.id);
              }}
              onDragOver={(e) => {
                e.preventDefault();
                if (overIdx !== idx) setOverIdx(idx);
              }}
              onDrop={(e) => {
                e.preventDefault();
                if (dragIdx !== null && dragIdx !== idx) {
                  reorderSections(dragIdx, idx);
                }
                setDragIdx(null);
                setOverIdx(null);
              }}
              onDragEnd={() => {
                setDragIdx(null);
                setOverIdx(null);
              }}
              className={`outline-item ${!sec.visible ? 'is-hidden' : ''} ${overIdx === idx ? 'drag-over' : ''}`}
            >
              <div className="outline-drag-handle" title="Drag to reorder section">
                <GripVertical size={13} />
              </div>

              {editingId === sec.id ? (
                <div className="outline-rename-row">
                  <input
                    type="text"
                    value={editingTitle}
                    onChange={(e) => setEditingTitle(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === 'Enter') commitRename(sec.id);
                      if (e.key === 'Escape') setEditingId(null);
                    }}
                    autoFocus
                  />
                  <button type="button" className="icon-btn xs" onClick={() => commitRename(sec.id)} title="Save">
                    <Check size={12} />
                  </button>
                  <button type="button" className="icon-btn xs" onClick={() => setEditingId(null)} title="Cancel">
                    <X size={12} />
                  </button>
                </div>
              ) : (
                <button
                  type="button"
                  className="outline-title-btn"
                  onClick={() => scrollToSection(sec.id)}
                  title={`Jump to ${sec.title}`}
                >
                  <span className="outline-title-text">{sec.title}</span>
                  <span className="outline-count">{sec.blocks.length}</span>
                </button>
              )}

              <div className="outline-actions">
                {!sec.isHeaderGroup && (
                  <button
                    type="button"
                    className="icon-btn xs"
                    onClick={() => handleAddEntry(sec.id)}
                    title="Add new entry to section"
                  >
                    <Plus size={12} />
                  </button>
                )}
                <button
                  type="button"
                  className="icon-btn xs"
                  onClick={() => {
                    setEditingId(sec.id);
                    setEditingTitle(sec.title);
                  }}
                  title="Rename section"
                >
                  <Pencil size={11} />
                </button>
                <button
                  type="button"
                  className="icon-btn xs"
                  onClick={() => toggleSectionVisibility(sec.id)}
                  title={sec.visible ? 'Hide section' : 'Show section'}
                >
                  {sec.visible ? <Eye size={12} /> : <EyeOff size={12} />}
                </button>
                <button
                  type="button"
                  className="icon-btn xs"
                  onClick={() => duplicateSection(sec.id)}
                  title="Duplicate section"
                >
                  <Copy size={11} />
                </button>
                <button
                  type="button"
                  className="icon-btn xs danger"
                  onClick={() => deleteSection(sec.id)}
                  title="Delete section"
                >
                  <Trash2 size={11} />
                </button>
              </div>
            </div>
          ))}
        </div>
      </div>
    </aside>
  );
};
