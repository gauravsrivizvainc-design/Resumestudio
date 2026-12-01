import React from 'react';
import {
  AlignCenter,
  AlignJustify,
  AlignLeft,
  AlignRight,
  Bold,
  CheckSquare,
  IndentDecrease,
  IndentIncrease,
  Italic,
  Link2,
  List,
  ListOrdered,
  Minus,
  Scissors,
  Underline,
} from 'lucide-react';
import { TextAlign } from '../types/document';
import { findParagraphById } from '../utils/documentHelpers';
import { useDocumentStore } from '../store/documentStore';

interface FormatToolbarProps {
  onOpenLinkModal: () => void;
}

const FONT_OPTIONS = [
  'Calibri',
  'Arial',
  'Inter',
  'Georgia',
  'Times New Roman',
  'Cambria',
  'Garamond',
  'Roboto',
  'Lato',
  'Helvetica',
  'Verdana',
  'Consolas',
];

const FONT_SIZES = [8, 8.5, 9, 9.5, 10, 10.5, 11, 11.5, 12, 13, 14, 16, 18, 20, 22, 24, 28];

export const FormatToolbar: React.FC<FormatToolbarProps> = ({ onOpenLinkModal }) => {
  const {
    doc,
    mode,
    selection,
    selectAllDocument,
    applyRunStyleToSelection,
    applyParagraphStyle,
    insertPageBreakAfter,
    insertDividerAfter,
  } = useDocumentStore();

  if (!doc || mode === 'preview') return null;

  const found = selection.blockId ? findParagraphById(doc, selection.blockId) : null;
  const activePara = found?.paragraph || null;
  const activeRun =
    (selection.activeRunId && activePara?.runs.find((r) => r.id === selection.activeRunId)) ||
    activePara?.runs.find((r) => r.kind === 'text') ||
    null;

  const curFont = activeRun?.style.fontFamily || doc.defaults.fontFamily;
  const curSize = activeRun?.style.fontSizePt || doc.defaults.fontSizePt;
  const curColor = activeRun?.style.color || doc.defaults.color;
  const curBold = Boolean(activeRun?.style.bold);
  const curItalic = Boolean(activeRun?.style.italic);
  const curUnderline = Boolean(activeRun?.style.underline);
  const curCaps = Boolean(activeRun?.style.allCaps);
  const curAlign: TextAlign = activePara?.style.align || 'left';
  const curList = activePara?.style.listType || 'none';
  const curLineHeight = activePara?.style.lineHeight || doc.defaults.lineHeight;
  const curSpaceAfter = activePara?.style.spaceAfterPt ?? doc.defaults.spaceAfterPt;

  const disabled = !activePara && !selection.selectAll;

  const keepFocus = (e: React.MouseEvent) => {
    e.preventDefault();
  };

  return (
    <div className="format-toolbar" role="toolbar" aria-label="Formatting Toolbar">
      {/* Select All */}
      <button
        type="button"
        className={`tb-btn text-btn ${selection.selectAll ? 'active' : ''}`}
        onMouseDown={keepFocus}
        onClick={selectAllDocument}
        title="Select All Document Text for Formatting"
      >
        <CheckSquare size={13} /> All
      </button>

      <div className="tb-sep" />

      {/* Font Family */}
      <select
        className="tb-select font-select"
        value={FONT_OPTIONS.includes(curFont) ? curFont : FONT_OPTIONS[0]}
        disabled={disabled}
        onChange={(e) => applyRunStyleToSelection({ fontFamily: e.target.value })}
        title="Font Family"
      >
        {!FONT_OPTIONS.includes(curFont) && <option value={curFont}>{curFont}</option>}
        {FONT_OPTIONS.map((f) => (
          <option key={f} value={f}>
            {f}
          </option>
        ))}
      </select>

      {/* Font Size */}
      <select
        className="tb-select size-select"
        value={String(curSize)}
        disabled={disabled}
        onChange={(e) => applyRunStyleToSelection({ fontSizePt: Number(e.target.value) })}
        title="Font Size (pt)"
      >
        {!FONT_SIZES.includes(curSize) && <option value={String(curSize)}>{curSize}</option>}
        {FONT_SIZES.map((s) => (
          <option key={s} value={String(s)}>
            {s}
          </option>
        ))}
      </select>

      {/* Text Color */}
      <label className="tb-color-picker" title="Text Color">
        <span className="color-a" style={{ borderBottomColor: curColor }}>
          A
        </span>
        <input
          type="color"
          disabled={disabled}
          value={curColor.startsWith('#') && curColor.length === 7 ? curColor : '#1F2937'}
          onChange={(e) => applyRunStyleToSelection({ color: e.target.value.toUpperCase() })}
        />
      </label>

      <div className="tb-sep" />

      {/* Inline Marks */}
      <button
        type="button"
        className={`tb-btn ${curBold ? 'active' : ''}`}
        disabled={disabled}
        onMouseDown={keepFocus}
        onClick={() => applyRunStyleToSelection({}, ['bold'])}
        title="Bold (Ctrl+B)"
      >
        <Bold size={14} />
      </button>
      <button
        type="button"
        className={`tb-btn ${curItalic ? 'active' : ''}`}
        disabled={disabled}
        onMouseDown={keepFocus}
        onClick={() => applyRunStyleToSelection({}, ['italic'])}
        title="Italic (Ctrl+I)"
      >
        <Italic size={14} />
      </button>
      <button
        type="button"
        className={`tb-btn ${curUnderline ? 'active' : ''}`}
        disabled={disabled}
        onMouseDown={keepFocus}
        onClick={() => applyRunStyleToSelection({}, ['underline'])}
        title="Underline (Ctrl+U)"
      >
        <Underline size={14} />
      </button>
      <button
        type="button"
        className={`tb-btn text-btn ${curCaps ? 'active' : ''}`}
        disabled={disabled}
        onMouseDown={keepFocus}
        onClick={() => applyRunStyleToSelection({}, ['allCaps'])}
        title="Uppercase"
      >
        AA
      </button>

      <div className="tb-sep" />

      {/* Alignment */}
      {(
        [
          ['left', AlignLeft, 'Align Left'],
          ['center', AlignCenter, 'Align Center'],
          ['right', AlignRight, 'Align Right'],
          ['justify', AlignJustify, 'Justify'],
        ] as const
      ).map(([val, Icon, label]) => (
        <button
          key={val}
          type="button"
          className={`tb-btn ${curAlign === val ? 'active' : ''}`}
          disabled={disabled}
          onMouseDown={keepFocus}
          onClick={() => activePara && applyParagraphStyle(activePara.id, { align: val })}
          title={label}
        >
          <Icon size={14} />
        </button>
      ))}

      <div className="tb-sep" />

      {/* Lists & Indent */}
      <button
        type="button"
        className={`tb-btn ${curList === 'bullet' ? 'active' : ''}`}
        disabled={disabled}
        onMouseDown={keepFocus}
        onClick={() =>
          activePara &&
          applyParagraphStyle(activePara.id, {
            listType: curList === 'bullet' ? 'none' : 'bullet',
            indentLeftPt: curList === 'bullet' ? undefined : activePara.style.indentLeftPt || 18,
            indentHangingPt: curList === 'bullet' ? undefined : 11,
          })
        }
        title="Bullet List"
      >
        <List size={14} />
      </button>
      <button
        type="button"
        className={`tb-btn ${curList === 'numbered' ? 'active' : ''}`}
        disabled={disabled}
        onMouseDown={keepFocus}
        onClick={() =>
          activePara &&
          applyParagraphStyle(activePara.id, {
            listType: curList === 'numbered' ? 'none' : 'numbered',
            indentLeftPt: curList === 'numbered' ? undefined : activePara.style.indentLeftPt || 20,
            indentHangingPt: curList === 'numbered' ? undefined : 14,
          })
        }
        title="Numbered List"
      >
        <ListOrdered size={14} />
      </button>
      <button
        type="button"
        className="tb-btn"
        disabled={disabled}
        onMouseDown={keepFocus}
        onClick={() =>
          activePara &&
          applyParagraphStyle(activePara.id, {
            indentLeftPt: Math.max(0, (activePara.style.indentLeftPt || 0) - 14),
          })
        }
        title="Decrease Indent"
      >
        <IndentDecrease size={14} />
      </button>
      <button
        type="button"
        className="tb-btn"
        disabled={disabled}
        onMouseDown={keepFocus}
        onClick={() =>
          activePara &&
          applyParagraphStyle(activePara.id, {
            indentLeftPt: Math.min(144, (activePara.style.indentLeftPt || 0) + 14),
          })
        }
        title="Increase Indent"
      >
        <IndentIncrease size={14} />
      </button>

      <div className="tb-sep" />

      {/* Spacing */}
      <select
        className="tb-select compact-select"
        value={String(Number(curLineHeight.toFixed(2)))}
        disabled={disabled}
        onChange={(e) => activePara && applyParagraphStyle(activePara.id, { lineHeight: Number(e.target.value) })}
        title="Line Spacing"
      >
        <option value="1">1.0×</option>
        <option value="1.15">1.15×</option>
        <option value="1.2">1.2×</option>
        <option value="1.35">1.35×</option>
        <option value="1.5">1.5×</option>
        <option value="1.75">1.75×</option>
        <option value="2">2.0×</option>
      </select>

      <select
        className="tb-select compact-select"
        value={String(Math.round(curSpaceAfter))}
        disabled={disabled}
        onChange={(e) => activePara && applyParagraphStyle(activePara.id, { spaceAfterPt: Number(e.target.value) })}
        title="Paragraph Spacing After"
      >
        <option value="0">0pt gap</option>
        <option value="2">2pt gap</option>
        <option value="3">3pt gap</option>
        <option value="4">4pt gap</option>
        <option value="6">6pt gap</option>
        <option value="8">8pt gap</option>
        <option value="12">12pt gap</option>
      </select>

      <div className="tb-sep" />

      {/* Hyperlink & Page Break */}
      <button
        type="button"
        className={`tb-btn ${selection.activeLinkUrl ? 'active' : ''}`}
        disabled={disabled}
        onMouseDown={keepFocus}
        onClick={onOpenLinkModal}
        title="Insert / Edit Hyperlink"
      >
        <Link2 size={14} />
      </button>

      <button
        type="button"
        className="tb-btn"
        disabled={!activePara || found?.location !== 'section'}
        onMouseDown={keepFocus}
        onClick={() => activePara && insertDividerAfter(activePara.id)}
        title="Insert Editable Divider After Selected Line"
      >
        <Minus size={14} />
      </button>

      <button
        type="button"
        className="tb-btn"
        disabled={!activePara || found?.location !== 'section'}
        onMouseDown={keepFocus}
        onClick={() => activePara && insertPageBreakAfter(activePara.id)}
        title="Insert Page Break After Selected Block"
      >
        <Scissors size={14} />
      </button>
    </div>
  );
};
