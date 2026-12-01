import React, { useCallback, useEffect, useLayoutEffect, useRef } from 'react';
import { DocumentDefaults, InlineRun, ParagraphBlock, RunStyle } from '../types/document';
import { formatHyperlinkHref, mergeAdjacentRuns, ptToPx } from '../utils/documentHelpers';
import { createId } from '../utils/id';
import { useDocumentStore } from '../store/documentStore';

interface RichBlockEditorProps {
  block: ParagraphBlock;
  sectionId: string;
  location: 'section' | 'heading' | 'table' | 'header' | 'footer';
  defaults: DocumentDefaults;
  readOnly: boolean;
  onEnterSplit?: (blockId: string, beforeRuns: InlineRun[], afterRuns: InlineRun[]) => void;
  onBackspaceEmpty?: (blockId: string) => void;
  onIndentChange?: (blockId: string, deltaPt: number) => void;
  onEditLinkRequest?: (blockId: string, runId?: string, url?: string, text?: string) => void;
}

function applyRunCss(el: HTMLElement, style: RunStyle, defaults: DocumentDefaults, isLink: boolean): void {
  const font = style.fontFamily || defaults.fontFamily;
  const size = style.fontSizePt || defaults.fontSizePt;
  el.style.fontFamily = `"${font}", "Segoe UI", Arial, sans-serif`;
  el.style.fontSize = `${ptToPx(size)}px`;
  el.style.color = style.color || (isLink ? '#1155CC' : defaults.color);
  el.style.fontWeight = style.bold ? '700' : '400';
  el.style.fontStyle = style.italic ? 'italic' : 'normal';
  const deco: string[] = [];
  if (style.underline || isLink) deco.push('underline');
  if (style.strike) deco.push('line-through');
  el.style.textDecoration = deco.length ? deco.join(' ') : 'none';
  if (style.allCaps) el.style.textTransform = 'uppercase';
  if (style.letterSpacingPt) el.style.letterSpacing = `${ptToPx(style.letterSpacingPt)}px`;
  if (style.backgroundColor) el.style.backgroundColor = style.backgroundColor;
}

function buildDomFromRuns(
  container: HTMLElement,
  runs: InlineRun[],
  defaults: DocumentDefaults,
  readOnly: boolean
): void {
  container.innerHTML = '';
  const nonOpaque = runs.filter((r) => r.kind !== 'opaque');
  if (nonOpaque.length === 0) {
    container.appendChild(document.createElement('br'));
    return;
  }
  let hasAnyText = false;
  for (const run of nonOpaque) {
    if (run.kind === 'break') {
      container.appendChild(document.createElement('br'));
      continue;
    }
    if (run.kind === 'tab') {
      const sp = document.createElement('span');
      sp.dataset.runId = run.id;
      sp.dataset.runKind = 'tab';
      sp.textContent = '\u00A0\u00A0\u00A0\u00A0';
      container.appendChild(sp);
      hasAnyText = true;
      continue;
    }
    if (run.text.length > 0) hasAnyText = true;
    const isLink = Boolean(run.hyperlink?.url);
    const el = isLink ? document.createElement('a') : document.createElement('span');
    el.dataset.runId = run.id;
    el.dataset.runStyle = JSON.stringify(run.style);
    if (isLink && run.hyperlink) {
      const aEl = el as HTMLAnchorElement;
      aEl.href = formatHyperlinkHref(run.hyperlink.url);
      aEl.dataset.linkUrl = run.hyperlink.url;
      if (readOnly) {
        aEl.target = '_blank';
        aEl.rel = 'noopener noreferrer';
      }
      aEl.title = `${run.hyperlink.url} (Ctrl+Click to open)`;
    }
    applyRunCss(el, run.style, defaults, isLink);
    el.textContent = run.text;
    container.appendChild(el);
  }
  if (!hasAnyText) {
    container.appendChild(document.createElement('br'));
  }
}

function parseRunsFromDom(container: HTMLElement, fallbackRuns: InlineRun[]): InlineRun[] {
  const runMap = new Map(fallbackRuns.map((r) => [r.id, r]));
  const baseStyle = fallbackRuns.find((r) => r.kind === 'text')?.style || {};
  const result: InlineRun[] = [];

  const walk = (node: Node, inheritedStyle: RunStyle, inheritedLink?: InlineRun['hyperlink'], rawRPrXml?: string) => {
    if (node.nodeType === Node.TEXT_NODE) {
      const txt = node.textContent || '';
      if (txt.length > 0) {
        result.push({
          id: createId('run'),
          kind: 'text',
          text: txt,
          style: { ...inheritedStyle },
          hyperlink: inheritedLink ? { ...inheritedLink } : undefined,
          rawRPrXml,
        });
      }
      return;
    }
    if (node.nodeType !== Node.ELEMENT_NODE) return;
    const el = node as HTMLElement;
    const tag = el.tagName.toLowerCase();

    if (tag === 'br') {
      // Ignore trailing <br> browser inserts in empty contentEditable
      if (el !== container.lastChild) {
        result.push({ id: createId('run'), kind: 'break', text: '\n', style: {} });
      }
      return;
    }

    if (el.dataset.runKind === 'tab') {
      result.push({ id: el.dataset.runId || createId('run'), kind: 'tab', text: '\t', style: {} });
      return;
    }

    const orig = el.dataset.runId ? runMap.get(el.dataset.runId) : undefined;
    let style = orig ? { ...orig.style } : { ...inheritedStyle };
    if (!orig && el.dataset.runStyle) {
      try {
        style = JSON.parse(el.dataset.runStyle) as RunStyle;
      } catch {
        // Ignore
      }
    }
    if (tag === 'b' || tag === 'strong') style.bold = true;
    if (tag === 'i' || tag === 'em') style.italic = true;
    if (tag === 'u') style.underline = true;

    let link = orig?.hyperlink || inheritedLink;
    if (tag === 'a' && (el.dataset.linkUrl || el.getAttribute('href'))) {
      link = { ...(link || {}), url: el.dataset.linkUrl || el.getAttribute('href') || '' };
    }

    for (let i = 0; i < el.childNodes.length; i++) {
      walk(el.childNodes[i], style, link, orig?.rawRPrXml);
    }
  };

  for (let i = 0; i < container.childNodes.length; i++) {
    walk(container.childNodes[i], baseStyle);
  }

  // Re-attach any opaque runs that were preserved at the end
  const opaqueRuns = fallbackRuns.filter((r) => r.kind === 'opaque');
  if (result.length === 0) {
    result.push({ id: createId('run'), kind: 'text', text: '', style: { ...baseStyle } });
  }
  return mergeAdjacentRuns([...result, ...opaqueRuns]);
}

function getCaretOffsetsInElement(root: HTMLElement): { start: number; end: number; text: string; activeRunId?: string; activeLinkUrl?: string } | null {
  const sel = window.getSelection();
  if (!sel || sel.rangeCount === 0) return null;
  const range = sel.getRangeAt(0);
  if (!root.contains(range.startContainer) || !root.contains(range.endContainer)) return null;

  const measureOffset = (targetNode: Node, targetOffset: number): number => {
    const r = document.createRange();
    r.selectNodeContents(root);
    r.setEnd(targetNode, targetOffset);
    return r.toString().length;
  };

  const start = measureOffset(range.startContainer, range.startOffset);
  const end = measureOffset(range.endContainer, range.endOffset);

  let el: Node | null = range.startContainer;
  let activeRunId: string | undefined;
  let activeLinkUrl: string | undefined;
  while (el && el !== root) {
    if (el.nodeType === Node.ELEMENT_NODE) {
      const htmlEl = el as HTMLElement;
      if (!activeRunId && htmlEl.dataset.runId) activeRunId = htmlEl.dataset.runId;
      if (!activeLinkUrl && htmlEl.dataset.linkUrl) activeLinkUrl = htmlEl.dataset.linkUrl;
    }
    el = el.parentNode;
  }

  return {
    start: Math.min(start, end),
    end: Math.max(start, end),
    text: range.toString(),
    activeRunId,
    activeLinkUrl,
  };
}

export const RichBlockEditor: React.FC<RichBlockEditorProps> = ({
  block,
  sectionId,
  location,
  defaults,
  readOnly,
  onEnterSplit,
  onBackspaceEmpty,
  onIndentChange,
  onEditLinkRequest,
}) => {
  const { setSelection, updateParagraphRuns, selection } = useDocumentStore();
  const mainRef = useRef<HTMLDivElement | null>(null);
  const rightRef = useRef<HTMLDivElement | null>(null);
  const isLocalTyping = useRef(false);

  const tabIdx = block.runs.findIndex((r) => r.kind === 'tab');
  const hasSplitTab = tabIdx >= 0 && block.style.tabStops?.some((t) => t.align === 'right');

  const runsSignature = JSON.stringify(block.runs.map((r) => ({ k: r.kind, t: r.text, s: r.style, h: r.hyperlink?.url })));

  useLayoutEffect(() => {
    if (hasSplitTab) {
      if (mainRef.current && (!isLocalTyping.current || document.activeElement !== mainRef.current)) {
        buildDomFromRuns(mainRef.current, block.runs.slice(0, tabIdx), defaults, readOnly);
      }
      if (rightRef.current && (!isLocalTyping.current || document.activeElement !== rightRef.current)) {
        buildDomFromRuns(rightRef.current, block.runs.slice(tabIdx + 1), defaults, readOnly);
      }
    } else if (mainRef.current) {
      if (!isLocalTyping.current || document.activeElement !== mainRef.current) {
        buildDomFromRuns(mainRef.current, block.runs, defaults, readOnly);
      }
    }
    isLocalTyping.current = false;
  }, [runsSignature, hasSplitTab, tabIdx, defaults, readOnly]);

  const handleSelectionSync = useCallback(
    (el: HTMLElement | null) => {
      if (!el || readOnly) return;
      const info = getCaretOffsetsInElement(el);
      if (!info) return;
      setSelection({
        blockId: block.id,
        sectionId,
        location,
        startOffset: info.start,
        endOffset: info.end,
        selectedText: info.text,
        activeRunId: info.activeRunId,
        activeLinkUrl: info.activeLinkUrl,
      });
    },
    [block.id, location, readOnly, sectionId, setSelection]
  );

  const handleInput = useCallback(() => {
    isLocalTyping.current = true;
    if (hasSplitTab) {
      const leftRuns = mainRef.current ? parseRunsFromDom(mainRef.current, block.runs.slice(0, tabIdx)) : [];
      const tabRun = block.runs[tabIdx];
      const rightRuns = rightRef.current ? parseRunsFromDom(rightRef.current, block.runs.slice(tabIdx + 1)) : [];
      updateParagraphRuns(block.id, [...leftRuns, tabRun, ...rightRuns], true);
      return;
    }
    if (mainRef.current) {
      const nextRuns = parseRunsFromDom(mainRef.current, block.runs);
      updateParagraphRuns(block.id, nextRuns, true);
    }
  }, [block.id, block.runs, hasSplitTab, tabIdx, updateParagraphRuns]);

  const handleKeyDown = useCallback(
    (e: React.KeyboardEvent<HTMLDivElement>) => {
      if (readOnly) return;

      if (e.key === 'Tab') {
        if (block.style.listType === 'bullet' || block.style.listType === 'numbered') {
          e.preventDefault();
          onIndentChange?.(block.id, e.shiftKey ? -18 : 18);
          return;
        }
      }

      if (e.key === 'Enter' && !e.shiftKey && !hasSplitTab) {
        e.preventDefault();
        const el = mainRef.current;
        if (!el) return;
        const caret = getCaretOffsetsInElement(el);
        const curRuns = parseRunsFromDom(el, block.runs);
        const totalText = curRuns.map((r) => r.text).join('');
        const splitPos = caret ? caret.start : totalText.length;

        const beforeRuns: InlineRun[] = [];
        const afterRuns: InlineRun[] = [];
        let cursor = 0;

        for (const r of curRuns) {
          if (r.kind !== 'text') {
            (cursor <= splitPos ? beforeRuns : afterRuns).push(r);
            cursor += 1;
            continue;
          }
          const len = r.text.length;
          const rEnd = cursor + len;
          if (rEnd <= splitPos) {
            beforeRuns.push(r);
          } else if (cursor >= splitPos) {
            afterRuns.push(r);
          } else {
            const cut = splitPos - cursor;
            if (cut > 0) beforeRuns.push({ ...r, id: createId('run'), text: r.text.slice(0, cut) });
            if (cut < len) afterRuns.push({ ...r, id: createId('run'), text: r.text.slice(cut) });
          }
          cursor = rEnd;
        }

        const baseStyle = curRuns.find((r) => r.kind === 'text')?.style || {};
        if (beforeRuns.length === 0) beforeRuns.push({ id: createId('run'), kind: 'text', text: '', style: { ...baseStyle } });
        if (afterRuns.length === 0) afterRuns.push({ id: createId('run'), kind: 'text', text: '', style: { ...baseStyle } });
        onEnterSplit?.(block.id, beforeRuns, afterRuns);
        return;
      }

      if (e.key === 'Backspace' && !hasSplitTab) {
        const el = mainRef.current;
        if (!el) return;
        const caret = getCaretOffsetsInElement(el);
        const text = el.textContent || '';
        if (caret && caret.start === 0 && caret.end === 0 && text.trim().length === 0) {
          e.preventDefault();
          onBackspaceEmpty?.(block.id);
        }
      }
    },
    [block.id, block.runs, block.style.listType, hasSplitTab, onBackspaceEmpty, onEnterSplit, onIndentChange, readOnly]
  );

  const handlePaste = useCallback(
    (e: React.ClipboardEvent<HTMLDivElement>) => {
      if (readOnly) return;
      const html = e.clipboardData.getData('text/html');
      const plain = e.clipboardData.getData('text/plain');
      if (html && /<(b|strong|i|em|u|a)\b/i.test(html)) {
        e.preventDefault();
        const doc = new DOMParser().parseFromString(html, 'text/html');
        // Strip unsafe scripts/styles and paste sanitized inline formatting via Selection API
        const frag = document.createDocumentFragment();
        const walkClean = (node: Node, target: Node) => {
          if (node.nodeType === Node.TEXT_NODE) {
            target.appendChild(document.createTextNode(node.textContent || ''));
          } else if (node.nodeType === Node.ELEMENT_NODE) {
            const el = node as HTMLElement;
            const tag = el.tagName.toLowerCase();
            if (['script', 'style', 'meta', 'link'].includes(tag)) return;
            if (['b', 'strong', 'i', 'em', 'u', 'a'].includes(tag)) {
              const cleanEl = document.createElement(tag);
              if (tag === 'a' && el.getAttribute('href')) {
                cleanEl.setAttribute('href', el.getAttribute('href')!);
                cleanEl.dataset.linkUrl = el.getAttribute('href')!;
              }
              el.childNodes.forEach((c) => walkClean(c, cleanEl));
              target.appendChild(cleanEl);
            } else {
              el.childNodes.forEach((c) => walkClean(c, target));
            }
          }
        };
        doc.body.childNodes.forEach((c) => walkClean(c, frag));
        const sel = window.getSelection();
        if (sel && sel.rangeCount > 0) {
          const range = sel.getRangeAt(0);
          range.deleteContents();
          range.insertNode(frag);
          range.collapse(false);
          handleInput();
        }
        return;
      }
      if (plain) {
        e.preventDefault();
        document.execCommand('insertText', false, plain.replace(/\r/g, ''));
      }
    },
    [handleInput, readOnly]
  );

  const handleClick = useCallback(
    (e: React.MouseEvent<HTMLDivElement>) => {
      const target = e.target as HTMLElement;
      const anchor = target.closest('a');
      if (anchor) {
        const url = anchor.dataset.linkUrl || anchor.getAttribute('href') || '';
        if (readOnly || e.ctrlKey || e.metaKey) {
          if (readOnly) return; // let native target="_blank" open
          e.preventDefault();
          window.open(formatHyperlinkHref(url), '_blank', 'noopener,noreferrer');
          return;
        }
        e.preventDefault();
        handleSelectionSync(mainRef.current);
        onEditLinkRequest?.(block.id, anchor.dataset.runId, url, anchor.textContent || '');
      }
    },
    [block.id, handleSelectionSync, onEditLinkRequest, readOnly]
  );

  // Sync focus highlight
  useEffect(() => {
    // No-op: CSS handles active ring via selection.blockId
  }, [selection.blockId]);

  const isSelected =
    !readOnly &&
    (Boolean(selection.selectAll) ||
      selection.blockId === block.id ||
      selection.selectedBlockIds.includes(block.id));
  const st = block.style;

  const blockCss: React.CSSProperties = {
    position: 'relative',
    marginTop: `${ptToPx(st.spaceBeforePt || 0)}px`,
    marginBottom: `${ptToPx(st.spaceAfterPt ?? defaults.spaceAfterPt)}px`,
    marginLeft: st.indentLeftPt ? `${ptToPx(st.indentLeftPt)}px` : undefined,
    textIndent: st.indentFirstLinePt ? `${ptToPx(st.indentFirstLinePt)}px` : undefined,
    lineHeight: st.lineHeight || defaults.lineHeight,
    textAlign: st.align || 'left',
    backgroundColor: st.shadingColor || undefined,
    borderBottom: st.border?.bottom
      ? `${ptToPx(st.border.bottom.sizePt)}px solid ${st.border.bottom.color}`
      : undefined,
    borderTop: st.border?.top
      ? `${ptToPx(st.border.top.sizePt)}px solid ${st.border.top.color}`
      : undefined,
    paddingBottom: st.border?.bottom ? '2px' : undefined,
    minHeight: `${ptToPx(defaults.fontSizePt) * 1.1}px`,
  };

  const markerText =
    st.listType === 'bullet' ? '•' : st.listType === 'numbered' ? `${st.listIndex || 1}.` : null;
  const markerOffsetPx = ptToPx(st.indentHangingPt || (st.listType === 'numbered' ? 14 : 11));
  const markerFontPt = block.runs[0]?.style.fontSizePt || defaults.fontSizePt;

  return (
    <div
      data-block-id={block.id}
      data-block-kind="paragraph"
      className={`resume-block ${isSelected ? 'is-focused' : ''} ${readOnly ? 'is-readonly' : ''}`}
      style={blockCss}
    >
      {markerText && (
        <span
          className="resume-list-marker"
          contentEditable={false}
          style={{
            position: 'absolute',
            left: `-${markerOffsetPx}px`,
            fontFamily: `"${block.runs[0]?.style.fontFamily || defaults.fontFamily}", sans-serif`,
            fontSize: `${ptToPx(markerFontPt)}px`,
            color: block.runs[0]?.style.color || defaults.color,
            userSelect: 'none',
          }}
        >
          {markerText}
        </span>
      )}

      {hasSplitTab ? (
        <div className="resume-tab-row" style={{ display: 'flex', justifyContent: 'space-between', alignItems: 'baseline', gap: '8px' }}>
          <div
            ref={mainRef}
            className="resume-editable"
            contentEditable={!readOnly}
            suppressContentEditableWarning
            onInput={handleInput}
            onFocus={() => handleSelectionSync(mainRef.current)}
            onMouseUp={() => handleSelectionSync(mainRef.current)}
            onKeyUp={() => handleSelectionSync(mainRef.current)}
            onPaste={handlePaste}
            onClick={handleClick}
            style={{ outline: 'none', flex: '1 1 auto', minWidth: '40px' }}
          />
          <div
            ref={rightRef}
            className="resume-editable"
            contentEditable={!readOnly}
            suppressContentEditableWarning
            onInput={handleInput}
            onFocus={() => handleSelectionSync(rightRef.current)}
            onMouseUp={() => handleSelectionSync(rightRef.current)}
            onKeyUp={() => handleSelectionSync(rightRef.current)}
            onPaste={handlePaste}
            onClick={handleClick}
            style={{ outline: 'none', textAlign: 'right', flexShrink: 0 }}
          />
        </div>
      ) : (
        <div
          ref={mainRef}
          className="resume-editable"
          contentEditable={!readOnly}
          suppressContentEditableWarning
          onInput={handleInput}
          onFocus={() => handleSelectionSync(mainRef.current)}
          onMouseUp={() => handleSelectionSync(mainRef.current)}
          onKeyUp={() => handleSelectionSync(mainRef.current)}
          onKeyDown={handleKeyDown}
          onPaste={handlePaste}
          onClick={handleClick}
          style={{ outline: 'none', whiteSpace: 'pre-wrap', wordBreak: 'break-word' }}
        />
      )}
    </div>
  );
};
