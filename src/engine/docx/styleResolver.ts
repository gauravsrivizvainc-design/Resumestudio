import { ParagraphBorder, ParagraphStyle, RunStyle, TabStop, TextAlign } from '../../types/document';
import { normalizeHexColor, twipsToPt } from '../../utils/documentHelpers';
import { NS_A, NS_W, xmlAttr, xmlChild, xmlChildren } from './ooxmlUtils';

export interface ThemeContext {
  colors: Record<string, string>;
  majorFont: string;
  minorFont: string;
}

export interface NumberingLevelInfo {
  isBullet: boolean;
  indentLeftPt?: number;
  indentHangingPt?: number;
}

export interface StyleDefinition {
  id: string;
  type: 'paragraph' | 'character' | 'table' | 'numbering';
  basedOn?: string;
  pPr: Element | null;
  rPr: Element | null;
}

export interface ResolvedDocxContext {
  theme: ThemeContext;
  docDefaultsPPr: Element | null;
  docDefaultsRPr: Element | null;
  styles: Map<string, StyleDefinition>;
  numbering: Map<string, Map<number, NumberingLevelInfo>>;
  rels: Map<string, string>;
}

export function parseThemeXml(themeDoc: Document | null): ThemeContext {
  const ctx: ThemeContext = {
    colors: {
      dk1: '#000000',
      lt1: '#FFFFFF',
      dk2: '#1F497D',
      lt2: '#EEECE1',
      accent1: '#4F81BD',
      accent2: '#C0504D',
      accent3: '#9BBB59',
      accent4: '#8064A2',
      accent5: '#4BACC6',
      accent6: '#F79646',
      hlink: '#0563C1',
    },
    majorFont: 'Calibri',
    minorFont: 'Calibri',
  };
  if (!themeDoc) return ctx;

  const clrScheme = themeDoc.getElementsByTagNameNS(NS_A, 'clrScheme')[0];
  if (clrScheme) {
    for (const child of xmlChildren(clrScheme)) {
      const srgb = xmlChild(child, 'srgbClr');
      const sys = xmlChild(child, 'sysClr');
      const val = srgb?.getAttribute('val') || sys?.getAttribute('lastClr');
      const hex = normalizeHexColor(val);
      if (hex) ctx.colors[child.localName] = hex;
    }
  }

  const fontScheme = themeDoc.getElementsByTagNameNS(NS_A, 'fontScheme')[0];
  if (fontScheme) {
    const major = xmlChild(fontScheme, 'majorFont');
    const minor = xmlChild(fontScheme, 'minorFont');
    const mjLatin = xmlChild(major, 'latin')?.getAttribute('typeface');
    const mnLatin = xmlChild(minor, 'latin')?.getAttribute('typeface');
    if (mjLatin) ctx.majorFont = mjLatin;
    if (mnLatin) ctx.minorFont = mnLatin;
  }
  return ctx;
}

export function parseRelsXml(relsDoc: Document | null): Map<string, string> {
  const map = new Map<string, string>();
  if (!relsDoc) return map;
  const rels = relsDoc.getElementsByTagName('Relationship');
  for (let i = 0; i < rels.length; i++) {
    const rel = rels[i];
    const id = rel.getAttribute('Id');
    const target = rel.getAttribute('Target');
    if (id && target) map.set(id, target);
  }
  return map;
}

export function parseStylesXml(stylesDoc: Document | null): {
  docDefaultsPPr: Element | null;
  docDefaultsRPr: Element | null;
  styles: Map<string, StyleDefinition>;
} {
  const styles = new Map<string, StyleDefinition>();
  let docDefaultsPPr: Element | null = null;
  let docDefaultsRPr: Element | null = null;
  if (!stylesDoc) return { docDefaultsPPr, docDefaultsRPr, styles };

  const dd = stylesDoc.getElementsByTagNameNS(NS_W, 'docDefaults')[0];
  if (dd) {
    docDefaultsRPr = xmlChild(xmlChild(dd, 'rPrDefault'), 'rPr');
    docDefaultsPPr = xmlChild(xmlChild(dd, 'pPrDefault'), 'pPr');
  }

  const styleEls = stylesDoc.getElementsByTagNameNS(NS_W, 'style');
  for (let i = 0; i < styleEls.length; i++) {
    const el = styleEls[i];
    const id = xmlAttr(el, 'styleId');
    if (!id) continue;
    const type = (xmlAttr(el, 'type') as StyleDefinition['type']) || 'paragraph';
    const basedOn = xmlAttr(xmlChild(el, 'basedOn'), 'val') || undefined;
    styles.set(id, {
      id,
      type,
      basedOn,
      pPr: xmlChild(el, 'pPr'),
      rPr: xmlChild(el, 'rPr'),
    });
  }
  return { docDefaultsPPr, docDefaultsRPr, styles };
}

export function parseNumberingXml(numDoc: Document | null): Map<string, Map<number, NumberingLevelInfo>> {
  const result = new Map<string, Map<number, NumberingLevelInfo>>();
  if (!numDoc) return result;

  const abstracts = new Map<string, Map<number, NumberingLevelInfo>>();
  const absEls = numDoc.getElementsByTagNameNS(NS_W, 'abstractNum');
  for (let i = 0; i < absEls.length; i++) {
    const absEl = absEls[i];
    const absId = xmlAttr(absEl, 'abstractNumId');
    if (!absId) continue;
    const lvlMap = new Map<number, NumberingLevelInfo>();
    for (const child of xmlChildren(absEl)) {
      if (child.localName !== 'lvl') continue;
      const ilvl = Number(xmlAttr(child, 'ilvl') ?? '0');
      const numFmt = xmlAttr(xmlChild(child, 'numFmt'), 'val') || 'bullet';
      const ind = xmlChild(xmlChild(child, 'pPr'), 'ind');
      const leftRaw = xmlAttr(ind, 'left') ?? xmlAttr(ind, 'start');
      const hangRaw = xmlAttr(ind, 'hanging');
      lvlMap.set(ilvl, {
        isBullet: numFmt === 'bullet' || numFmt === 'none',
        indentLeftPt: leftRaw ? twipsToPt(Number(leftRaw)) : undefined,
        indentHangingPt: hangRaw ? twipsToPt(Number(hangRaw)) : undefined,
      });
    }
    abstracts.set(absId, lvlMap);
  }

  const numEls = numDoc.getElementsByTagNameNS(NS_W, 'num');
  for (let i = 0; i < numEls.length; i++) {
    const numEl = numEls[i];
    const numId = xmlAttr(numEl, 'numId');
    const absId = xmlAttr(xmlChild(numEl, 'abstractNumId'), 'val');
    if (numId && absId && abstracts.has(absId)) {
      result.set(numId, abstracts.get(absId)!);
    }
  }
  return result;
}

function resolveColor(colorEl: Element | null, theme: ThemeContext): string | undefined {
  if (!colorEl) return undefined;
  const val = xmlAttr(colorEl, 'val');
  const hex = normalizeHexColor(val);
  if (hex) return hex;
  const themeColor = xmlAttr(colorEl, 'themeColor');
  if (themeColor && theme.colors[themeColor]) {
    return theme.colors[themeColor];
  }
  return undefined;
}

function resolveFont(rFontsEl: Element | null, theme: ThemeContext): string | undefined {
  if (!rFontsEl) return undefined;
  const themeFont = xmlAttr(rFontsEl, 'asciiTheme') || xmlAttr(rFontsEl, 'hAnsiTheme');
  if (themeFont) {
    if (themeFont.startsWith('major')) return theme.majorFont;
    if (themeFont.startsWith('minor')) return theme.minorFont;
  }
  return xmlAttr(rFontsEl, 'ascii') || xmlAttr(rFontsEl, 'hAnsi') || xmlAttr(rFontsEl, 'cs') || undefined;
}

function readRPrIntoStyle(rPr: Element | null, target: RunStyle, theme: ThemeContext): void {
  if (!rPr) return;
  const boolTag = (name: string): boolean | undefined => {
    const el = xmlChild(rPr, name);
    if (!el) return undefined;
    const v = xmlAttr(el, 'val');
    return v !== '0' && v !== 'false';
  };

  const b = boolTag('b');
  if (b !== undefined) target.bold = b;
  const i = boolTag('i');
  if (i !== undefined) target.italic = i;
  const caps = boolTag('caps');
  if (caps !== undefined) target.allCaps = caps;
  const strike = boolTag('strike');
  if (strike !== undefined) target.strike = strike;

  const uEl = xmlChild(rPr, 'u');
  if (uEl) {
    const uVal = xmlAttr(uEl, 'val');
    target.underline = uVal !== 'none' && uVal !== '0' && uVal !== 'false';
  }

  const szEl = xmlChild(rPr, 'sz');
  if (szEl) {
    const v = Number(xmlAttr(szEl, 'val'));
    if (!Number.isNaN(v) && v > 0) target.fontSizePt = v / 2;
  }

  const font = resolveFont(xmlChild(rPr, 'rFonts'), theme);
  if (font) target.fontFamily = font;

  const color = resolveColor(xmlChild(rPr, 'color'), theme);
  if (color) target.color = color;

  const spEl = xmlChild(rPr, 'spacing');
  if (spEl) {
    const v = Number(xmlAttr(spEl, 'val'));
    if (!Number.isNaN(v)) target.letterSpacingPt = twipsToPt(v);
  }
}

function readPPrIntoStyle(
  pPr: Element | null,
  target: ParagraphStyle,
  ctx: ResolvedDocxContext
): void {
  if (!pPr) return;

  const jc = xmlChild(pPr, 'jc');
  if (jc) {
    const val = xmlAttr(jc, 'val');
    const alignMap: Record<string, TextAlign> = {
      left: 'left',
      start: 'left',
      center: 'center',
      right: 'right',
      end: 'right',
      both: 'justify',
      distribute: 'justify',
    };
    if (val && alignMap[val]) target.align = alignMap[val];
  }

  const sp = xmlChild(pPr, 'spacing');
  if (sp) {
    const bef = xmlAttr(sp, 'before');
    if (bef !== null && !Number.isNaN(Number(bef))) target.spaceBeforePt = twipsToPt(Number(bef));
    const aft = xmlAttr(sp, 'after');
    if (aft !== null && !Number.isNaN(Number(aft))) target.spaceAfterPt = twipsToPt(Number(aft));
    const ln = xmlAttr(sp, 'line');
    const rule = xmlAttr(sp, 'lineRule') || 'auto';
    if (ln !== null && !Number.isNaN(Number(ln))) {
      const n = Number(ln);
      if (rule === 'auto') {
        target.lineHeight = Math.max(0.9, Math.min(3, Number((n / 240).toFixed(2))));
      } else {
        target.lineHeight = Math.max(0.9, Math.min(3, Number((twipsToPt(n) / 11).toFixed(2))));
      }
    }
  }

  const ind = xmlChild(pPr, 'ind');
  if (ind) {
    const left = xmlAttr(ind, 'left') ?? xmlAttr(ind, 'start');
    if (left !== null && !Number.isNaN(Number(left))) target.indentLeftPt = twipsToPt(Number(left));
    const hang = xmlAttr(ind, 'hanging');
    if (hang !== null && !Number.isNaN(Number(hang))) target.indentHangingPt = twipsToPt(Number(hang));
    const first = xmlAttr(ind, 'firstLine');
    if (first !== null && !Number.isNaN(Number(first))) target.indentFirstLinePt = twipsToPt(Number(first));
  }

  const numPr = xmlChild(pPr, 'numPr');
  if (numPr) {
    const numId = xmlAttr(xmlChild(numPr, 'numId'), 'val');
    const ilvl = Number(xmlAttr(xmlChild(numPr, 'ilvl'), 'val') ?? '0');
    if (numId === '0') {
      target.listType = 'none';
    } else if (numId) {
      target.listNumId = numId;
      target.listLevel = ilvl;
      const lvlInfo = ctx.numbering.get(numId)?.get(ilvl);
      target.listType = lvlInfo ? (lvlInfo.isBullet ? 'bullet' : 'numbered') : 'bullet';
      if (target.indentLeftPt === undefined && lvlInfo?.indentLeftPt !== undefined) {
        target.indentLeftPt = lvlInfo.indentLeftPt;
      }
      if (target.indentHangingPt === undefined && lvlInfo?.indentHangingPt !== undefined) {
        target.indentHangingPt = lvlInfo.indentHangingPt;
      }
    }
  }

  const pBdr = xmlChild(pPr, 'pBdr');
  if (pBdr) {
    const border: ParagraphBorder = { ...(target.border || {}) };
    const bot = xmlChild(pBdr, 'bottom');
    if (bot && xmlAttr(bot, 'val') !== 'none') {
      border.bottom = {
        color: resolveColor(bot, ctx.theme) || normalizeHexColor(xmlAttr(bot, 'color')) || '#000000',
        sizePt: Math.max(0.5, Number(xmlAttr(bot, 'sz') || '6') / 8),
        style: xmlAttr(bot, 'val') || 'single',
      };
    }
    const top = xmlChild(pBdr, 'top');
    if (top && xmlAttr(top, 'val') !== 'none') {
      border.top = {
        color: resolveColor(top, ctx.theme) || normalizeHexColor(xmlAttr(top, 'color')) || '#000000',
        sizePt: Math.max(0.5, Number(xmlAttr(top, 'sz') || '6') / 8),
        style: xmlAttr(top, 'val') || 'single',
      };
    }
    if (border.bottom || border.top) target.border = border;
  }

  const shd = xmlChild(pPr, 'shd');
  if (shd) {
    const fill = normalizeHexColor(xmlAttr(shd, 'fill'));
    if (fill) target.shadingColor = fill;
  }

  if (xmlChild(pPr, 'keepNext')) target.keepNext = true;
  if (xmlChild(pPr, 'keepLines')) target.keepLines = true;
  if (xmlChild(pPr, 'pageBreakBefore')) target.pageBreakBefore = true;

  const tabsEl = xmlChild(pPr, 'tabs');
  if (tabsEl) {
    const tabs: TabStop[] = [];
    for (const t of xmlChildren(tabsEl)) {
      if (t.localName !== 'tab') continue;
      const val = xmlAttr(t, 'val') || 'left';
      const pos = Number(xmlAttr(t, 'pos') || '0');
      if (val !== 'clear' && pos > 0) {
        tabs.push({
          posPt: twipsToPt(pos),
          align: (val === 'center' || val === 'right' || val === 'decimal' ? val : 'left'),
          leader: xmlAttr(t, 'leader') || undefined,
        });
      }
    }
    if (tabs.length) target.tabStops = tabs;
  }
}

function getStyleChain(styleId: string | undefined, styles: Map<string, StyleDefinition>): StyleDefinition[] {
  const chain: StyleDefinition[] = [];
  const seen = new Set<string>();
  let curId = styleId;
  while (curId && !seen.has(curId)) {
    seen.add(curId);
    const def = styles.get(curId);
    if (!def) break;
    chain.unshift(def);
    curId = def.basedOn;
  }
  return chain;
}

export function resolveParagraphStyle(pPr: Element | null, ctx: ResolvedDocxContext): ParagraphStyle {
  const style: ParagraphStyle = {};
  readPPrIntoStyle(ctx.docDefaultsPPr, style, ctx);

  const normalDef = ctx.styles.get('Normal');
  if (normalDef) readPPrIntoStyle(normalDef.pPr, style, ctx);

  const styleId = xmlAttr(xmlChild(pPr, 'pStyle'), 'val') || undefined;
  if (styleId) {
    style.styleId = styleId;
    for (const def of getStyleChain(styleId, ctx.styles)) {
      readPPrIntoStyle(def.pPr, style, ctx);
    }
  }
  readPPrIntoStyle(pPr, style, ctx);
  return style;
}

export function resolveRunStyle(
  rPr: Element | null,
  pPr: Element | null,
  ctx: ResolvedDocxContext
): RunStyle {
  const style: RunStyle = {};
  readRPrIntoStyle(ctx.docDefaultsRPr, style, ctx.theme);

  const normalDef = ctx.styles.get('Normal');
  if (normalDef) readRPrIntoStyle(normalDef.rPr, style, ctx.theme);

  const pStyleId = xmlAttr(xmlChild(pPr, 'pStyle'), 'val') || undefined;
  if (pStyleId) {
    for (const def of getStyleChain(pStyleId, ctx.styles)) {
      readRPrIntoStyle(def.rPr, style, ctx.theme);
    }
  }
  readRPrIntoStyle(xmlChild(pPr, 'rPr'), style, ctx.theme);

  const rStyleId = xmlAttr(xmlChild(rPr, 'rStyle'), 'val') || undefined;
  if (rStyleId) {
    for (const def of getStyleChain(rStyleId, ctx.styles)) {
      readRPrIntoStyle(def.rPr, style, ctx.theme);
    }
  }
  readRPrIntoStyle(rPr, style, ctx.theme);
  return style;
}
