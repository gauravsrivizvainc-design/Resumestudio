export const NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const NS_XML = 'http://www.w3.org/XML/1998/namespace';
export const NS_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';

export function xmlChildren(el: Element | null | undefined): Element[] {
  if (!el) return [];
  const res: Element[] = [];
  for (let i = 0; i < el.childNodes.length; i++) {
    const node = el.childNodes[i];
    if (node.nodeType === 1) res.push(node as Element);
  }
  return res;
}

export function xmlChild(el: Element | null | undefined, localName: string): Element | null {
  if (!el) return null;
  for (let i = 0; i < el.childNodes.length; i++) {
    const node = el.childNodes[i];
    if (node.nodeType === 1 && (node as Element).localName === localName) {
      return node as Element;
    }
  }
  return null;
}

export function xmlAttr(el: Element | null | undefined, name: string): string | null {
  if (!el) return null;
  return (
    el.getAttribute(`w:${name}`) ??
    el.getAttributeNS(NS_W, name) ??
    el.getAttribute(`r:${name}`) ??
    el.getAttributeNS(NS_R, name) ??
    el.getAttribute(name)
  );
}

export function serializeXml(node: Node | null | undefined): string {
  if (!node) return '';
  return new XMLSerializer().serializeToString(node);
}

export function escapeXml(str: string): string {
  return str
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

export const SECTION_HEADING_KW =
  /^(professional|work|career|technical|core|key|academic|relevant|personal|selected|additional)?\s*(summary|profile|objective|about\s*me|skills|technical\s*skills|core\s*competencies|experience|work\s*experience|employment|employment\s*history|education|projects?|certifications?|licenses?|achievements|accomplishments|awards|honors|languages|interests|publications|references|qualifications|history|competencies|training|professional\s*training|volunteering|volunteer\s*experience|leadership)(\s*(&|and)\s*\w+)?(\s+(summary|experience|history|skills))?$/i;

export function isLikelyHeadingText(text: string): boolean {
  const clean = text.replace(/[:：]+$/, '').trim();
  if (!clean || clean.length < 2 || clean.length > 52) return false;
  if (/^[•·▪●◦‣■□➢➤\-–—*]\s/.test(clean)) return false;
  if (SECTION_HEADING_KW.test(clean)) return true;
  const words = clean.split(/\s+/);
  const isAllCaps = clean === clean.toUpperCase() && /[A-Z]{3}/.test(clean) && !/[@|\d]/.test(clean) && words.length <= 5;
  return isAllCaps;
}
