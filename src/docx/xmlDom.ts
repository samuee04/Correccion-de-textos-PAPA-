export const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
export const XML_NS = 'http://www.w3.org/XML/1998/namespace';
export const RELS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships';
export const CT_NS = 'http://schemas.openxmlformats.org/package/2006/content-types';
export const COMMENTS_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments';
export const COMMENTS_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml';

export interface XmlDomAdapter {
  DOMParser: new () => DOMParser;
  XMLSerializer: new () => XMLSerializer;
}

let customAdapter: XmlDomAdapter | null = null;

export function setXmlDomAdapter(adapter: XmlDomAdapter): void {
  customAdapter = adapter;
}

function getAdapter(): XmlDomAdapter {
  if (customAdapter) return customAdapter;
  if (typeof globalThis.DOMParser !== 'undefined' && typeof globalThis.XMLSerializer !== 'undefined') {
    return {
      DOMParser: globalThis.DOMParser,
      XMLSerializer: globalThis.XMLSerializer,
    };
  }
  throw new Error('No hay disponible un parser XML (DOMParser / XMLSerializer).');
}

export function parseXml(xmlString: string): Document {
  const { DOMParser: Parser } = getAdapter();
  const doc = new Parser().parseFromString(xmlString, 'application/xml');
  const parserError = doc.getElementsByTagName('parsererror');
  if (parserError && parserError.length > 0) {
    throw new Error('Error al interpretar la estructura XML del documento Word.');
  }
  return doc;
}

export function serializeXml(doc: Document): string {
  const { XMLSerializer: Serializer } = getAdapter();
  const serialized = new Serializer().serializeToString(doc);
  if (serialized.startsWith('<?xml')) {
    return serialized;
  }
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${serialized}`;
}

export function isElement(node: Node | null | undefined): node is Element {
  return Boolean(node && node.nodeType === 1);
}

export function getLocalName(el: Element): string {
  return el.localName || el.tagName.replace(/^[^:]+:/, '');
}

export function childElements(parent: Node): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i];
    if (isElement(child)) out.push(child);
  }
  return out;
}

export function findDirectChild(parent: Element, localName: string): Element | null {
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i];
    if (isElement(child) && getLocalName(child) === localName) {
      return child;
    }
  }
  return null;
}

export function findDirectChildren(parent: Element, localName: string): Element[] {
  const out: Element[] = [];
  for (let i = 0; i < parent.childNodes.length; i++) {
    const child = parent.childNodes[i];
    if (isElement(child) && getLocalName(child) === localName) {
      out.push(child);
    }
  }
  return out;
}

export function getElementsByLocalName(root: Document | Element, localName: string): Element[] {
  const byNs = root.getElementsByTagNameNS(W_NS, localName);
  if (byNs && byNs.length > 0) {
    return Array.from(byNs);
  }
  const byTag = root.getElementsByTagName(`w:${localName}`);
  if (byTag && byTag.length > 0) {
    return Array.from(byTag);
  }
  const all = root.getElementsByTagName('*');
  const matched: Element[] = [];
  for (let i = 0; i < all.length; i++) {
    const el = all[i];
    if (getLocalName(el) === localName) {
      matched.push(el);
    }
  }
  return matched;
}

export function getWAttr(el: Element, attrLocalName: string): string | null {
  const nsVal = el.getAttributeNS(W_NS, attrLocalName);
  if (nsVal !== null && nsVal !== '') return nsVal;
  const prefixed = el.getAttribute(`w:${attrLocalName}`);
  if (prefixed !== null && prefixed !== '') return prefixed;
  const plain = el.getAttribute(attrLocalName);
  return plain !== null && plain !== '' ? plain : null;
}

export function setWAttr(el: Element, attrLocalName: string, value: string): void {
  el.setAttributeNS(W_NS, `w:${attrLocalName}`, value);
}

export function createWElement(doc: Document, localName: string): Element {
  return doc.createElementNS(W_NS, `w:${localName}`);
}

export function setTextContentPreservingSpaces(textEl: Element, text: string): void {
  textEl.textContent = text;
  if (/^\s|\s$/.test(text)) {
    textEl.setAttributeNS(XML_NS, 'xml:space', 'preserve');
  } else {
    textEl.removeAttributeNS(XML_NS, 'space');
    textEl.removeAttribute('xml:space');
  }
}
