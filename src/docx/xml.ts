/** Small helpers for WordprocessingML, shared by the reader and the converter. */

import { DOMParser, XMLSerializer, type Document, type Element } from "@xmldom/xmldom";

export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
export const A = "http://schemas.openxmlformats.org/drawingml/2006/main";

export function parseXml(xml: string): Document {
  return new DOMParser().parseFromString(xml, "text/xml");
}

export function serializeXml(doc: Document): string {
  return new XMLSerializer().serializeToString(doc);
}

export function isW(el: Element, name: string): boolean {
  return el.namespaceURI === W && el.localName === name;
}

/** Child elements, or only those named w:name. */
export function children(el: Element, name?: string): Element[] {
  const out: Element[] = [];
  for (let n = el.firstChild; n; n = n.nextSibling) {
    if (n.nodeType === 1 && (!name || isW(n as Element, name))) out.push(n as Element);
  }
  return out;
}

/** The first element down a path of w: names. */
export function child(el: Element | undefined, ...path: string[]): Element | undefined {
  for (const name of path) {
    if (!el) return undefined;
    el = children(el, name)[0];
  }
  return el;
}

export function attr(el: Element | undefined, name: string): string | undefined {
  return el?.getAttributeNS(W, name) || undefined;
}
