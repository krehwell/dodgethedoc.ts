// Small helpers for reading WordprocessingML. Elements are matched by local name
// ("p" for <w:p>), so the namespace prefix a file happens to use does not matter.

export const parseXml = (text: string) => new DOMParser().parseFromString(text, "application/xml");

// Name without the prefix. Not every XML parser strips it from localName.
const local = (name: string) => name.slice(name.indexOf(":") + 1);
export const tag = (element: Element) => local(element.localName);

export const children = (parent: Element, name?: string): Element[] =>
  [...parent.children].filter((element) => !name || tag(element) === name);

export const child = (parent: Element | undefined | null, name: string): Element | undefined =>
  parent ? [...parent.children].find((element) => tag(element) === name) : undefined;

// Every element below `parent`, in document order. With `name`, only those elements.
export function descendants(parent: Element | Document, name?: string): Element[] {
  const found: Element[] = [];
  const visit = (element: Element) => {
    if (!name || tag(element) === name) found.push(element);
    for (const next of element.children) visit(next);
  };
  for (const element of parent.children) visit(element);
  return found;
}

// The nearest element around `element` with this name.
export function ancestor(element: Element, name: string): Element | undefined {
  for (let parent = element.parentElement; parent; parent = parent.parentElement) {
    if (tag(parent) === name) return parent;
  }
  return undefined;
}

export const hasAncestor = (element: Element, name: string) => ancestor(element, name) !== undefined;

// Attribute by local name ("val" for w:val).
export function attr(element: Element | undefined | null, name: string): string | undefined {
  if (!element) return undefined;
  for (const attribute of element.attributes) {
    if (local(attribute.name) === name) return attribute.value;
  }
  return undefined;
}

export const val = (element: Element | undefined | null) => attr(element, "val");

// A toggle like <w:b/> is on, <w:b w:val="0"/> (or "false", "off") is off, missing is undefined.
export function toggle(parent: Element | undefined | null, name: string): boolean | undefined {
  const element = child(parent, name);
  if (!element) return undefined;
  const value = val(element);
  return !(value === "0" || value === "false" || value === "off" || value === "none");
}

// The element as XML text, to keep a piece of a file exactly as it was.
export const outerXml = (element: Element) =>
  typeof XMLSerializer === "undefined" ? element.toString() : new XMLSerializer().serializeToString(element);
