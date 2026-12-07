/**
 * Minimal XML parser for Office Open XML parts. Same code in the browser and in Node
 * (no DOMParser). Namespaces are kept as written ("x:c") and matched by local name.
 */

export interface El {
  name: string; // local name, without prefix
  attrs: Record<string, string>; // local attribute names
  children: El[];
  text: string; // concatenated direct text
}

/** Tokenises tags, CDATA, comments, processing instructions and text. */
const TAG = /<(\/?)([A-Za-z_][\w.:-]*)((?:\s+[A-Za-z_][\w.:-]*\s*=\s*(?:"[^"]*"|'[^']*'))*)\s*(\/?)>|<!\[CDATA\[([\s\S]*?)\]\]>|<!--[\s\S]*?-->|<\?[\s\S]*?\?>|<!DOCTYPE[^>]*>|([^<]+)/g;
/** Matches one attribute with a single- or double-quoted value. */
const ATTR = /([A-Za-z_][\w.:-]*)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

/** Strip a namespace prefix from a tag name. */
const local = (n: string) => {
  const i = n.indexOf(":");
  return i >= 0 ? n.slice(i + 1) : n;
};

/** Decode the five XML entities and numeric character references. */
export function decodeEntities(s: string): string {
  if (!s.includes("&")) return s;
  return s.replace(/&(#x[0-9a-f]+|#\d+|lt|gt|amp|quot|apos);/gi, (_, e: string) => {
    if (e[0] === "#") {
      const code = e[1] === "x" || e[1] === "X" ? Number.parseInt(e.slice(2), 16) : Number(e.slice(1));
      return Number.isFinite(code) ? String.fromCodePoint(code) : "";
    }
    return ({ lt: "<", gt: ">", amp: "&", quot: '"', apos: "'" } as Record<string, string>)[e.toLowerCase()] ?? "";
  });
}

/** Parse an XML document into an element tree (namespaces are dropped). */
export function parseXml(xml: string): El {
  const root: El = { name: "#root", attrs: {}, children: [], text: "" };
  const stack: El[] = [root];
  for (const m of xml.matchAll(TAG)) {
    const top = stack[stack.length - 1] as El;
    if (m[6] !== undefined) {
      top.text += decodeEntities(m[6]);
      continue;
    }
    if (m[5] !== undefined) {
      top.text += m[5];
      continue;
    }
    if (m[2] === undefined) continue; // comment, PI, doctype
    const name = local(m[2]);
    if (m[1] === "/") {
      // Close the nearest matching element (tolerates sloppy files).
      for (let i = stack.length - 1; i > 0; i--) {
        if ((stack[i] as El).name === name) {
          stack.length = i;
          break;
        }
      }
      continue;
    }
    const attrs: Record<string, string> = {};
    for (const a of (m[3] ?? "").matchAll(ATTR)) attrs[local(a[1] as string)] = decodeEntities(a[2] ?? a[3] ?? "");
    const el: El = { name, attrs, children: [], text: "" };
    top.children.push(el);
    if (m[4] !== "/") stack.push(el);
  }
  return root;
}

/** First direct child element with that name. */
export function child(el: El | undefined, name: string): El | undefined {
  return el?.children.find((c) => c.name === name);
}

/** All direct child elements with that name. */
export function children(el: El | undefined, name: string): El[] {
  return el ? el.children.filter((c) => c.name === name) : [];
}

/** Depth-first search for the first element with that name. */
export function find(el: El | undefined, name: string): El | undefined {
  if (!el) return undefined;
  for (const c of el.children) {
    if (c.name === name) return c;
    const deep = find(c, name);
    if (deep) return deep;
  }
  return undefined;
}

/** All text below an element (e.g. rich-text runs of a shared string). */
export function allText(el: El, skip: (e: El) => boolean = () => false): string {
  let s = el.text;
  for (const c of el.children) if (!skip(c)) s += allText(c, skip);
  return s;
}
