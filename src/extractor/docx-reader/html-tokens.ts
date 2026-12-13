/** The tokens of an HTML text, in order: its texts, its start tags with their attributes, its end tags. Enough to read
 *  Google's HTML export of a Google Doc, which is machine-written and well formed; not an HTML parser.
 *  Decides: tag and attribute names in lower case; an attribute quoted either way or bare, its value's references
 *  decoded; a text's references decoded; comments, the doctype and processing instructions skipped; what a `style` or a
 *  `script` holds given no token (their start and end tags are given); a « < » that opens no tag kept as text.
 *  Not done, on purpose: the tree (no implied end tags, no nesting rules). The reader of the export needs the order of
 *  texts, images and block boundaries only, and a block's start and end both close the paragraph before.
 *  Tried and dropped: parse5 (removed on 13/12/2026, a whole HTML parser and its tree for that order).
 *  NOT here: what the export's images are (`google-drawings.ts`), the references (`html-entities.ts`).
 *  Called by: `google-drawings.ts`. */

import { decodeHtmlReferences } from "./html-entities";

export type HtmlToken =
  | { readonly kind: "text"; readonly text: string }
  | { readonly kind: "start"; readonly tag: string; readonly attributes: ReadonlyMap<string, string> }
  | { readonly kind: "end"; readonly tag: string };

/** Elements whose content is raw text: it holds no tag, up to the element's own end tag. */
const RAW_TEXT = new Set(["style", "script"]);

/** A start or end tag at the reading position: its name, then (start tag) its attributes up to « > ». */
const TAG = /<(\/?)([A-Za-z][A-Za-z0-9-]*)((?:\s+[^\s"'>/=]+(?:\s*=\s*(?:"[^"]*"|'[^']*'|[^\s"'=<>`]+))?)*)\s*\/?>/y;
const ATTRIBUTE = /([^\s"'>/=]+)(?:\s*=\s*(?:"([^"]*)"|'([^']*)'|([^\s"'=<>`]+)))?/g;

const attributesOf = (source: string): Map<string, string> => {
  const attributes = new Map<string, string>();
  for (const match of source.matchAll(ATTRIBUTE)) {
    const name = match[1]!.toLowerCase();
    // HTML keeps the first of two attributes of the same name.
    if (!attributes.has(name)) attributes.set(name, decodeHtmlReferences(match[2] ?? match[3] ?? match[4] ?? ""));
  }
  return attributes;
};

/** Where a markup declaration (`<!…>`, `<?…>`) at `at` ends: after its « > », or after « --> » for a comment. */
const declarationEnd = (html: string, at: number): number => {
  if (html.startsWith("<!--", at)) {
    const end = html.indexOf("-->", at + 4);
    return end === -1 ? html.length : end + 3;
  }
  const end = html.indexOf(">", at);
  return end === -1 ? html.length : end + 1;
};

/** The tokens of `html`, in order. */
export function* htmlTokens(html: string): Generator<HtmlToken> {
  let text = "";
  let at = 0;
  const flush = function* (): Generator<HtmlToken> {
    if (text !== "") yield { kind: "text", text: decodeHtmlReferences(text) };
    text = "";
  };
  while (at < html.length) {
    const open = html.indexOf("<", at);
    if (open === -1) {
      text += html.slice(at);
      break;
    }
    text += html.slice(at, open);
    const next = html[open + 1];
    if (next === "!" || next === "?") {
      yield* flush();
      at = declarationEnd(html, open);
      continue;
    }
    TAG.lastIndex = open;
    const tag = TAG.exec(html);
    if (tag === null) {
      text += "<";
      at = open + 1;
      continue;
    }
    yield* flush();
    const name = tag[2]!.toLowerCase();
    at = TAG.lastIndex;
    if (tag[1] === "/") {
      yield { kind: "end", tag: name };
      continue;
    }
    yield { kind: "start", tag: name, attributes: attributesOf(tag[3] ?? "") };
    if (RAW_TEXT.has(name)) {
      const close = html.toLowerCase().indexOf(`</${name}`, at);
      const end = close === -1 ? -1 : html.indexOf(">", close);
      at = end === -1 ? html.length : end + 1;
      yield { kind: "end", tag: name };
    }
  }
  yield* flush();
}
