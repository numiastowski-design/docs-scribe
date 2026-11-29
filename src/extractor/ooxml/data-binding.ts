/** The value a Word content control BOUND TO DATA shows (M5, 29/11/2026): ECMA-376 Part 1 §17.5.2.6 `dataBinding`
 *  (XML Mapping) — « the contents of that element shall be used to replace the current run content » — when the mapping
 *  results in an XML element of a Custom XML Data Storage part (matched by `w:storeItemID` against the part's
 *  `ds:datastoreItem ds:itemID` in its properties part).
 *  Decides: which mappings are resolved — an `w:xpath` that is a SIMPLE absolute path: `/`-separated child steps, each a
 *  name with an optional prefix declared in `w:prefixMappings` and an optional position `[n]`; no other predicate, axis,
 *  attribute step nor function. The node's value is its string value (XPath 1.0 §5.2: every descendant text, in
 *  order). Anything else — another path, a part not found, a node not found, more than one part with the id — answers
 *  undefined and the caller keeps the cached content (the standard leaves an unresolved mapping to « any algorithm
 *  desired »: ours is the cache).
 *  Shared by the page (`docx-reader/body.ts`) and the word-loss reading (`pipeline/source-reading-docx.ts`): which value
 *  the control shows is the standard's rule, not a reading rule of either side.
 *  Bounds (hostile input): `MAX_XPATH_CHARS`, `MAX_XPATH_STEPS`, `MAX_CUSTOM_XML_PARTS`, `MAX_CUSTOM_XML_BYTES`.
 *  NOT here: which content controls take a bound value (the callers: plain-text controls in a paragraph). */

import { readUnlessDamaged, type OpcPackage } from "./package";
import { attributesOf, childNodesOf, qualifiedNameOf, type XNode } from "./xml";

/** The longest `w:xpath` read (starting value to calibrate, 29/11/2026: Word writes paths of a few dozen characters). */
export const MAX_XPATH_CHARS = 1_024;
/** The most steps one path may take, same reason. */
export const MAX_XPATH_STEPS = 64;
/** The most Custom XML Data parts read per document (same reason; a cover page and a few forms use one to five). */
export const MAX_CUSTOM_XML_PARTS = 64;
/** The largest Custom XML Data part read, as the archive declares it (same reason); a larger one is not read. The
 *  per-part inflation ceiling of `package.ts` still caps the bytes really produced. */
export const MAX_CUSTOM_XML_BYTES = 1_048_576;

/** The Custom XML Data parts of a document, by normalised item id (upper case, without braces). */
export type CustomXmlStore = ReadonlyMap<string, XNode>;

const normalisedId = (id: string): string =>
  id
    .trim()
    .replace(/^\{|\}$/g, "")
    .toUpperCase();

/** The value of the attribute whose local name is `localName`, whatever its prefix (the `ds` namespace is not one the
 *  canonical tree renames). */
const attributeByLocalName = (node: XNode, localName: string): string | undefined => {
  for (const [name, value] of Object.entries(attributesOf(node)))
    if (name === localName || name.endsWith(`:${localName}`)) return value;
  return undefined;
};

/** The first element child of a parsed part (its document element). */
const documentElementOf = (root: XNode | undefined): XNode | undefined => {
  if (!root) return undefined;
  const tag = qualifiedNameOf(root);
  if (tag !== undefined && tag !== "#text" && !tag.startsWith("?")) return root;
  return childNodesOf(root).find((kid) => {
    const kidTag = qualifiedNameOf(kid);
    return kidTag !== undefined && kidTag !== "#text" && !kidTag.startsWith("?");
  });
};

/** The Custom XML Data parts the main part relates to (`customXml` relationships), each keyed by the item id of its
 *  properties part (`customXmlProps`). A damaged, oversized or id-less part is left out; an id met twice is dropped
 *  (which part is meant is then unknown). */
export const loadCustomXmlStore = async (
  pkg: Pick<OpcPackage, "mainPart" | "relationships" | "readXml" | "declaredSize">,
): Promise<CustomXmlStore> => {
  const store = new Map<string, XNode>();
  const ambiguous = new Set<string>();
  const items = [...(await pkg.relationships(pkg.mainPart)).values()]
    .filter((relationship) => relationship.kind === "customXml" && !relationship.external)
    .slice(0, MAX_CUSTOM_XML_PARTS);
  for (const item of items) {
    const size = pkg.declaredSize(item.target);
    if (size === undefined || size > MAX_CUSTOM_XML_BYTES) continue;
    const props = [...(await pkg.relationships(item.target)).values()].find(
      (relationship) => relationship.kind === "customXmlProps" && !relationship.external,
    );
    if (!props) continue;
    const propsRoot = documentElementOf(await readUnlessDamaged(() => pkg.readXml(props.target)));
    const id = propsRoot ? attributeByLocalName(propsRoot, "itemID") : undefined;
    if (id === undefined) continue;
    const key = normalisedId(id);
    if (store.has(key) || ambiguous.has(key)) {
      store.delete(key);
      ambiguous.add(key);
      continue;
    }
    const root = await readUnlessDamaged(() => pkg.readXml(item.target));
    if (root) store.set(key, root);
  }
  return store;
};

interface Step {
  readonly namespace: string | undefined;
  readonly localName: string;
  readonly position: number;
}

const NAME = /^(?:([A-Za-z_][\w.-]*):)?([A-Za-z_][\w.-]*)(?:\[(\d{1,6})\])?$/;

/** `w:prefixMappings`: `xmlns:p='uri'` declarations separated by blanks (§17.5.2.6). */
const prefixMappingsOf = (raw: string | undefined): Map<string, string> => {
  const mappings = new Map<string, string>();
  for (const match of (raw ?? "").matchAll(/xmlns:([A-Za-z_][\w.-]*)\s*=\s*(?:'([^']*)'|"([^"]*)")/g))
    mappings.set(match[1]!, match[2] ?? match[3] ?? "");
  return mappings;
};

/** The steps of a simple absolute path; undefined for any other expression. */
const stepsOf = (xpath: string, mappings: ReadonlyMap<string, string>): Step[] | undefined => {
  if (xpath.length > MAX_XPATH_CHARS || !xpath.startsWith("/") || xpath.startsWith("//")) return undefined;
  const parts = xpath.slice(1).split("/");
  if (parts.length === 0 || parts.length > MAX_XPATH_STEPS) return undefined;
  const steps: Step[] = [];
  for (const part of parts) {
    const match = NAME.exec(part.trim());
    if (!match) return undefined;
    const prefix = match[1];
    const namespace = prefix === undefined ? undefined : mappings.get(prefix);
    if (prefix !== undefined && namespace === undefined) return undefined;
    const position = match[3] === undefined ? 1 : Number(match[3]);
    if (position < 1) return undefined;
    steps.push({ namespace, localName: match[2]!, position });
  }
  return steps;
};

/** The namespaces in scope of an element: `scope` plus its own `xmlns` declarations. */
const scopeOf = (element: XNode, scope: ReadonlyMap<string, string>): ReadonlyMap<string, string> => {
  let inner: Map<string, string> | undefined;
  for (const [name, value] of Object.entries(attributesOf(element))) {
    if (name !== "xmlns" && !name.startsWith("xmlns:")) continue;
    inner ??= new Map(scope);
    inner.set(name === "xmlns" ? "" : name.slice(6), value);
  }
  return inner ?? scope;
};

/** An element's namespace and local name, from its written prefix and the declarations in scope; undefined when the
 *  prefix is bound nowhere in the part (the canonical tree renamed a namespace this reader knows: not data, not ours). */
const expandedNameOf = (
  tag: string,
  scope: ReadonlyMap<string, string>,
): { namespace: string | undefined; localName: string } | undefined => {
  const colon = tag.indexOf(":");
  if (colon < 0) {
    const uri = scope.get("");
    return { namespace: uri === undefined || uri === "" ? undefined : uri, localName: tag };
  }
  const uri = scope.get(tag.slice(0, colon));
  return uri === undefined ? undefined : { namespace: uri, localName: tag.slice(colon + 1) };
};

/** XPath 1.0 §5.2 string value of an element: its descendant text, in order. */
/** XPath 1.0 §5.2 string value of an element: its descendant text, in order; undefined once it passes `limit`
 *  characters (the walk stops there). */
const stringValueOf = (element: XNode, limit: number): string | undefined => {
  const pieces: string[] = [];
  let length = 0;
  const walk = (node: XNode): boolean => {
    for (const kid of childNodesOf(node)) {
      if (typeof kid["#text"] === "string") {
        length += kid["#text"].length;
        if (length > limit) return false;
        pieces.push(kid["#text"]);
      } else if (!walk(kid)) return false;
    }
    return true;
  };
  return walk(element) ? pieces.join("") : undefined;
};

/** The element a simple absolute path selects in a part, or undefined. */
const selectedElement = (root: XNode, steps: readonly Step[]): XNode | undefined => {
  let candidates: XNode[] = [root];
  let scope: ReadonlyMap<string, string> = new Map();
  let parentScope = scope;
  for (const [index, step] of steps.entries()) {
    const matching: { node: XNode; scope: ReadonlyMap<string, string> }[] = [];
    for (const node of candidates) {
      const tag = qualifiedNameOf(node);
      if (tag === undefined || tag === "#text" || tag.startsWith("?")) continue;
      const nodeScope = scopeOf(node, parentScope);
      const name = expandedNameOf(tag, nodeScope);
      if (name && name.localName === step.localName && name.namespace === step.namespace)
        matching.push({ node, scope: nodeScope });
    }
    const chosen = matching[step.position - 1];
    if (!chosen) return undefined;
    if (index === steps.length - 1) return chosen.node;
    scope = chosen.scope;
    parentScope = scope;
    candidates = childNodesOf(chosen.node);
  }
  return undefined;
};

/** The bound text one document may publish, all controls together (starting value to calibrate, 29/11/2026: a cover
 *  page binds a few dozen short values; the review's hostile file bound 50 000 controls to one 1 MiB value, about 50 GB
 *  of text). Past it, the next controls keep their cache, as for a mapping that does not resolve. Limit: the page and
 *  the word-loss reading meet the controls in their own orders; past the cap (a hostile document) they may disagree on
 *  which controls keep their cache — reported as words lost or invented, visible, never silent. */
export const MAX_BOUND_CHARS = 1_000_000;

/** Resolves the controls of ONE document: `(sdtPr) => text | undefined`, the text a content control bound to data
 *  shows; undefined when the mapping is absent, not a simple absolute path, resolves to no element, or would pass
 *  `MAX_BOUND_CHARS` for the document (the caller keeps the cache). A mapping is resolved once per document and its
 *  value reused (`(item id, path, prefix mappings)`); every use counts toward the cap. */
export type BindingResolver = (sdtPr: XNode | undefined) => string | undefined;

export const createBindingResolver = (store: CustomXmlStore): BindingResolver => {
  const resolved = new Map<string, string | undefined>();
  let used = 0;
  return (sdtPr) => {
    const binding = sdtPr ? childNodesOf(sdtPr).find((kid) => qualifiedNameOf(kid) === "w:dataBinding") : undefined;
    if (!binding || store.size === 0) return undefined;
    const attributes = attributesOf(binding);
    const storeItemId = attributes["w:storeItemID"];
    const xpath = attributes["w:xpath"];
    if (storeItemId === undefined || xpath === undefined) return undefined;
    const key = JSON.stringify([normalisedId(storeItemId), xpath, attributes["w:prefixMappings"] ?? ""]);
    if (!resolved.has(key)) {
      const root = store.get(normalisedId(storeItemId));
      const steps = stepsOf(xpath.trim(), prefixMappingsOf(attributes["w:prefixMappings"]));
      const documentElement = documentElementOf(root);
      const element = documentElement && steps ? selectedElement(documentElement, steps) : undefined;
      resolved.set(key, element ? stringValueOf(element, MAX_BOUND_CHARS) : undefined);
    }
    const value = resolved.get(key);
    if (value === undefined || used + value.length > MAX_BOUND_CHARS) return undefined;
    used += value.length;
    return value;
  };
};
