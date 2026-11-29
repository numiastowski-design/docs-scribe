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
 *  Also decides which controls take their bound value, in one document-order pass (`createBindingResolver`).
 *  NOT here: writing the value into the page (`docx-reader/body.ts#boundContent`). */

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

/** A walk's allowance: the characters and nodes it may still spend; `spent` grows with each node visited and each
 *  character kept. */
interface Allowance {
  readonly limit: number;
  spent: number;
}

/** The namespaces in scope, as a chain from an element up to the root: each link holds only the declarations of its
 *  own element (counter-review 29/11/2026: copying the parent's map per declaring element cost its size every time). */
interface Scope {
  readonly own: ReadonlyMap<string, string>;
  readonly parent: Scope | undefined;
}

/** The scope inside an element: a new link when it declares namespaces (`xmlns`, `xmlns:p`), else its parent's. Each
 *  attribute read counts one in the allowance. */
const scopeOf = (element: XNode, parent: Scope | undefined, allowance: Allowance): Scope | undefined => {
  let own: Map<string, string> | undefined;
  for (const [name, value] of Object.entries(attributesOf(element))) {
    allowance.spent++;
    if (name !== "xmlns" && !name.startsWith("xmlns:")) continue;
    own ??= new Map();
    own.set(name === "xmlns" ? "" : name.slice(6), value);
  }
  return own ? { own, parent } : parent;
};

/** The namespace a prefix is bound to, the nearest declaration up the chain winning; each link visited counts one. */
const namespaceOf = (prefix: string, scope: Scope | undefined, allowance: Allowance): string | undefined => {
  for (let link = scope; link; link = link.parent) {
    allowance.spent++;
    const uri = link.own.get(prefix);
    if (uri !== undefined) return uri;
  }
  return undefined;
};

/** An element's namespace and local name, from its written prefix and the declarations in scope; undefined when the
 *  prefix is bound nowhere in the part (the canonical tree renamed a namespace this reader knows: not data, not ours). */
const expandedNameOf = (
  tag: string,
  scope: Scope | undefined,
  allowance: Allowance,
): { namespace: string | undefined; localName: string } | undefined => {
  const colon = tag.indexOf(":");
  if (colon < 0) {
    const uri = namespaceOf("", scope, allowance);
    return { namespace: uri === undefined || uri === "" ? undefined : uri, localName: tag };
  }
  const uri = namespaceOf(tag.slice(0, colon), scope, allowance);
  return uri === undefined ? undefined : { namespace: uri, localName: tag.slice(colon + 1) };
};

/** XPath 1.0 §5.2 string value of an element: its descendant text, in order; undefined once the allowance is spent
 *  (each node visited and each character kept count one, the walk stops there). */
const stringValueOf = (element: XNode, allowance: Allowance): string | undefined => {
  const pieces: string[] = [];
  const walk = (node: XNode): boolean => {
    for (const kid of childNodesOf(node)) {
      allowance.spent++;
      if (typeof kid["#text"] === "string") {
        allowance.spent += kid["#text"].length;
        pieces.push(kid["#text"]);
      } else if (!walk(kid)) return false;
      if (allowance.spent > allowance.limit) return false;
    }
    return true;
  };
  return walk(element) ? pieces.join("") : undefined;
};

/** The element a simple absolute path selects in a part, or undefined; every candidate examined counts one in the
 *  allowance, and the walk stops once it is spent. */
const selectedElement = (root: XNode, steps: readonly Step[], allowance: Allowance): XNode | undefined => {
  let candidates: XNode[] = [root];
  let parentScope: Scope | undefined;
  for (const [index, step] of steps.entries()) {
    const matching: { node: XNode; scope: Scope | undefined }[] = [];
    for (const node of candidates) {
      allowance.spent++;
      if (allowance.spent > allowance.limit) return undefined;
      const tag = qualifiedNameOf(node);
      if (tag === undefined || tag === "#text" || tag.startsWith("?")) continue;
      const nodeScope = scopeOf(node, parentScope, allowance);
      const name = expandedNameOf(tag, nodeScope, allowance);
      if (name && name.localName === step.localName && name.namespace === step.namespace)
        matching.push({ node, scope: nodeScope });
    }
    const chosen = matching[step.position - 1];
    if (!chosen) return undefined;
    if (index === steps.length - 1) return chosen.node;
    parentScope = chosen.scope;
    candidates = childNodesOf(chosen.node);
  }
  return undefined;
};

/** What one document may spend on its bound controls, all together: each character published and each node walked to
 *  find or read a value counts one (starting value to calibrate, 29/11/2026: a cover page binds a few dozen short
 *  values; the review's hostile files bound 50 000 controls to one 1 MiB value, or 400 mappings to a part of 120 000
 *  elements). Past it, no mapping is resolved any more: the next controls keep their cache, as for a mapping that does
 *  not resolve. */
export const MAX_BOUND_CHARS = 1_000_000;

/** The value a content control bound to data shows, decided once per document (`createBindingResolver`); undefined: its
 *  cache stands. `work` is what the decisions spent (`MAX_BOUND_CHARS`). */
export interface BindingResolver {
  (sdtPr: XNode | undefined): string | undefined;
  readonly work: number;
}

/** Whether a content control may take a bound value: a plain-text control (`w:text`, ECMA-376 Part 1 §17.5.2.44) with a
 *  mapping. The callers give it only to an INLINE control (§17.5.2.31, met inside a paragraph). */
const isBindable = (sdtPr: XNode | undefined): sdtPr is XNode =>
  sdtPr !== undefined &&
  childNodesOf(sdtPr).some((kid) => qualifiedNameOf(kid) === "w:text") &&
  childNodesOf(sdtPr).some((kid) => qualifiedNameOf(kid) === "w:dataBinding");

/** Decides, in ONE pass in document order over `roots` (the body, then the notes), which inline plain-text controls
 *  show their bound value: the page and the word-loss reading each build it over their own parse of the same parts,
 *  with this one rule, so past `MAX_BOUND_CHARS` they keep the same caches control by control (review 29/11/2026).
 *  A control is inline when met inside a `w:p` and not inside a text box story below it. A bound control's content is
 *  not walked (the value replaces it). A mapping is resolved once (`(item id, path, prefix mappings)`); every control
 *  showing it is charged its length. An empty value is not shown (Word shows the placeholder: the cache). */
export const createBindingResolver = (store: CustomXmlStore, roots: readonly XNode[]): BindingResolver => {
  const decided = new Map<XNode, string>();
  const resolved = new Map<string, string | undefined>();
  let spent = 0;
  const resolve = (binding: XNode): string | undefined => {
    const attributes = attributesOf(binding);
    const storeItemId = attributes["w:storeItemID"];
    const xpath = attributes["w:xpath"];
    if (storeItemId === undefined || xpath === undefined) return undefined;
    const key = JSON.stringify([normalisedId(storeItemId), xpath, attributes["w:prefixMappings"] ?? ""]);
    if (resolved.has(key)) return resolved.get(key);
    if (spent >= MAX_BOUND_CHARS) return undefined;
    const allowance: Allowance = { limit: MAX_BOUND_CHARS - spent, spent: 0 };
    const steps = stepsOf(xpath.trim(), prefixMappingsOf(attributes["w:prefixMappings"]));
    const documentElement = documentElementOf(store.get(normalisedId(storeItemId)));
    const element = documentElement && steps ? selectedElement(documentElement, steps, allowance) : undefined;
    const value = element ? stringValueOf(element, allowance) : undefined;
    // The walk is charged whatever it found; the characters of the value are charged per control below.
    spent += allowance.spent - (value?.length ?? 0);
    resolved.set(key, value);
    return value;
  };
  const visit = (node: XNode, inParagraph: boolean): void => {
    for (const kid of childNodesOf(node)) {
      const tag = qualifiedNameOf(kid);
      if (tag === undefined || tag === "#text") continue;
      if (tag === "w:sdt" && inParagraph) {
        const sdtPr = childNodesOf(kid).find((part) => qualifiedNameOf(part) === "w:sdtPr");
        const binding = isBindable(sdtPr)
          ? childNodesOf(sdtPr).find((part) => qualifiedNameOf(part) === "w:dataBinding")
          : undefined;
        const value = binding ? resolve(binding) : undefined;
        if (sdtPr && value !== undefined && value.length > 0 && spent + value.length <= MAX_BOUND_CHARS) {
          spent += value.length;
          decided.set(sdtPr, value);
          continue;
        }
      }
      visit(kid, tag === "w:p" ? true : tag === "w:txbxContent" ? false : inParagraph);
    }
  };
  if (store.size > 0) for (const root of roots) visit(root, false);
  const resolver = (sdtPr: XNode | undefined): string | undefined => (sdtPr ? decided.get(sdtPr) : undefined);
  return Object.assign(resolver, { work: spent });
};
