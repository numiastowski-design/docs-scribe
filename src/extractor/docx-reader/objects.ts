/** What a `w:drawing` holds that the page keeps — its pictures (bytes by
 *  relationship, drawn width) and its text boxes, in reading order — and the
 *  text of an equation.
 *  Decides: whether a drawing is hidden or wholly off the page (then not published), which `mc:AlternateContent`
 *  branch is read, and the document's largest page.
 *  NOT here: where those land around their paragraph, nor reading a text
 *  box's paragraphs (`docx-reader/body.ts`); a drawing's declared SHAPES
 *  (rectangles, ellipses, connectors) are read separately, into the picture
 *  D2 draws for them (`docx-reader/shapes.ts`, MIKSUDOC « Spécification fonctionnelle » §9.5).
 *  Called by: `docx-reader/body.ts`, `docx-reader/index.ts`. */

import { collapseBlanks } from "doc-ir/internal";
import type { ImageRef, IRBlock } from "doc-ir";
import {
  fallbackPictureIds,
  imageOnlyFallback,
  renderedBranch,
  WORD_TEXT_TAGS,
  WORD_UNDERSTOOD,
} from "../markup-compat";
import { EMU_PER_PT, isWhollyOutside } from "../pptx-reader/geometry";
import { finiteNumber } from "../../lib/ooxml-num";
import { isHiddenFlag, isOnOff } from "../../lib/ooxml-bool";
import {
  attributeOf,
  findChild,
  findDrawingFrame,
  findGraphicData,
  childNodesOf,
  hasMatchingNode,
  qualifiedNameOf,
  textContentOf,
  type XNode,
} from "../ooxml/xml";

/** Where a floating drawing is anchored (wp:anchor): offsets in EMU
 *  from a reference frame named by `relativeFrom`. Two anchors compare only
 *  when their frames are the same. */
export interface AnchorKey {
  verticalRelativeFrom: string;
  verticalOffset: number;
  horizontalRelativeFrom: string;
  horizontalOffset: number;
}

type DrawingItem =
  { readonly kind: "image"; readonly block: IRBlock } | { readonly kind: "textbox"; readonly content: XNode };

export interface DrawingContent {
  /** `wp:anchor`: the drawing floats and follows its paragraph (decided);
   *  `wp:inline`: it stands in the line. */
  readonly floating: boolean;
  readonly anchor: AnchorKey | undefined;
  /** In reading order: top to bottom, then left to right inside a group. */
  readonly items: readonly DrawingItem[];
}

/** Resolves a picture's `r:embed` to the bytes it names. */
export type ImageLookup = (relId: string) => Pick<ImageRef, "sha256" | "mimeType" | "pixelWidth"> | undefined;

/** A shape's offset inside its group (a:xfrm → a:off), from the
 *  properties element that holds its transform. */
const offsetOf = (shape: XNode): { x: number; y: number } | undefined => {
  const shapeProperties = childNodesOf(shape).find((childNode) => {
    const tag = qualifiedNameOf(childNode);
    return tag === "wps:spPr" || tag === "pic:spPr" || tag === "wpg:grpSpPr";
  });
  const xfrm = shapeProperties ? findChild(shapeProperties, "a:xfrm") : undefined;
  const off = xfrm ? findChild(xfrm, "a:off") : undefined;
  const x = off ? finiteNumber(attributeOf(off, "x")) : undefined;
  const y = off ? finiteNumber(attributeOf(off, "y")) : undefined;
  return x !== undefined && y !== undefined ? { x, y } : undefined;
};

const pictureBlock = (pic: XNode, widthPt: number | undefined, imageLookup: ImageLookup): IRBlock | undefined => {
  const blipFill = findChild(pic, "pic:blipFill");
  const blip = blipFill ? findChild(blipFill, "a:blip") : undefined;
  // r:embed names a part of the package; r:link an external file, never read: its lookup gives nothing and is counted as missing.
  const relId = blip ? (attributeOf(blip, "r:embed") ?? attributeOf(blip, "r:link")) : undefined;
  const found = relId === undefined ? undefined : imageLookup(relId);
  if (!found) return undefined;
  // Rule « nothing invisible » (09/10/2026): `pic:cNvPr@descr` is not shown on the page, so it is never read as alt
  // text, attribute included (OOXML study M17, decided 29/11/2026).
  return {
    kind: "image",
    ref: { ...found, ...(widthPt !== undefined && widthPt > 0 ? { widthPt } : {}) },
  };
};

/**
 * The items of one graphic object, in reading order. A group's members are
 * ordered by their offset in the group's coordinate space — top to bottom,
 * then left to right (decided) — each nested group as one member at its own
 * offset. When a member declares no offset, the file order stands: no order
 * is invented.
 */
const collect = (
  node: XNode,
  topLevel: { widthPt: number | undefined } | undefined,
  imageLookup: ImageLookup,
): DrawingItem[] => {
  switch (qualifiedNameOf(node)) {
    case "pic:pic": {
      // Inside a group the drawing's extent is the GROUP's: no width is
      // given rather than a wrong one.
      const block = pictureBlock(node, topLevel?.widthPt, imageLookup);
      return block ? [{ kind: "image", block }] : [];
    }
    case "wps:wsp": {
      const txbx = findChild(node, "wps:txbx");
      const content = txbx ? findChild(txbx, "w:txbxContent") : undefined;
      return content ? [{ kind: "textbox", content }] : [];
    }
    case "wpg:wgp":
    case "wpg:grpSp": {
      const members = childNodesOf(node).filter((childNode) => {
        const tag = qualifiedNameOf(childNode);
        return tag === "wps:wsp" || tag === "pic:pic" || tag === "wpg:grpSp";
      });
      const offsets = members.map(offsetOf);
      const order = members.map((_, memberIndex) => memberIndex);
      if (offsets.every((offset) => offset !== undefined)) {
        order.sort((firstIndex, secondIndex) => {
          const firstOffset = offsets[firstIndex]!;
          const secondOffset = offsets[secondIndex]!;
          return firstOffset.y - secondOffset.y || firstOffset.x - secondOffset.x || firstIndex - secondIndex;
        });
      }
      return order.flatMap((memberIndex) => {
        const member = members[memberIndex];
        return member ? collect(member, undefined, imageLookup) : [];
      });
    }
    default:
      return [];
  }
};

const anchorKeyOf = (anchor: XNode): AnchorKey | undefined => {
  if (isOnOff(attributeOf(anchor, "simplePos"), false)) {
    // wp:simplePos: the position is given in page coordinates.
    const simplePos = findChild(anchor, "wp:simplePos");
    const x = simplePos ? finiteNumber(attributeOf(simplePos, "x")) : undefined;
    const y = simplePos ? finiteNumber(attributeOf(simplePos, "y")) : undefined;
    return x !== undefined && y !== undefined
      ? {
          verticalRelativeFrom: "simplePos",
          verticalOffset: y,
          horizontalRelativeFrom: "simplePos",
          horizontalOffset: x,
        }
      : undefined;
  }
  const axis = (tag: string): { from: string; offset: number } | undefined => {
    const positionElement = findChild(anchor, tag);
    const from = positionElement ? attributeOf(positionElement, "relativeFrom") : undefined;
    const posOffset = positionElement ? findChild(positionElement, "wp:posOffset") : undefined;
    const offset = posOffset ? finiteNumber(textContentOf(posOffset).trim()) : undefined;
    // A position given by alignment (wp:align) has no number to compare.
    return from !== undefined && offset !== undefined ? { from, offset } : undefined;
  };
  const vertical = axis("wp:positionV");
  const horizontal = axis("wp:positionH");
  return vertical && horizontal
    ? {
        verticalRelativeFrom: vertical.from,
        verticalOffset: vertical.offset,
        horizontalRelativeFrom: horizontal.from,
        horizontalOffset: horizontal.offset,
      }
    : undefined;
};

/** wp:inline / wp:anchor, holding one `a:graphic`. */
export const readDrawing = (drawing: XNode, imageLookup: ImageLookup): DrawingContent | undefined => {
  const frame = findDrawingFrame(drawing);
  if (!frame) return undefined;
  const floating = qualifiedNameOf(frame) === "wp:anchor";
  const extent = findChild(frame, "wp:extent");
  const cx = extent ? finiteNumber(attributeOf(extent, "cx")) : undefined;
  const graphicData = findGraphicData(frame);
  const topLevel = {
    widthPt: cx !== undefined ? cx / EMU_PER_PT : undefined,
  };
  const items = graphicData
    ? childNodesOf(graphicData).flatMap((childNode) => collect(childNode, topLevel, imageLookup))
    : [];
  return { floating, anchor: floating ? anchorKeyOf(frame) : undefined, items };
};

/**
 * The text boxes of a VML picture (`w:pict`), the form older Word files use
 * for a text box outside any `mc:AlternateContent`: every
 * `v:textbox` → `w:txbxContent` in file order. VML declares no DrawingML
 * offsets to order them by, so the file order stands. A VML shape without a
 * text box (a horizontal line, a rectangle) gives nothing. A shape of the
 * picture wholly off the page (`isVmlOffPage`, judged on the picture's own
 * shapes only) gives nothing either.
 */
export const readVmlTextBoxes = (pict: XNode, page?: PageSize): XNode[] => {
  const found: XNode[] = [];
  const visit = (node: XNode): void => {
    if (qualifiedNameOf(node) === "v:textbox") {
      const content = findChild(node, "w:txbxContent");
      if (content) found.push(content);
    } else for (const childNode of childNodesOf(node)) visit(childNode);
  };
  for (const shape of childNodesOf(pict)) if (!isVmlOffPage(shape, page)) visit(shape);
  return found;
};

/** The m:val of an OMML property (m:chr, m:begChr…) inside `properties`:
 *  undefined when the element is absent, "" when it declares no character. */
const mathChar = (properties: XNode | undefined, tag: string): string | undefined => {
  const property = properties ? findChild(properties, tag) : undefined;
  return property ? (attributeOf(property, "m:val") ?? "") : undefined;
};

const spaced = (parts: readonly string[]): string => parts.filter((part) => part.length > 0).join(" ");

const mathText = (node: XNode): string => {
  const tag = qualifiedNameOf(node) ?? "";
  // Properties (m:fPr, m:naryPr, m:ctrlPr, m:rPr, w:rPr…) hold no text.
  if (tag.endsWith("Pr")) return "";
  const childText = (name: string): string => {
    const childElement = findChild(node, name);
    return childElement ? mathText(childElement) : "";
  };
  switch (tag) {
    case "m:t":
      return textContentOf(node);
    // A run's text is one piece: "taux=" stays "taux=".
    // THROUGH A TRACKED INSERTION, AND NEVER THROUGH A DELETION (measured 29/10/2026 on a real NIST template): Word may
    // wrap a maths run's text in `w:ins`, and this case looked for `m:t` as a DIRECT child — one wrapper and the whole
    // equation came out empty. « Declare H_submitter (this value… » published « Declare (this value… », a sentence without
    // its subject, and « false reject rate, α, the APT's… » published two commas in a row. The 36 other equations of that
    // same document were fine, which is what made it invisible. Deleted text (`w:del`) is NOT in the document and is not
    // read: a reader that took it would publish what the author removed.
    case "m:r":
      return mathRunText(node);
    // A fraction reads numerator / denominator.
    case "m:f":
      return spaced([childText("m:num"), "/", childText("m:den")]);
    // An n-ary operator shows the character m:chr declares — ∫ when absent,
    // the OMML default — then its limits and its operand.
    case "m:nary":
      return spaced([
        mathChar(findChild(node, "m:naryPr"), "m:chr") ?? "∫",
        childText("m:sub"),
        childText("m:sup"),
        childText("m:e"),
      ]);
    // Delimiters: m:begChr, m:sepChr, m:endChr, by default ( | ).
    case "m:d": {
      const dPr = findChild(node, "m:dPr");
      const elements = childNodesOf(node)
        .filter((childNode) => qualifiedNameOf(childNode) === "m:e")
        .map(mathText);
      return (
        (mathChar(dPr, "m:begChr") ?? "(") +
        elements.join(mathChar(dPr, "m:sepChr") ?? "|") +
        (mathChar(dPr, "m:endChr") ?? ")")
      );
    }
    // Any other structure (sub/superscript, radical, function…): its parts
    // in file order, separated by a space.
    default:
      return spaced(childNodesOf(node).map(mathText));
  }
};

/** The text of one maths run: its `m:t` pieces, reached through any number of transparent wrappers — a tracked INSERTION
 *  is one — and never through a deletion. */
const mathRunText = (node: XNode): string =>
  childNodesOf(node)
    .map((childNode) => {
      const tag = qualifiedNameOf(childNode);
      if (tag === "m:t") return textContentOf(childNode);
      if (tag === "w:del" || tag === "w:moveFrom") return "";
      return tag === undefined ? "" : mathRunText(childNode);
    })
    .join("");

/** An OMML equation's text: the text of its runs (m:t), each mathematical
 *  structure separated from the next by a space, with the characters the
 *  structures DECLARE (an n-ary operator's m:chr such as ∑, a delimiter's
 *  brackets) and "/" between a fraction's two halves. No mathematical layout
 *  (decided): "taux=remise/total" reads « taux= remise / total ». */
export const equationText = (math: XNode): string => collapseBlanks(mathText(math));

/**
 * The content an `mc:AlternateContent` offers the Word reader: the ONE branch
 * Word renders (`markup-compat.ts#renderedBranch`) — the first `mc:Choice`
 * whose `Requires` names only namespaces Word understands, else the
 * `mc:Fallback`. A Choice Word understands but this reader cannot read gives
 * way to its Fallback only if image-only (`unreadChoiceFallback`, 02/10/2026:
 * a shorter list of understood prefixes used to send such a Choice to the
 * Fallback). Google's text box is covered by the rule itself: its Choice is
 * read, so its Fallback, a 1×1 pixel, is not.
 */
export const chooseAlternateContentBranch = (alternate: XNode): XNode | undefined =>
  renderedBranch(alternate, WORD_UNDERSTOOD);

/** The Fallback to read when the Choice `chooseAlternateContentBranch` gave this reader
 *  yielded NOTHING: only an image-only one (M16, 02/10/2026; kept (product decision, 29/11/2026: the picture goes through the same image checks as any image) — the picture of the
 *  object Word draws, e.g. an extended chart). A Fallback
 *  carrying text is never read; the caller asks only after an empty Choice,
 *  so the two branches never come out together. */
export const unreadChoiceFallback = (
  alternate: XNode,
  chosen: XNode,
  isPixel?: (relId: string) => boolean,
): XNode | undefined => imageOnlyFallback(alternate, chosen, WORD_TEXT_TAGS, isPixel);

/** The ids of the pictures any `mc:Fallback` under this node names: the ones
 *  `docx-reader/index.ts` measures ahead (a 1×1 pixel is junk, not content). */
export const fallbackPictureRelIds = (node: XNode): string[] =>
  childNodesOf(node).flatMap((childNode) =>
    qualifiedNameOf(childNode) === "mc:Fallback" ? fallbackPictureIds(childNode) : fallbackPictureRelIds(childNode),
  );

/** A range of positions on one axis, in EMU. */
export interface Span {
  readonly min: number;
  readonly max: number;
}

/** A page's size, in EMU, and where its margins start. */
export interface PageSize {
  readonly widthEmu: number;
  readonly heightEmu: number;
  /** Where `relativeFrom="margin"` starts across the page (ECMA-376 Part 1 §20.4.3.4 ST_RelFromH « margin »: Page
   *  Margin; §17.6.11 `w:pgMar`): from the smallest left or right margin of any section to the largest one plus its
   *  gutter. The range covers mirrored margins (§17.15.1.57 `w:mirrorMargins`) and a gutter on either side without
   *  reading the settings. Absent when a section declares no readable margin: such an anchor is not judged. */
  readonly marginX?: Span | undefined;
  /** The same downwards (§20.4.3.5 ST_RelFromV « margin »; `w:top`, plus the gutter for §17.15.1.50 `w:gutterAtTop`).
   *  Absent also when a top margin is negative (`w:top` is signed; what Word measures from then is not settled here:
   *  limit, not judged). */
  readonly marginY?: Span | undefined;
}

/** EMU per twentieth of a point: 12 700 / 20. */
const EMU_PER_TWIP = 635;

const widen = (span: Span | undefined, min: number, max: number): Span =>
  span ? { min: Math.min(span.min, min), max: Math.max(span.max, max) } : { min, max };

const nonNegative = (raw: string | undefined): number | undefined => {
  const value = finiteNumber(raw);
  return value !== undefined && value >= 0 ? value : undefined;
};

/** The margins of one `w:sectPr` (twips): undefined when `w:left`, `w:right` or `w:top` is absent or negative. An absent
 *  `w:gutter` counts 0 (chosen bias: CT_PageMar makes it required and Word always writes it). */
const sectionMargins = (sectPr: XNode): { readonly x: Span | undefined; readonly y: Span | undefined } | undefined => {
  const pgMar = findChild(sectPr, "w:pgMar");
  if (!pgMar) return undefined;
  const gutter = attributeOf(pgMar, "w:gutter") === undefined ? 0 : nonNegative(attributeOf(pgMar, "w:gutter"));
  const left = nonNegative(attributeOf(pgMar, "w:left"));
  const right = nonNegative(attributeOf(pgMar, "w:right"));
  const top = nonNegative(attributeOf(pgMar, "w:top"));
  if (gutter === undefined) return undefined;
  return {
    x:
      left === undefined || right === undefined
        ? undefined
        : { min: Math.min(left, right), max: Math.max(left, right) + gutter },
    y: top === undefined ? undefined : { min: top, max: top + gutter },
  };
};

/** The sections (`w:sectPr`) under a node, in document order. */
const sectionsOf = (node: XNode, found: XNode[] = []): XNode[] => {
  for (const childNode of childNodesOf(node)) {
    const tag = qualifiedNameOf(childNode);
    if (tag === undefined || tag === "#text") continue;
    if (tag === "w:sectPr") found.push(childNode);
    else sectionsOf(childNode, found);
  }
  return found;
};

const spanInEmu = (span: Span | undefined): Span | undefined =>
  span ? { min: span.min * EMU_PER_TWIP, max: span.max * EMU_PER_TWIP } : undefined;

/** The LARGEST page of the document: the widest and the tallest `w:pgSz` of
 *  its sections, in twips — a box outside the largest page is outside every
 *  page — and the range its margins start in (`PageSize#marginX`, `#marginY`:
 *  absent as soon as one section's margin is unreadable). `undefined` when a
 *  section declares no readable size (no default page is guessed) or there is
 *  none. */
export const findLargestPage = (body: XNode): PageSize | undefined => {
  const sections = sectionsOf(body);
  if (sections.length === 0) return undefined;
  let width = 0;
  let height = 0;
  let marginX: Span | undefined;
  let marginY: Span | undefined;
  let marginXRead = true;
  let marginYRead = true;
  for (const sectPr of sections) {
    const pgSz = findChild(sectPr, "w:pgSz");
    const declaredWidth = pgSz ? finiteNumber(attributeOf(pgSz, "w:w")) : undefined;
    const declaredHeight = pgSz ? finiteNumber(attributeOf(pgSz, "w:h")) : undefined;
    if (declaredWidth === undefined || declaredHeight === undefined || declaredWidth <= 0 || declaredHeight <= 0)
      return undefined;
    width = Math.max(width, declaredWidth);
    height = Math.max(height, declaredHeight);
    const margins = sectionMargins(sectPr);
    if (margins?.x) marginX = widen(marginX, margins.x.min, margins.x.max);
    else marginXRead = false;
    if (margins?.y) marginY = widen(marginY, margins.y.min, margins.y.max);
    else marginYRead = false;
  }
  return {
    widthEmu: width * EMU_PER_TWIP,
    heightEmu: height * EMU_PER_TWIP,
    marginX: marginXRead ? spanInEmu(marginX) : undefined,
    marginY: marginYRead ? spanInEmu(marginY) : undefined,
  };
};

const isRotated = (node: XNode): boolean =>
  hasMatchingNode(node, (descendant) => {
    if (qualifiedNameOf(descendant) !== "a:xfrm") return false;
    const rot = attributeOf(descendant, "rot");
    return rot !== undefined && rot !== "0";
  });

/** Whether a drawing is hidden: `wp:docPr hidden` true ("1" or "true", any case). Decision of 08/10/2026: hidden
 *  content is not published, neither its picture nor its words. "0", "false" and an absent attribute are visible. */
export const isHiddenDrawing = (drawing: XNode): boolean => {
  const frame = findDrawingFrame(drawing);
  const docPr = frame ? findChild(frame, "wp:docPr") : undefined;
  return isHiddenFlag(docPr ? attributeOf(docPr, "hidden") : undefined);
};

/** Whether a box starting anywhere in `start` lies wholly outside `[0, limit]`: past the limit from its smallest start,
 *  before 0 from its largest. An unknown start is never outside. */
const isSpanOutside = (start: Span | undefined, size: number, limit: number): boolean =>
  start !== undefined && (start.min >= limit || (start.max < limit && isWhollyOutside(start.max, size, limit)));

/** Where an offset measured from `relativeFrom` lands on the page: from the page edge, or from the margin range. Any
 *  other frame is unknown. */
const placedFrom = (relativeFrom: string | undefined, offset: number, margin: Span | undefined): Span | undefined => {
  if (relativeFrom === "page") return { min: offset, max: offset };
  if (relativeFrom === "margin" && margin) return { min: margin.min + offset, max: margin.max + offset };
  return undefined;
};

/** Whether a floating drawing lies ENTIRELY outside the page, so that Word
 *  does not display it (02/10/2026). Decided only on what is declared: an
 *  anchor `wp:positionH`/`wp:positionV` with a `wp:posOffset` (ECMA-376
 *  Part 1 §20.4.2.10, §20.4.2.11, §20.4.2.12) `relativeFrom="page"`, or
 *  `relativeFrom="margin"` from the section margins (§20.4.3.4, §20.4.3.5;
 *  29/11/2026), or `wp:simplePos` (page coordinates, §20.4.2.13), plus its
 *  `wp:extent`. One axis wholly outside is enough; a box PARTLY on the page is
 *  displayed. Limit: anything else — another frame (column, character,
 *  paragraph, line, one margin side…), an alignment instead of an offset, a
 *  rotated shape, an unknown page or margin, an inline drawing — is kept
 *  unjudged: only what is PROVABLY off the page is dropped. */
export const isOffPage = (drawing: XNode, page: PageSize | undefined): boolean => {
  const frame = findChild(drawing, "wp:anchor");
  if (!frame || !page || isRotated(frame)) return false;
  const extent = findChild(frame, "wp:extent");
  const cx = extent ? finiteNumber(attributeOf(extent, "cx")) : undefined;
  const cy = extent ? finiteNumber(attributeOf(extent, "cy")) : undefined;
  if (cx === undefined || cy === undefined) return false;
  if (isOnOff(attributeOf(frame, "simplePos"), false)) {
    const simplePos = findChild(frame, "wp:simplePos");
    const at = (name: string): Span | undefined => {
      const value = simplePos ? finiteNumber(attributeOf(simplePos, name)) : undefined;
      return value === undefined ? undefined : { min: value, max: value };
    };
    return isSpanOutside(at("x"), cx, page.widthEmu) || isSpanOutside(at("y"), cy, page.heightEmu);
  }
  const placed = (tag: string, margin: Span | undefined): Span | undefined => {
    const positionElement = findChild(frame, tag);
    const posOffset = positionElement ? findChild(positionElement, "wp:posOffset") : undefined;
    const offset = posOffset ? finiteNumber(textContentOf(posOffset).trim()) : undefined;
    return positionElement && offset !== undefined
      ? placedFrom(attributeOf(positionElement, "relativeFrom"), offset, margin)
      : undefined;
  };
  return (
    isSpanOutside(placed("wp:positionH", page.marginX), cx, page.widthEmu) ||
    isSpanOutside(placed("wp:positionV", page.marginY), cy, page.heightEmu)
  );
};

/** EMU per unit of the absolute lengths a VML `style` may carry (CSS2 §4.3.2, whose units VML's style takes: Microsoft
 *  VML reference « Units »). Pixels, and unitless numbers (pixels too), depend on the screen: not read (limit). */
const VML_UNIT_EMU: ReadonlyMap<string, number> = new Map([
  ["pt", EMU_PER_PT],
  ["pc", 12 * EMU_PER_PT],
  ["in", 914_400],
  ["cm", 360_000],
  ["mm", 36_000],
]);

/** A VML length in EMU: a decimal number followed by an absolute unit; undefined otherwise. */
const vmlLength = (raw: string | undefined): number | undefined => {
  const perUnit = raw === undefined ? undefined : VML_UNIT_EMU.get(raw.slice(-2));
  if (raw === undefined || perUnit === undefined) return undefined;
  const digits = raw.slice(0, -2).trim();
  const value = digits === "" ? Number.NaN : Number(digits);
  return Number.isFinite(value) ? value * perUnit : undefined;
};

/** The properties of a VML `style` (`name:value;…`), names and values trimmed and lower-cased; the last one wins, as in
 *  CSS. */
const vmlStyle = (style: string): ReadonlyMap<string, string> => {
  const properties = new Map<string, string>();
  for (const declaration of style.split(";")) {
    const colon = declaration.indexOf(":");
    if (colon > 0)
      properties.set(
        declaration.slice(0, colon).trim().toLowerCase(),
        declaration
          .slice(colon + 1)
          .trim()
          .toLowerCase(),
      );
  }
  return properties;
};

/** Where a VML shape's box starts on one axis: `margin-left`/`margin-top` measured from
 *  `mso-position-horizontal-relative`/`mso-position-vertical-relative` `page` or `margin`, when
 *  `mso-position-horizontal`/`mso-position-vertical` is absent or `absolute` (an alignment overrides the offset). */
const vmlPlaced = (
  style: ReadonlyMap<string, string>,
  axis: "horizontal" | "vertical",
  margin: Span | undefined,
): Span | undefined => {
  const alignment = style.get(`mso-position-${axis}`);
  const offset = vmlLength(style.get(axis === "horizontal" ? "margin-left" : "margin-top"));
  // A CSS `left`/`top` beside the margin offset moves the box too (Microsoft VML reference « Left »): their sum is not
  // settled here — not judged (review 29/11/2026, bias: published).
  const cssOffset = style.get(axis === "horizontal" ? "left" : "top");
  if ((alignment !== undefined && alignment !== "absolute") || offset === undefined || cssOffset !== undefined)
    return undefined;
  return placedFrom(style.get(`mso-position-${axis}-relative`), offset, margin);
};

/** Whether a VML shape of a `w:pict` lies ENTIRELY outside the page (M14, 29/11/2026), by its `style` (ECMA-376
 *  Part 4, VML `shape` element, `style` attribute; Microsoft VML reference « Position »: `absolute` is what Word's
 *  floating objects use; « Margin-Left »: the box's left edge from its anchor; « MSO-Position-Horizontal-Relative »:
 *  `margin`, `page`, `text`, `char`). Judged only when `position:absolute`, not rotated, with an absolute-unit
 *  `width`/`height` and an offset from the page or the margin; one axis wholly outside is enough. Limit: the `text`
 *  and `char` frames, an absent frame, pixels, and a shape inside a `v:group` (group coordinates) stay unjudged. */
export const isVmlOffPage = (shape: XNode, page: PageSize | undefined): boolean => {
  const raw = attributeOf(shape, "style");
  if (!page || raw === undefined) return false;
  const style = vmlStyle(raw);
  const rotation = style.get("rotation");
  if (style.get("position") !== "absolute" || (rotation !== undefined && Number(rotation) !== 0)) return false;
  const width = vmlLength(style.get("width"));
  const height = vmlLength(style.get("height"));
  const outside = (size: number | undefined, axis: "horizontal" | "vertical", limit: number): boolean =>
    size !== undefined &&
    size >= 0 &&
    isSpanOutside(vmlPlaced(style, axis, axis === "horizontal" ? page.marginX : page.marginY), size, limit);
  return outside(width, "horizontal", page.widthEmu) || outside(height, "vertical", page.heightEmu);
};
