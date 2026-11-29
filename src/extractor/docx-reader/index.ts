/** A .docx read by our own reader, as the file declares it: the IR document
 *  and the raw bytes of every image it references, keyed by sha256 —
 *  including a drawing's own shapes picture, synthesized here
 *  (`docx-reader/shapes.ts`), and how many shapes it leaves out
 *  (`DocxReadResult#drawingShapesNotDrawn`, display-only).
 *  DECIDES here, step by step (`readDocx`): the formatting parts and their fallback (`readFormattingParts`), the drawings' own allowance
 *  (`newDrawingImageStore`), which notes are loaded (`loadNoteStories`), the 1×1 Fallback pixels (`findPixelFallbacks`), Google's picture or
 *  our SVG per drawing (`swapGoogleDrawings`), the notices (`buildNotices`).
 *  NOT here: the package layer (`ooxml/package.ts`), the walk of a story
 *  (`docx-reader/body.ts`), nor persisting images
 *  (`orchestrator/doc-processor.ts`).
 *  Called by: `extractor/docx.ts`, `extractor/google-doc.ts`, `tools/bench/corpus-quality.ts`; its types by
 *  the app's dispatch (`src/readers/dispatch.ts`). */

import { sha256Hex } from "doc-ir/internal";

import { listedMimeType } from "../../lib/mime-types";
import type { ReaderError } from "doc-ir";
import { type PageLabelOverride } from "doc-ir";
import { resolveLabels } from "doc-ir/internal";
import { type ReaderLimits } from "doc-ir";
import { unpublishedPartNotices } from "doc-ir/internal";
import { withholdOversizedTables } from "doc-ir/internal";
import type { DocumentNotice } from "doc-ir";
import type { ImageRef, IRBlock, IRDoc } from "doc-ir";
import { columnsBackToTables, layoutTablesToColumns } from "./layout-tables";
import {
  dropDeadAnchorLinks,
  type NotePart,
  type ReadContext,
  readBlocks,
  targetedBookmarks,
  withFreshFields,
} from "./body";
import { ImageCollector } from "../image-collector";
import { imagePixelWidth } from "doc-ir/internal";
import { type DrawingObjects, preloadDrawingObjects } from "./drawing-objects";
import {
  type DrawingLedger,
  type GoogleDrawingSource,
  createDrawingLedger,
  readGooglePictures,
  PENDING_DRAWING_REF,
} from "./google-drawings";
import { mapImageRefs } from "./image-refs";
import { readNumbering } from "./numbering";
import { isOnePixel } from "../image-reduction";
import { fallbackPictureRelIds, findLargestPage, type ImageLookup } from "./objects";
import { createBindingResolver, loadCustomXmlStore } from "../ooxml/data-binding";
import {
  createDamagedError,
  type OpcPackage,
  IMAGE_MAX_TOTAL_BYTES,
  openPackage,
  OverAllowanceError,
  readUnlessDamaged,
  PartDamagedError,
  readOrFlag,
  type Relationship,
  findRelationshipOfKind,
} from "../ooxml/package";
import type { DrawingImageRegistrar } from "./shapes";
import { readStyles } from "./styles";
import {
  attributeOf,
  findChild,
  findChildren,
  childNodesOf,
  hasMatchingNode,
  qualifiedNameOf,
  textContentOf,
  type XNode,
} from "../ooxml/xml";

/** A picture's bytes as the reader hands them on, keyed by sha256. Same shape as the shared declaration
 *  `doc-ir/extractor/raw-image.ts#RawImage`, kept local to this reader. */
interface RawImage {
  sha256: string;
  bytes: Uint8Array;
  mimeType: string;
}

export interface DocxReadResult {
  doc: IRDoc;
  images: RawImage[];
  /** Total shapes NOT drawn, across every drawing of the document (D2 of
   *  MIKSUDOC « Spécification fonctionnelle » §9.5, `docx-reader/shapes.ts`), absent
   *  when every drawing draws every shape it declares (or the document has
   *  none). Display-only, for the dashboard (`orchestrator/doc-processor.ts`
   *  → `SyncedDocument#drawingShapesNotDrawn`) — never on the published
   *  page (29/09/2026). */
  drawingShapesNotDrawn?: number;
  /** Charts the reader keeps out whole (a bound, a damaged part): one `chart-withheld` entry with their count,
   *  one `image-missing` entry for pictures whose part is damaged or past the image byte budget, and `hidden-dropped` entries (hidden drawings, tracked
   *  deletions holding text); absent when none. Display-only, like the pptx path's notices. */
  notices?: DocumentNotice[];
}

export type { GoogleDrawingSource } from "./google-drawings";

/** Marks a picture ref whose bytes are not read yet; never survives
 *  `readDocx`. */
export const PENDING_REF = "\u0000pending:";

/** No `pending:` ref may survive `resolve` (28/09/2026): `resolve` patches the
 *  refs its walk reaches (`image-refs.ts`), and an image carried anywhere else
 *  (an `Inline.image`, a future block) would cross with the sentinel as its sha256 — an attachment
 *  named from `pending:`, in silence. Generic on purpose: the WHOLE tree,
 *  never an inventory. A plain Error — OUR defect, UNKNOWN upstream,
 *  retried and visible, never blamed on the file. */
export const assertNoPendingRef = (doc: IRDoc): void => {
  // A structural recursion, not a serialization: it visits every array
  // element and object property — the nested block carriers (blocks, cells,
  // items, rows), the inlines' `image.sha256`, the image blocks' `ref.sha256`
  // and the chart/equation blocks' `image.sha256` included — and stops at the
  // first sentinel, without ever building the JSON text of the whole page.
  const taints = (value: unknown): boolean => {
    if (Array.isArray(value)) return value.some(taints);
    if (typeof value !== "object" || value === null) return false;
    return Object.entries(value as Record<string, unknown>).some(
      ([key, inner]) =>
        (key === "sha256" && typeof inner === "string" && inner.startsWith(PENDING_REF)) || taints(inner),
    );
  };
  if (taints(doc)) throw new Error("docx-reader: a pending image ref survived resolve");
};

/** The image relationship `relId` names, when it is internal and its part exists. */
const internalImage = (
  pkg: OpcPackage,
  relationships: ReadonlyMap<string, Relationship>,
  relId: string,
): Relationship | undefined => {
  const relationship = relationships.get(relId);
  return relationship && relationship.kind === "image" && !relationship.external && pkg.hasPart(relationship.target)
    ? relationship
    : undefined;
};

/**
 * The pictures of one document, read LAZILY (27/09/2026). The walk is synchronous, so its lookup cannot inflate: it only
 * checks that the part exists and notes it, returning a pending ref; once
 * every story is read, `resolve` inflates the parts the walk actually used —
 * an `mc:Fallback` picture, or one no drawing names, is never inflated — under
 * `ReaderLimits.payloadBytes` (else `IMAGE_MAX_TOTAL_BYTES`), and patches the refs. A part named by several
 * relationships (or parts) is read once; identical bytes are one entry,
 * keyed by sha256, in order of first use.
 */
const pictures = (pkg: OpcPackage, onDamaged: () => ReaderError, limits: ReaderLimits | undefined) => {
  const targets: string[] = [];
  const indexOf = new Map<string, number>();
  // Pictures the walk asked for whose part cannot be read at all (absent from the archive, linked externally, relationship
  // that does not resolve): said like a damaged one, in the same `image-missing` count.
  let unreachable = 0;
  const lookup =
    (relationships: ReadonlyMap<string, Relationship>): ImageLookup =>
    (relId) => {
      const relationship = internalImage(pkg, relationships, relId);
      if (!relationship) {
        unreachable++;
        return undefined;
      }
      let targetIndex = indexOf.get(relationship.target);
      if (targetIndex === undefined) {
        targetIndex = targets.push(relationship.target) - 1;
        indexOf.set(relationship.target, targetIndex);
      }
      // The declared type crosses only from our list.
      return { sha256: `${PENDING_REF}${targetIndex}`, mimeType: listedMimeType(pkg.contentType(relationship.target)) };
    };

  const resolve = async (
    blocks: IRBlock[],
    totalBudget: number = limits?.payloadBytes ?? IMAGE_MAX_TOTAL_BYTES,
  ): Promise<{ blocks: IRBlock[]; images: RawImage[]; dropped: number }> => {
    // `undefined` = that picture's part is damaged: its image blocks leave the page, the rest is published.
    const refs: (Pick<ImageRef, "sha256" | "mimeType" | "pixelWidth"> | undefined)[] = [];
    // Reduces an oversized picture before its sha256 (the published bytes name the attachment).
    const collector = new ImageCollector();
    let budget = totalBudget;
    for (const target of targets) {
      // A picture past what is left of the budget is left out alone, like a damaged one (14/10/2026). Its DECLARED
      // size is checked first, so a skipped picture is never inflated and spends nothing of the package counter (twenty
      // 30 MB EMF pictures must not refuse the document). A header that lies low still stops at `budget`.
      const declared = pkg.declaredSize(target);
      const partBytes =
        declared !== undefined && declared > budget
          ? undefined
          : await readUnlessDamaged(async () => {
              try {
                const inflated = await pkg.readBytes(target, budget);
                if (!inflated) throw onDamaged(); // hasPart said it was there
                return inflated;
              } catch (error) {
                if (error instanceof OverAllowanceError) throw new PartDamagedError(error);
                throw error;
              }
            });
      if (partBytes === undefined) {
        refs.push(undefined);
        continue;
      }
      const bytes = partBytes;
      budget -= bytes.byteLength;
      const collected = collector.collect(bytes, listedMimeType(pkg.contentType(target)));
      // The file's own width (the reduced file's when reduced): the page never draws the image wider (G2).
      const pixelWidth = collected.pixelWidth ?? imagePixelWidth(bytes);
      refs.push({
        sha256: collected.sha256,
        mimeType: collected.mimeType,
        ...(pixelWidth !== undefined ? { pixelWidth } : {}),
      });
    }
    let dropped = 0;
    const patch = (ref: ImageRef): ImageRef | undefined => {
      if (!ref.sha256.startsWith(PENDING_REF)) return ref;
      const targetIndex = Number(ref.sha256.slice(PENDING_REF.length));
      if (targetIndex >= refs.length) throw onDamaged();
      const found = refs[targetIndex];
      if (found === undefined) dropped++;
      return found === undefined ? undefined : { ...ref, ...found };
    };
    const patched = targets.length > 0 ? mapImageRefs(blocks, patch) : blocks;
    return { blocks: patched, images: collector.images, dropped: dropped + unreachable };
  };

  return { lookup, resolve };
};

interface Story {
  readonly root: XNode;
  readonly relationships: ReadonlyMap<string, Relationship>;
}

/** The styles and the numbering of the document. A damaged part is not a reason to refuse: default formatting, said in one notice (08/10/2026). */
const readFormattingParts = async (
  pkg: OpcPackage,
  relationships: ReadonlyMap<string, Relationship>,
): Promise<Pick<ReadContext, "styles" | "numbering"> & { stylesDefaulted: boolean }> => {
  const partOfKind = async (kind: string) => {
    const relationship = findRelationshipOfKind(relationships, kind);
    return relationship ? pkg.readXml(relationship.target) : undefined;
  };
  let stylesDefaulted = false;
  const formattingPart = async (kind: string): Promise<XNode | undefined> => {
    const { value, damaged: partDamaged } = await readOrFlag(() => partOfKind(kind));
    if (partDamaged) stylesDefaulted = true;
    return value;
  };
  const styles = readStyles(await formattingPart("styles"));
  const numbering = readNumbering(await formattingPart("numbering"), (styleId) => {
    const numPr = styles.findParagraphProperty(styleId, "w:numPr");
    const numIdElement = numPr ? findChild(numPr, "w:numId") : undefined;
    return numIdElement ? attributeOf(numIdElement, "w:val") : undefined;
  });
  return { styles, numbering, stylesDefaulted };
};

/** A drawing's own shapes-picture (D2, `docx-reader/shapes.ts`): its bytes are already in hand at read time (a synthesized SVG,
 *  not a package part), so no lazy `pending:` ref is needed here — only the SAME dedup-by-sha256 the embedded pictures get,
 *  kept separate since the two are never the same bytes. Synthesized SVG bytes have their OWN allowance, the same size as the
 *  pictures' (decided 30/09/2026): real pictures keep their full allowance, so a drawing can never get a
 *  document refused. Over its allowance a drawing follows the not-drawn path. `bytes` is the allowance spent; Google's pictures
 *  (`swapGoogleDrawings`) spend it too. */
interface DrawingImageStore {
  readonly images: Map<string, RawImage>;
  /** The bytes the drawings may spend together: `ReaderLimits.payloadBytes`, else `IMAGE_MAX_TOTAL_BYTES`. */
  readonly allowance: number;
  bytes: number;
  readonly register: DrawingImageRegistrar;
}

const newDrawingImageStore = (limits: ReaderLimits | undefined): DrawingImageStore => {
  const store: DrawingImageStore = {
    images: new Map(),
    allowance: limits?.payloadBytes ?? IMAGE_MAX_TOTAL_BYTES,
    bytes: 0,
    register: (bytes, mimeType) => {
      const sha256 = sha256Hex(bytes);
      if (!store.images.has(sha256)) {
        if (store.bytes + bytes.byteLength > store.allowance) return undefined;
        store.bytes += bytes.byteLength;
        store.images.set(sha256, { sha256, bytes, mimeType });
      }
      return { sha256, mimeType };
    },
  };
  return store;
};

/** What the walk counts for the dashboard and the notices, never as text on the page (29/09/2026 and 08/10/2026): the
 *  shapes left out of the drawings' pictures (summed across every drawing), the hidden drawings kept out whole, the empty fields. */
interface Tally {
  shapesNotDrawn: number;
  hiddenShapes: number;
  emptyFields: number;
}

/** Note calls in the order they are read, footnotes and endnotes together: the number shown is the position here, from 1 (the id
 *  only names the note inside its part). The Map finds a repeated call without scanning every earlier one (27/09/2026). */
const newNoteCalls = () => {
  const called: { part: NotePart; id: string }[] = [];
  const numberOf = new Map<string, number>();
  const noteCall = (part: NotePart, id: string): number => {
    const key = `${part}\u0000${id}`;
    const known = numberOf.get(key);
    if (known !== undefined) return known;
    called.push({ part, id });
    numberOf.set(key, called.length);
    return called.length;
  };
  return { called, noteCall };
};

/** The stories whose charts and SmartArts are read ahead of the walk (`docx-reader/drawing-objects.ts`): the body, then the notes it
 *  calls. Each notes part is parsed ONCE, here, and handed to `noteBlocks` (every inflate counts against PACKAGE_MAX_BYTES: a part
 *  read twice counts twice). A body that calls no note reads none: a note is only ever called from the body, then from another note. */
const loadNoteStories = async (
  pkg: OpcPackage,
  relationships: ReadonlyMap<string, Relationship>,
  body: XNode,
): Promise<{ storyRoots: Story[]; noteStories: Map<NotePart, Story> }> => {
  const storyRoots: Story[] = [{ root: body, relationships }];
  const noteStories = new Map<NotePart, Story>();
  if (callsNotes(body)) {
    for (const kind of ["footnotes", "endnotes"] as const) {
      const relationship = findRelationshipOfKind(relationships, kind);
      const root = relationship ? await pkg.readXml(relationship.target) : undefined;
      if (relationship && root) {
        const story = { root, relationships: await pkg.relationships(relationship.target) };
        noteStories.set(kind, story);
        storyRoots.push(story);
      }
    }
  }
  return { storyRoots, noteStories };
};

/** Largest inflated size a 1×1 picture can have (a PNG or GIF of one pixel is a few hundred bytes; starting value, generous). */
const ONE_PIXEL_MAX_BYTES = 64 * 1024;

/** The 1×1 pixels among the pictures the Fallbacks of the body name: junk, never published in place of an unread Choice.
 *  Only the main part. */
const findPixelFallbacks = async (
  pkg: OpcPackage,
  relationships: ReadonlyMap<string, Relationship>,
  body: XNode,
): Promise<Set<string>> => {
  const pixelIds = new Set<string>();
  for (const relId of new Set(fallbackPictureRelIds(body))) {
    const relationship = internalImage(pkg, relationships, relId);
    if (!relationship) continue;
    // A 1×1 pixel is tiny: a picture declared larger is not one, and is never inflated for the probe (it would spend the
    // package budget the real pictures need). A damaged Fallback picture is simply not a known pixel.
    if ((pkg.declaredSize(relationship.target) ?? 0) > ONE_PIXEL_MAX_BYTES) continue;
    const bytes = await readUnlessDamaged(async () => {
      try {
        return await pkg.readBytes(relationship.target, ONE_PIXEL_MAX_BYTES);
      } catch (error) {
        if (error instanceof OverAllowanceError) return undefined;
        throw error;
      }
    });
    if (bytes && isOnePixel(bytes)) pixelIds.add(relId);
  }
  return pixelIds;
};

/** The picture each drawing of the document ends up with: Google's image for the drawings it matches (voie A), our SVG for the
 *  others. The export is asked only when a drawing was drawn, and never decides the document: any refusal leaves our SVG. */
const swapGoogleDrawings = async (
  drawings: DrawingLedger,
  drawingSource: GoogleDrawingSource | undefined,
  store: DrawingImageStore,
): Promise<ImageRef[]> => {
  const kept = drawings.slots.map((slot): ImageRef => slot.picture);
  if (drawingSource === undefined) return kept;
  const found = await readGooglePictures(drawings.slots, drawingSource);
  const svgUses = new Map<string, number>();
  for (const slot of drawings.slots) svgUses.set(slot.picture.sha256, (svgUses.get(slot.picture.sha256) ?? 0) + 1);
  found.forEach((picture, slotIndex) => {
    const slot = drawings.slots[slotIndex];
    if (picture === undefined || slot === undefined) return;
    // Google's picture counts in the drawings' own allowance, like our SVG,
    // which it replaces: the SVG's bytes are refunded when no other slot
    // still shows it.
    const svgSha = slot.picture.sha256;
    const svg = store.images.get(svgSha);
    const refund = svg !== undefined && (svgUses.get(svgSha) ?? 0) <= 1 ? svg.bytes.byteLength : 0;
    if (!store.images.has(picture.ref.sha256)) {
      if (store.bytes - refund + picture.bytes.byteLength > store.allowance) return;
      store.bytes += picture.bytes.byteLength;
      store.images.set(picture.ref.sha256, {
        sha256: picture.ref.sha256,
        bytes: picture.bytes,
        mimeType: picture.ref.mimeType,
      });
    }
    svgUses.set(svgSha, (svgUses.get(svgSha) ?? 1) - 1);
    if (refund > 0) {
      store.images.delete(svgSha);
      store.bytes -= refund;
    }
    kept[slotIndex] = picture.ref;
  });
  // An SVG no slot keeps is not attached.
  const stillDrawn = new Set(kept.map((ref) => ref.sha256));
  for (const slot of drawings.slots) if (!stillDrawn.has(slot.picture.sha256)) store.images.delete(slot.picture.sha256);
  return kept;
};

/** A part left out is said, one folded notice per kind: a chart kept out (bound or damaged part), a picture whose part is damaged. */
const buildNotices = (found: {
  stylesDefaulted: boolean;
  emptyFields: number;
  objects: DrawingObjects;
  imagesMissing: number;
  hiddenShapes: number;
  tablesWithheld: number;
  storyRoots: readonly Story[];
}): DocumentNotice[] => {
  const notices: DocumentNotice[] = [
    ...(found.stylesDefaulted ? [{ kind: "styles-defaulted" as const }] : []),
    ...(found.emptyFields > 0 ? [{ kind: "field-results-empty" as const, count: found.emptyFields }] : []),
  ];
  notices.push(
    ...unpublishedPartNotices({
      chartsWithheld: found.objects.chartsWithheld(),
      imagesMissing: found.imagesMissing,
      hiddenShapes: found.hiddenShapes,
      tablesWithheld: found.tablesWithheld,
      trackedDeletions: found.storyRoots.reduce((sum, story) => sum + countTrackedDeletions(story.root), 0),
    }),
  );
  return notices;
};

/** The three counters the readers report into, as callbacks on `tally`. */
const tallyReporters = (
  tally: Tally,
): { reportShapesNotDrawn: (count: number) => void; reportHiddenShape: () => void; reportEmptyField: () => void } => ({
  reportShapesNotDrawn: (count) => {
    tally.shapesNotDrawn += count;
  },
  reportHiddenShape: () => {
    tally.hiddenShapes++;
  },
  reportEmptyField: () => {
    tally.emptyFields++;
  },
});

/** Each pending drawing ref replaced by the picture kept for its slot (`swapGoogleDrawings`); every other ref unchanged. */
const withGooglePictures = (blocks: IRBlock[], kept: readonly ImageRef[]): IRBlock[] =>
  mapImageRefs(blocks, (ref) =>
    ref.sha256.startsWith(PENDING_DRAWING_REF)
      ? (kept[Number(ref.sha256.slice(PENDING_DRAWING_REF.length))] ?? ref)
      : ref,
  );

/** `onDamaged` names the format in the error the user sees — the Word file's
 *  or the Google Docs export's (27/09/2026): the
 *  one message a damaged package gives, while a defect of this reader stays
 *  its own error. */
export const readDocx = async (
  bytes: Uint8Array,
  onDamaged: () => ReaderError = createDamagedError,
  drawingSource?: GoogleDrawingSource,
  limits?: ReaderLimits,
  /** The caller's own labels, when it gave any: only the note call is written by this reader. */
  labelOverride?: PageLabelOverride,
): Promise<DocxReadResult> => {
  // The only label this reader writes is the note call, which both our tables spell the same way (`page-labels.ts`): the page
  // language changes nothing here, the caller's override changes everything.
  const labels = resolveLabels("en", labelOverride);
  const pkg = await openPackage(bytes, onDamaged);
  const document = await pkg.readXml(pkg.mainPart);
  const body = document ? findChild(document, "w:body") : undefined;
  if (!body) throw onDamaged();

  const relationships = await pkg.relationships(pkg.mainPart);
  const { styles, numbering, stylesDefaulted } = await readFormattingParts(pkg, relationships);
  const images = pictures(pkg, onDamaged, limits);
  const drawingStore = newDrawingImageStore(limits);
  const tally: Tally = { shapesNotDrawn: 0, hiddenShapes: 0, emptyFields: 0 };
  const { reportShapesNotDrawn, reportHiddenShape, reportEmptyField } = tallyReporters(tally);
  // The drawings we drew, each a pending ref until Google's export has been
  // asked (D2 voie A, `docx-reader/google-drawings.ts`).
  const drawings = createDrawingLedger();
  const { called, noteCall } = newNoteCalls();
  // Bookmarks become anchors only where a link of the body targets them.
  const anchors = { targeted: targetedBookmarks(body, relationships), pending: [], placed: new Set<string>() };
  const { storyRoots, noteStories } = await loadNoteStories(pkg, relationships, body);
  const objects = await preloadDrawingObjects(pkg, storyRoots, limits);
  const pixelIds = await findPixelFallbacks(pkg, relationships, body);
  const textBoxBlocks = new Set<IRBlock>();
  const page = findLargestPage(body);
  // Read only when a content control is bound to data (M5, 29/11/2026, `ooxml/data-binding.ts`).
  const boundValueOf = hasMatchingNode(body, (node) => qualifiedNameOf(node) === "w:dataBinding")
    ? createBindingResolver(
        await loadCustomXmlStore(pkg),
        storyRoots.map((story) => story.root),
      )
    : undefined;
  // What the body and the notes are read with alike.
  const shared = {
    styles,
    numbering,
    noteCall,
    page,
    boundValueOf,
    anchors,
    drawingImage: drawingStore.register,
    reportShapesNotDrawn,
    reportHiddenShape,
    drawings,
    objects,
    limits,
    labels,
  };
  const bodyBlocks = readBlocks(body, {
    ...shared,
    textBoxBlocks,
    reportEmptyField,
    isPixelImage: (relId) => pixelIds.has(relId),
    relationships,
    imageLookup: images.lookup(relationships),
    fields: [],
  });
  // A one-row table of side-by-side prose becomes columns: on the body's own blocks only (never a note, a cell, a text box).
  const blocks = layoutTablesToColumns(bodyBlocks, textBoxBlocks);
  blocks.push(...noteBlocks(noteStories, called, shared, images.lookup));
  // The words of every SmartArt, in one collapsed block (milestone 0 of the
  // diagram text: they were lost before), after the notes were read.
  blocks.push(...objects.gatheredCacheBlocks());
  const kept = await swapGoogleDrawings(drawings, drawingSource, drawingStore);
  const drawn = withGooglePictures(dropDeadAnchorLinks(blocks, anchors.placed), kept);
  const resolved = await images.resolve(drawn);
  // A table wider than MAX_TABLE_COLS or longer than MAX_TABLE_ROWS is not published, and said (one notice for the document).
  const { blocks: published, withheld: tablesWithheld } = withholdOversizedTables(
    columnsBackToTables(resolved.blocks),
    undefined,
    limits,
  );
  const doc: IRDoc = { blocks: published };
  assertNoPendingRef(doc);
  const notices = buildNotices({
    stylesDefaulted,
    emptyFields: tally.emptyFields,
    objects,
    imagesMissing: resolved.dropped,
    hiddenShapes: tally.hiddenShapes,
    tablesWithheld,
    storyRoots,
  });
  return {
    doc,
    images: [...resolved.images, ...drawingStore.images.values()],
    ...(tally.shapesNotDrawn > 0 ? { drawingShapesNotDrawn: tally.shapesNotDrawn } : {}),
    ...(notices.length > 0 ? { notices } : {}),
  };
};

/** The `w:del` elements of a story that hold text (`w:delText` or `w:t`, anywhere inside): the deletions the reader drops.
 *  A paragraph-mark deletion (`w:rPr/w:del`) holds none and is not counted. */
const countTrackedDeletions = (node: XNode): number => {
  if (qualifiedNameOf(node) === "w:del") return holdsText(node) ? 1 : 0;
  return childNodesOf(node).reduce((sum, childNode) => sum + countTrackedDeletions(childNode), 0);
};

const holdsText = (node: XNode): boolean =>
  hasMatchingNode(node, (descendant) => {
    const tag = qualifiedNameOf(descendant);
    return (tag === "w:delText" || tag === "w:t") && textContentOf(descendant).trim().length > 0;
  });

/** Whether the body holds a note call anywhere (a superset of the calls the walk reads). */
const callsNotes = (node: XNode): boolean =>
  hasMatchingNode(node, (descendant) => {
    const tag = qualifiedNameOf(descendant);
    return tag === "w:footnoteReference" || tag === "w:endnoteReference";
  });

const NOTE_ELEMENT: Record<NotePart, string> = { footnotes: "w:footnote", endnotes: "w:endnote" };

/**
 * The notes the body calls, in call order, as IR `footnote` blocks (grouped at
 * the end of the page by the renderer, in one numbered list). A note is a
 * story of its own part (footnotes.xml or endnotes.xml), walked with THAT
 * part's relationships. The note's own mark (`w:footnoteRef`,
 * `w:endnoteRef`) is not read — the renderer numbers the list. A note called
 * but absent from its part gives an EMPTY block, so that the list positions
 * still match the numbers in the text.
 */
const noteBlocks = (
  stories: ReadonlyMap<NotePart, { root: XNode; relationships: ReadonlyMap<string, Relationship> }>,
  called: readonly { part: NotePart; id: string }[],
  shared: Pick<
    ReadContext,
    | "styles"
    | "numbering"
    | "page"
    | "noteCall"
    | "anchors"
    | "drawingImage"
    | "reportShapesNotDrawn"
    | "reportHiddenShape"
    | "drawings"
    | "objects"
    | "limits"
    | "labels"
  >,
  imageLookup: (relationships: ReadonlyMap<string, Relationship>) => ImageLookup,
): IRBlock[] => {
  if (called.length === 0) return [];
  const parts = new Map<NotePart, { notes: Map<string | undefined, XNode>; base: ReadContext } | undefined>();
  for (const [kind, { root, relationships }] of stories) {
    parts.set(kind, {
      notes: new Map(findChildren(root, NOTE_ELEMENT[kind]).map((note) => [attributeOf(note, "w:id"), note] as const)),
      base: { ...shared, relationships, imageLookup: imageLookup(relationships), fields: [] },
    });
  }
  const footnotes: IRBlock[] = [];
  // `called` may grow while notes are read (a call inside a note).
  for (let callIndex = 0; callIndex < called.length; callIndex++) {
    const call = called[callIndex];
    const part = call ? parts.get(call.part) : undefined;
    const note = call && part ? part.notes.get(call.id) : undefined;
    const blocks = note && part ? readBlocks(note, withFreshFields(part.base)) : [];
    footnotes.push({ kind: "footnote", id: String(callIndex + 1), blocks: withoutLeadingSpace(blocks) });
  }
  return footnotes;
};

/** A note's text starts after its mark (`w:footnoteRef`), usually with the
 *  space that separated the mark from the words. The mark is not published
 *  (the list numbers the note), so that space would open the note: it goes.
 *  The anchors a note opens with stay where they are and the space is taken
 *  from the first inline after them: an anchor is empty text, and dropping it
 *  as « space » left a link to it pointing nowhere — the anchor was already
 *  counted as written (27/09/2026). */
const withoutLeadingSpace = (blocks: IRBlock[]): IRBlock[] => {
  const [first, ...rest] = blocks;
  if (first?.kind !== "paragraph") return blocks;
  const headIndex = first.inlines.findIndex((inline) => inline.anchor === undefined);
  const head = first.inlines[headIndex];
  if (!head || head.image) return blocks;
  const text = head.text.replace(/^\s+/, "");
  const inlines = [
    ...first.inlines.slice(0, headIndex),
    ...(text.length > 0 ? [{ ...head, text }] : []),
    ...first.inlines.slice(headIndex + 1),
  ];
  return [{ ...first, inlines }, ...rest];
};
