/**
 * M5 (29/11/2026): a plain-text content control bound to data (`w:dataBinding`, ECMA-376 Part 1 §17.5.2.6) shows the
 * bound node's text, not its cached run content, when the mapping is a simple absolute path into a Custom XML Data part
 * found by its item id. Any other mapping keeps the cache. The word-loss reading follows the same rule, so the check
 * does not count the replaced cache as lost. Crafted packages: the rule is under test.
 */
import JSZip from "jszip";
import { describe, expect, it } from "vitest";

import type { IRBlock } from "doc-ir";
import { readDocx } from "./index";
import { readSource, wordsOf } from "../../pipeline/source-reading-docx";
import { PAGE_SIZED_LIMITS } from "../page-caps.test.support";
import { parseXml } from "../ooxml/xml";
import { createBindingResolver, MAX_BOUND_CHARS } from "../ooxml/data-binding";

const W_NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const ITEM_ID = "{8A1B2C3D-0000-4000-8000-00000000ABCD}";
const DATA =
  '<?xml version="1.0"?><cp:props xmlns:cp="urn:example:cover"><cp:title>Bound Title</cp:title>' +
  "<cp:people><cp:name>First Person</cp:name><cp:name>Second Person</cp:name></cp:people></cp:props>";

/** A document whose body is `body`, with one Custom XML Data part holding `DATA` under `ITEM_ID` unless `withPart` is false. */
const docxOf = async (body: string, withPart = true): Promise<Uint8Array> => {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/></Types>',
  );
  zip.file(
    "_rels/.rels",
    `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="word/document.xml"/></Relationships>`,
  );
  zip.file(
    "word/_rels/document.xml.rels",
    `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${
      withPart ? `<Relationship Id="rIdX" Type="${REL}/customXml" Target="../customXml/item1.xml"/>` : ""
    }</Relationships>`,
  );
  if (withPart) {
    zip.file("customXml/item1.xml", DATA);
    zip.file(
      "customXml/_rels/item1.xml.rels",
      `<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/customXmlProps" Target="itemProps1.xml"/></Relationships>`,
    );
    zip.file(
      "customXml/itemProps1.xml",
      `<?xml version="1.0"?><ds:datastoreItem ds:itemID="${ITEM_ID}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"/>`,
    );
  }
  zip.file("word/document.xml", `<?xml version="1.0"?><w:document ${W_NS}><w:body>${body}</w:body></w:document>`);
  return zip.generateAsync({ type: "uint8array" });
};

/** A paragraph « Title: » followed by a plain-text control mapped to `xpath`, its cache « Cached Words ». */
const bound = (xpath: string, extra = "<w:text/>"): string =>
  '<w:p><w:r><w:t xml:space="preserve">Title: </w:t></w:r><w:sdt><w:sdtPr>' +
  `<w:dataBinding w:prefixMappings="xmlns:ns0='urn:example:cover'" w:xpath="${xpath}" w:storeItemID="${ITEM_ID}"/>${extra}` +
  "</w:sdtPr><w:sdtContent><w:r><w:t>Cached Words</w:t></w:r></w:sdtContent></w:sdt></w:p>";

const pageText = async (bytes: Uint8Array): Promise<string> => {
  const { doc } = await readDocx(bytes);
  const texts: string[] = [];
  const walk = (blocks: readonly IRBlock[]): void => {
    for (const b of blocks) if (b.kind === "paragraph") texts.push(b.inlines.map((i) => i.text).join(""));
  };
  walk(doc.blocks);
  return texts.join(" | ");
};
const expectedWords = async (bytes: Uint8Array): Promise<string[]> =>
  wordsOf((await readSource(bytes, undefined, PAGE_SIZED_LIMITS)).text);

describe("M5 (29/11) — a content control bound to data shows the bound value", () => {
  it("a simple absolute path into the part: the bound node's text, on the page and in the expected words", async () => {
    const bytes = await docxOf(bound("/ns0:props[1]/ns0:title[1]"));
    // Failure value: « Title: Cached Words » (the cache is always published).
    expect(await pageText(bytes)).toBe("Title: Bound Title");
    expect(await expectedWords(bytes)).toEqual(["title", "bound", "title"]);
  });

  it("a position step picks the n-th element of that name", async () => {
    const bytes = await docxOf(bound("/ns0:props/ns0:people/ns0:name[2]"));
    expect(await pageText(bytes)).toBe("Title: Second Person");
  });

  it("a complex path (predicate, descendant axis, function), an unknown prefix or a missing node: the cache", async () => {
    for (const xpath of [
      "/ns0:props/ns0:people/ns0:name[text()='First Person']",
      "//ns0:title",
      "/ns0:props/ns0:missing[1]",
      "/zz:props/zz:title",
      "string(/ns0:props/ns0:title)",
    ]) {
      const bytes = await docxOf(bound(xpath));
      expect(await pageText(bytes), xpath).toBe("Title: Cached Words");
      expect(await expectedWords(bytes), xpath).toEqual(["title", "cached", "words"]);
    }
  });

  it("no Custom XML Data part with that id: the cache", async () => {
    expect(await pageText(await docxOf(bound("/ns0:props/ns0:title"), false))).toBe("Title: Cached Words");
  });

  it("a control that is not plain text (a date, a drop-down, rich text): the cache, its displayed form", async () => {
    for (const extra of ['<w:date><w:dateFormat w:val="d MMMM yyyy"/></w:date>', "<w:dropDownList/>", ""]) {
      expect(await pageText(await docxOf(bound("/ns0:props/ns0:title", extra))), extra).toBe("Title: Cached Words");
    }
  });
});

describe("review 29/11, defect 2 — the bound text of a document is capped in total", () => {
  /** A document whose custom XML holds one 600 000-character value, bound by three plain-text controls. */
  const heavy = async (): Promise<Uint8Array> => {
    const zip = await JSZip.loadAsync(await docxOf(bound("/ns0:props/ns0:title").repeat(3)));
    zip.file(
      "customXml/item1.xml",
      `<?xml version="1.0"?><cp:props xmlns:cp="urn:example:cover"><cp:title>${"a".repeat(600_000)}</cp:title></cp:props>`,
    );
    return zip.generateAsync({ type: "uint8array" });
  };

  it("past MAX_BOUND_CHARS the next controls keep their cache, on the page and in the expected words", async () => {
    const bytes = await heavy();
    const lines = (await pageText(bytes)).split(" | ");
    // Failure value: three bound lines (3 × 600 000 characters, no total cap).
    expect(lines.map((line) => (line.length > 1000 ? "bound" : line))).toEqual([
      "bound",
      "Title: Cached Words",
      "Title: Cached Words",
    ]);
    expect((await expectedWords(bytes)).filter((word) => word === "cached")).toHaveLength(2);
  });
});

describe("review 29/11, defect 3 — a hidden bound control is hidden on both sides", () => {
  it("the control's run properties hide it (w:vanish): no bound word on the page, none expected", async () => {
    const hidden = bound("/ns0:props/ns0:title", "<w:rPr><w:vanish/></w:rPr><w:text/>");
    const bytes = await docxOf(hidden);
    expect(await pageText(bytes)).toBe("Title: ");
    // Failure value: ["title", "bound", "title"] (the reading pushed the bound text without the hidden test).
    expect(await expectedWords(bytes)).toEqual(["title"]);
  });
});

describe("review 29/11, nit (a) — a block-level bound control with an empty content", () => {
  it("shows nothing on the page and is expected nowhere", async () => {
    const block =
      `<w:sdt><w:sdtPr><w:dataBinding w:prefixMappings="xmlns:ns0='urn:example:cover'" w:xpath="/ns0:props/ns0:title" w:storeItemID="${ITEM_ID}"/><w:text/></w:sdtPr><w:sdtContent/></w:sdt>` +
      "<w:p><w:r><w:t>After</w:t></w:r></w:p>";
    const bytes = await docxOf(block);
    expect(await pageText(bytes)).toBe("After");
    // Failure value: ["bound", "title", "after"] (the reading took the empty content for an inline control).
    expect(await expectedWords(bytes)).toEqual(["after"]);
  });
});

describe("counter-review 29/11, defect 1 — resolving stops once the document's budget is spent, the walk counted", () => {
  it("400 mappings differing only by an unused prefix, over a part of 120 000 elements: the work stays bounded", async () => {
    const part = `<cp:props xmlns:cp="urn:example:cover"><cp:title>${"<b>a</b>".repeat(120_000)}</cp:title></cp:props>`;
    const root = parseXml(part);
    if (!root) throw new Error("fixture does not parse");
    const store = new Map([["8A1B2C3D-0000-4000-8000-00000000ABCD", root]]);
    const sdtPrs = Array.from({ length: 400 }, (_, i) => {
      const node = parseXml(
        `<w:sdtPr ${W_NS}><w:dataBinding w:prefixMappings="xmlns:ns0='urn:example:cover' xmlns:x${i}='u'" w:xpath="/ns0:props/ns0:title" w:storeItemID="${ITEM_ID}"/><w:text/></w:sdtPr>`,
      );
      if (!node) throw new Error("fixture does not parse");
      return node;
    });
    const paragraphs = { "w:body": sdtPrs.map((sdtPr) => ({ "w:p": [{ "w:sdt": [sdtPr, { "w:sdtContent": [] }] }] })) };
    const resolver = createBindingResolver(store, [paragraphs]);
    // Failure value: undefined (no work counted) — every key walked its 240 000 nodes.
    expect(resolver.work).toBeLessThanOrEqual(2 * MAX_BOUND_CHARS);
    expect(sdtPrs.filter((sdtPr) => resolver(sdtPr) !== undefined).length).toBeLessThan(10);
  });
});

describe("counter-review 29/11, defect 3 — past the cap, the page and the reading agree control by control", () => {
  it("an inline control holding a paragraph is charged on both sides, in document order", async () => {
    const control = (cache: string, content: (run: string) => string): string =>
      "<w:p><w:sdt><w:sdtPr>" +
      `<w:dataBinding w:prefixMappings="xmlns:ns0='urn:example:cover'" w:xpath="/ns0:props/ns0:title" w:storeItemID="${ITEM_ID}"/><w:text/>` +
      `</w:sdtPr><w:sdtContent>${content(`<w:r><w:t>${cache}</w:t></w:r>`)}</w:sdtContent></w:sdt></w:p>`;
    const body =
      control("cacheone", (run) => `<w:p>${run}</w:p>`) +
      control("cachetwo", (run) => run) +
      control("cachethree", (run) => run);
    const zip = await JSZip.loadAsync(await docxOf(body));
    zip.file(
      "customXml/item1.xml",
      `<?xml version="1.0"?><cp:props xmlns:cp="urn:example:cover"><cp:title>${"a".repeat(600_000)}</cp:title></cp:props>`,
    );
    const bytes = await zip.generateAsync({ type: "uint8array" });
    const caches = ["cacheone", "cachetwo", "cachethree"];
    const page = await pageText(bytes);
    const words = await expectedWords(bytes);
    const onPage = caches.filter((cache) => page.includes(cache));
    // Failure value: the page binds the first control and shows the two others' caches; the reading binds the second.
    expect(caches.filter((cache) => words.includes(cache))).toEqual(onPage);
    expect(onPage).toEqual(["cachetwo", "cachethree"]);
  });
});

describe("counter-review 29/11 (2), defect 1 — a namespace scope is never copied per element", () => {
  it("10 levels of 900 declarations over 60 000 declaring candidates cost about what the same part with plain attributes costs", () => {
    const declarations = (level: number): string =>
      Array.from({ length: 900 }, (_, i) => ` xmlns:p${level}x${i}="urn:${level}:${i}"`).join("");
    const partOf = (declaring: boolean) => {
      let inner = `${'<cp:a xmlns:z="v"/>'.repeat(60_000)}<cp:title>found</cp:title>`;
      for (let level = 9; level >= 0; level--) inner = `<cp:s${declarations(level)}>${inner}</cp:s>`;
      // The baseline carries the same attributes, plain ("xmlnsx" for "xmlns:", same length): the ratio isolates the
      // namespace scope.
      const body = declaring ? inner : inner.replaceAll("xmlns:", "xmlnsx");
      const root = parseXml(`<cp:props xmlns:cp="urn:example:cover">${body}</cp:props>`);
      if (!root) throw new Error("fixture does not parse");
      return root;
    };
    const sdtPr = parseXml(
      `<w:sdtPr ${W_NS}><w:dataBinding w:prefixMappings="xmlns:ns0='urn:example:cover'" w:xpath="/ns0:props${"/ns0:s".repeat(10)}/ns0:title" w:storeItemID="${ITEM_ID}"/><w:text/></w:sdtPr>`,
    );
    if (!sdtPr) throw new Error("fixture does not parse");
    // Each sample resolves four times, so the plain baseline stays far above the clock's grain on a fast machine too.
    const SAMPLE_RUNS = 4;
    const resolve = (root: ReturnType<typeof partOf>): { value: string | undefined; ms: number } => {
      const started = performance.now();
      let value: string | undefined;
      for (let run = 0; run < SAMPLE_RUNS; run++) {
        const resolver = createBindingResolver(new Map([["8A1B2C3D-0000-4000-8000-00000000ABCD", root]]), [
          { "w:body": [{ "w:p": [{ "w:sdt": [sdtPr, { "w:sdtContent": [] }] }] }] },
        ]);
        value = resolver(sdtPr);
      }
      return { value, ms: performance.now() - started };
    };
    const declaring = partOf(true);
    const plain = partOf(false);
    expect(resolve(declaring).value).toBe("found");
    const baseline = Math.min(resolve(plain).ms, resolve(plain).ms);
    expect(baseline).toBeGreaterThan(20);
    const ratio = Math.min(resolve(declaring).ms, resolve(declaring).ms) / baseline;
    // Failure value: hundreds of times (each declaring candidate copied the 9 000-entry scope).
    expect(ratio).toBeLessThan(3);
  });
});

describe("counter-review 29/11 (2), test gap — the nodes walked are charged: the decision shows it", () => {
  it("five mappings over a value of one character and 240 000 empty elements: the fifth keeps its cache", async () => {
    const caches = ["cacheone", "cachetwo", "cachethree", "cachefour", "cachefive"];
    const control = (i: number, cache: string): string =>
      "<w:p><w:sdt><w:sdtPr>" +
      `<w:dataBinding w:prefixMappings="xmlns:ns0='urn:example:cover' xmlns:k${i}='u'" w:xpath="/ns0:props/ns0:title" w:storeItemID="${ITEM_ID}"/><w:text/>` +
      `</w:sdtPr><w:sdtContent><w:r><w:t>${cache}</w:t></w:r></w:sdtContent></w:sdt></w:p>`;
    const zip = await JSZip.loadAsync(await docxOf(caches.map((cache, i) => control(i, cache)).join("")));
    // 960 KB, under MAX_CUSTOM_XML_BYTES.
    zip.file(
      "customXml/item1.xml",
      `<cp:props xmlns:cp="urn:example:cover"><cp:title>${"<b/>".repeat(240_000)}x</cp:title></cp:props>`,
    );
    const bytes = await zip.generateAsync({ type: "uint8array" });
    const page = await pageText(bytes);
    // Each mapping walks about 240 000 nodes: four fit MAX_BOUND_CHARS, the fifth does not. Failure value (no walk
    // charged): the five controls bound, no cache shown.
    expect(caches.filter((cache) => page.includes(cache))).toEqual(["cachefive"]);
    expect((await expectedWords(bytes)).filter((word) => word.startsWith("cache"))).toEqual(["cachefive"]);
  });
});

describe("third counter-review 29/11, test gaps — attributes read and scope links visited are charged", () => {
  /** A document of `count` controls, each its own mapping (an unused prefix differs), bound to `part` by `xpath`. */
  const documentOf = async (count: number, xpath: string, part: string): Promise<Uint8Array> => {
    const control = (i: number): string =>
      "<w:p><w:sdt><w:sdtPr>" +
      `<w:dataBinding w:prefixMappings="xmlns:ns0='urn:example:cover' xmlns:k${i}='u'" w:xpath="${xpath}" w:storeItemID="${ITEM_ID}"/><w:text/>` +
      `</w:sdtPr><w:sdtContent><w:r><w:t>cache${i}</w:t></w:r></w:sdtContent></w:sdt></w:p>`;
    const zip = await JSZip.loadAsync(await docxOf(Array.from({ length: count }, (_, i) => control(i)).join("")));
    zip.file("customXml/item1.xml", part);
    return zip.generateAsync({ type: "uint8array" });
  };

  it("20 siblings of 4 000 attributes (MAX_XML_ATTRIBUTES is 4 096) are read by every mapping: past the budget, the last control keeps its cache", async () => {
    const attributes = Array.from({ length: 4_000 }, (_, i) => ` a${i}=""`).join("");
    const part = `<cp:props xmlns:cp="urn:example:cover">${`<cp:big${attributes}/>`.repeat(20)}<cp:title>x</cp:title></cp:props>`;
    const page = await pageText(await documentOf(14, "/ns0:props/ns0:title", part));
    // About 80 000 per mapping: twelve fit MAX_BOUND_CHARS. Failure value (attributes not charged): the fourteen bound.
    expect(page.includes("cache0")).toBe(false);
    expect(page.includes("cache13")).toBe(true);
  });

  it("15 000 candidates 60 declaring levels down: each lookup walks the chain, the second mapping keeps its cache", async () => {
    let inner = `${"<cp:a/>".repeat(15_000)}<cp:title>x</cp:title>`;
    for (let level = 59; level >= 0; level--) inner = `<cp:s xmlns:q${level}="u">${inner}</cp:s>`;
    const part = `<cp:props xmlns:cp="urn:example:cover">${inner}</cp:props>`;
    const page = await pageText(await documentOf(2, `/ns0:props${"/ns0:s".repeat(60)}/ns0:title`, part));
    // About 15 000 × 61 links per mapping: the first fits, the second does not. Failure value (links not charged): both
    // bound.
    expect(page.includes("cache0")).toBe(false);
    expect(page.includes("cache1")).toBe(true);
  });
});
