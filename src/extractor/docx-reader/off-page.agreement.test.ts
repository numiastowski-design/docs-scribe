/**
 * Review of 29/11/2026, nit (e): the off-page rule is written twice on purpose — the page (`objects.ts#isOffPage`,
 * `#isVmlOffPage`) and the word-loss reading (`pipeline/source-reading-docx.ts#drawingOffPage`, `#vmlOffPage`), so a bug
 * of one cannot pass its own check. This test runs both on the same boxes and asserts the same decision for each. A
 * disagreement is a false « lost » (page drops, reading expects) or a dropped word nobody counts.
 */
import JSZip from "jszip";
import { describe, expect, it } from "vitest";

import type { IRBlock } from "doc-ir";
import { readDocx } from "./index";
import { readSource, wordsOf } from "../../pipeline/source-reading-docx";
import { PAGE_SIZED_LIMITS } from "../page-caps.test.support";

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
  'xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" ' +
  'xmlns:v="urn:schemas-microsoft-com:vml"';
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
/** A4, margins 1440 twips left and right; the right one wider for a mirrored-margin case. */
const SECTION =
  '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="2880" w:bottom="1440" w:left="1440" w:gutter="0"/></w:sectPr>';

const drawing = (h: string, v: string, extra = ""): string =>
  `<w:drawing><wp:anchor${extra} behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/>` +
  `${h}${v}<wp:extent cx="1000000" cy="500000"/><wp:docPr id="1" name="b"/>` +
  '<a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp>' +
  '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1000000" cy="500000"/></a:xfrm></wps:spPr>' +
  "<wps:txbx><w:txbxContent><w:p><w:r><w:t>boxword</w:t></w:r></w:p></w:txbxContent></wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing>";
const pos = (axis: "H" | "V", from: string, offset: number): string =>
  `<wp:position${axis} relativeFrom="${from}"><wp:posOffset>${offset}</wp:posOffset></wp:position${axis}>`;
const vml = (style: string): string =>
  `<w:pict><v:shape style="${style}"><v:textbox><w:txbxContent><w:p><w:r><w:t>boxword</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict>`;

const BOXES: Record<string, string> = {
  "page, inside": drawing(pos("H", "page", 1_000_000), pos("V", "page", 1_000_000)),
  "page, right off": drawing(pos("H", "page", 8_000_000), pos("V", "page", 1_000_000)),
  "page, left off": drawing(pos("H", "page", -1_500_000), pos("V", "page", 1_000_000)),
  "page, straddles": drawing(pos("H", "page", 7_000_000), pos("V", "page", 1_000_000)),
  "margin, right off": drawing(pos("H", "margin", 6_700_000), pos("V", "page", 1_000_000)),
  "margin, below off": drawing(pos("H", "page", 1_000_000), pos("V", "margin", 9_800_000)),
  "margin, mirrored kept": drawing(pos("H", "margin", -2_000_000), pos("V", "page", 1_000_000)),
  "column, far": drawing(pos("H", "column", 90_000_000), pos("V", "paragraph", 0)),
  "simplePos, off": drawing("", "", ' simplePos="1"').replace(
    '<wp:simplePos x="0" y="0"/>',
    '<wp:simplePos x="99999999" y="0"/>',
  ),
  "vml page, right off": vml(
    "position:absolute;margin-left:600pt;margin-top:10pt;width:100pt;height:50pt;mso-position-horizontal-relative:page",
  ),
  "vml margin, right off": vml(
    "position:absolute;margin-left:530pt;margin-top:10pt;width:100pt;height:50pt;mso-position-horizontal-relative:margin",
  ),
  "vml page, inside": vml(
    "position:absolute;margin-left:100pt;margin-top:10pt;width:100pt;height:50pt;mso-position-horizontal-relative:page",
  ),
  "vml text frame": vml("position:absolute;margin-left:900pt;margin-top:10pt;width:100pt;height:50pt"),
  "vml left beside margin": vml(
    "position:absolute;left:600pt;margin-left:-500pt;margin-top:10pt;width:100pt;height:50pt;mso-position-horizontal-relative:page",
  ),
  "vml rotated": vml(
    "position:absolute;margin-left:600pt;margin-top:10pt;width:100pt;height:50pt;rotation:90;mso-position-horizontal-relative:page",
  ),
};

const docxOf = async (box: string): Promise<Uint8Array> => {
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
    "word/document.xml",
    `<?xml version="1.0"?><w:document ${NS}><w:body><w:p><w:r><w:t>host</w:t></w:r><w:r>${box}</w:r></w:p>${SECTION}</w:body></w:document>`,
  );
  return zip.generateAsync({ type: "uint8array" });
};

const onPage = (blocks: readonly IRBlock[]): boolean => JSON.stringify(blocks).includes("boxword");

describe("review 29/11, nit (e) — the page and the word-loss reading make the same off-page decision", () => {
  it("every box: published on the page if and only if its word is expected", async () => {
    const decisions: Record<string, { page: boolean; reading: boolean }> = {};
    for (const [name, box] of Object.entries(BOXES)) {
      const bytes = await docxOf(box);
      const { doc } = await readDocx(bytes);
      const { text } = await readSource(bytes, undefined, PAGE_SIZED_LIMITS);
      decisions[name] = { page: onPage(doc.blocks), reading: wordsOf(text).includes("boxword") };
    }
    for (const [name, { page, reading }] of Object.entries(decisions)) expect(reading, name).toBe(page);
    // The fixture exercises both decisions: some boxes dropped, some kept.
    const kept = Object.values(decisions).filter((d) => d.page).length;
    expect(kept).toBeGreaterThan(0);
    expect(kept).toBeLessThan(Object.keys(decisions).length);
  });
});
