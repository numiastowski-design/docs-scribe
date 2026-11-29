/**
 * M1 (29/11/2026): a number under a format code outside what we write is published EMPTY, never as its stored value,
 * and counted per sheet (`number-format-unsupported`). A code we write that cannot show the value keeps today's raw
 * value. The word-loss reading does not expect the emptied cells. Crafted workbook: the rule is under test.
 */
import JSZip from "jszip";
import { describe, expect, it } from "vitest";

import { readXlsxConservationSource } from "../pipeline/source-reading-xlsx";
import { isDeclaredFormatSource } from "../pipeline/conservation-source";
import { extractXlsx } from "./xlsx";
import { PAGE_SIZED_LIMITS } from "./page-caps.test.support";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

/** A1 `[DBNum1]0` (5), A2 `0,.00` (1234567), A3 `mm-dd-yy` (0), A4 `#,##0.00` (1234.5), A5 an ISO date cell (`t="d"`)
 *  under `[DBNum1]0`. */
const workbook = async (): Promise<Uint8Array> => {
  const zip = new JSZip();
  zip.file(
    "[Content_Types].xml",
    `${DECL}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="application/xml"/></Types>`,
  );
  zip.file(
    "_rels/.rels",
    `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`,
  );
  zip.file(
    "xl/workbook.xml",
    `${DECL}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
  );
  zip.file(
    "xl/_rels/workbook.xml.rels",
    `${DECL}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="${REL}/styles" Target="styles.xml"/></Relationships>`,
  );
  zip.file(
    "xl/styles.xml",
    `${DECL}<styleSheet xmlns="${MAIN}"><numFmts count="4">` +
      '<numFmt numFmtId="164" formatCode="[DBNum1]0"/><numFmt numFmtId="165" formatCode="0,.00"/>' +
      '<numFmt numFmtId="166" formatCode="mm-dd-yy"/><numFmt numFmtId="167" formatCode="#,##0.00"/></numFmts>' +
      '<cellXfs count="4"><xf numFmtId="164"/><xf numFmtId="165"/><xf numFmtId="166"/><xf numFmtId="167"/></cellXfs></styleSheet>',
  );
  zip.file(
    "xl/worksheets/sheet1.xml",
    `${DECL}<worksheet xmlns="${MAIN}"><sheetData>` +
      '<row r="1"><c r="A1" s="0"><v>5</v></c><c r="B1" t="inlineStr"><is><t>one</t></is></c></row>' +
      '<row r="2"><c r="A2" s="1"><v>1234567</v></c><c r="B2" t="inlineStr"><is><t>two</t></is></c></row>' +
      '<row r="3"><c r="A3" s="2"><v>0</v></c></row>' +
      '<row r="4"><c r="A4" s="3"><v>1234.5</v></c></row>' +
      '<row r="5"><c r="A5" s="0" t="d"><v>2026-01-31</v></c><c r="B5" t="inlineStr"><is><t>five</t></is></c></row>' +
      "</sheetData></worksheet>",
  );
  return new Uint8Array(await zip.generateAsync({ type: "uint8array" }));
};

describe("M1 (29/11) — a number format code we do not write publishes an empty cell, counted", () => {
  it("the two unsupported codes give empty cells and one notice for the sheet; the others are unchanged", async () => {
    const { doc, notices } = await extractXlsx(await workbook(), "en", PAGE_SIZED_LIMITS);
    const page = JSON.stringify(doc);
    expect(page).not.toContain("46053");
    // Failure value: « 5 » and « 1234567 » published as their stored values, no notice.
    expect(page).not.toContain('"5"');
    expect(page).not.toContain("1234567");
    expect(page).toContain('"0"');
    expect(page).toContain("1,234.50");
    expect(notices).toContainEqual({ kind: "number-format-unsupported", sheet: "S", count: 3 });
  });

  it("the word-loss reading does not expect the emptied cells, a date cell included", async () => {
    const source = await readXlsxConservationSource(await workbook(), PAGE_SIZED_LIMITS);
    if (!isDeclaredFormatSource(source)) throw new Error("expected a declared-format source");
    expect((source.numericCells ?? []).map((cell) => cell.ref)).toEqual(["S!A3", "S!A4"]);
  });
});

describe("M1 (29/11) — a 1904-system workbook: the word-loss reading takes the same date system as the page", () => {
  /** One ISO date cell, 1902-01-01, under `0;[DBNum1]0`: a positive serial in the 1900 system (section 0, written), a
   *  negative one in the 1904 system (section 1, a code we do not write: empty). */
  const dated = async (date1904: boolean): Promise<Uint8Array> => {
    const zip = await JSZip.loadAsync(await workbook());
    zip.file(
      "xl/workbook.xml",
      `${DECL}<workbook xmlns="${MAIN}" xmlns:r="${REL}"><workbookPr date1904="${date1904 ? 1 : 0}"/><sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets></workbook>`,
    );
    zip.file(
      "xl/styles.xml",
      `${DECL}<styleSheet xmlns="${MAIN}"><numFmts count="1"><numFmt numFmtId="164" formatCode="0;[DBNum1]0"/></numFmts>` +
        '<cellXfs count="1"><xf numFmtId="164"/></cellXfs></styleSheet>',
    );
    zip.file(
      "xl/worksheets/sheet1.xml",
      `${DECL}<worksheet xmlns="${MAIN}"><sheetData><row r="1"><c r="A1" s="0" t="d"><v>1902-01-01</v></c>` +
        '<c r="B1" t="inlineStr"><is><t>kept</t></is></c></row></sheetData></worksheet>',
    );
    return new Uint8Array(await zip.generateAsync({ type: "uint8array" }));
  };
  const expectedCells = async (bytes: Uint8Array): Promise<string[]> => {
    const source = await readXlsxConservationSource(bytes, PAGE_SIZED_LIMITS);
    if (!isDeclaredFormatSource(source)) throw new Error("expected a declared-format source");
    return (source.numericCells ?? []).map((cell) => cell.ref);
  };

  it("1904 system: the page empties the cell and counts it, the reading does not expect it", async () => {
    const bytes = await dated(true);
    const { notices } = await extractXlsx(bytes, "en", PAGE_SIZED_LIMITS);
    expect(notices).toContainEqual({ kind: "number-format-unsupported", sheet: "S", count: 1 });
    // Failure value: [ 'S!A1' ] (the reading assumed the 1900 system: a positive serial, a written cell).
    expect(await expectedCells(bytes)).toEqual([]);
  });

  it("1900 system: the cell is written and expected", async () => {
    const bytes = await dated(false);
    const { notices } = await extractXlsx(bytes, "en", PAGE_SIZED_LIMITS);
    expect(notices.filter((notice) => notice.kind === "number-format-unsupported")).toEqual([]);
    expect(await expectedCells(bytes)).toEqual(["S!A1"]);
  });
});
