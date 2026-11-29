/**
 * M3 (29/11/2026): a conditional format that changes a cell's NUMBER FORMAT changes its text. A `cfRule type="cellIs"`
 * with constant operands is evaluated (ECMA-376 Part 1 §18.3.1.10 cfRule, §18.3.1.18 conditionalFormatting, §18.18.15
 * ST_ConditionalFormattingOperator, §18.8.14 dxf); any rule we cannot evaluate that could change the format leaves the
 * cell's own format. Crafted workbooks: the rule is under test.
 */
import JSZip from "jszip";
import { describe, expect, it } from "vitest";

import { extractXlsx } from "./xlsx";
import { readXlsxConservationSource } from "../pipeline/source-reading-xlsx";
import { isDeclaredFormatSource } from "../pipeline/conservation-source";
import { PAGE_SIZED_LIMITS } from "./page-caps.test.support";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

/** dxf 0: `0.00" big"`; dxf 1: `0" small"`; dxf 2: a fill colour only; dxf 3: `;;;` (hides). Every cell uses cellXfs 0 (`0.0`). */
const STYLES =
  `${DECL}<styleSheet xmlns="${MAIN}"><numFmts count="1"><numFmt numFmtId="164" formatCode="0.0"/></numFmts>` +
  '<cellXfs count="1"><xf numFmtId="164"/></cellXfs><dxfs count="4">' +
  '<dxf><numFmt numFmtId="200" formatCode="0.00&quot; big&quot;"/></dxf>' +
  '<dxf><numFmt numFmtId="201" formatCode="0&quot; small&quot;"/></dxf>' +
  '<dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill></dxf>' +
  '<dxf><numFmt numFmtId="202" formatCode=";;;"/></dxf></dxfs></styleSheet>';

/** One sheet, A1..An holding `values`, with the conditional formatting `cf` (worksheet children after sheetData). */
const workbook = async (values: readonly number[], cf: string): Promise<Uint8Array> => {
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
  zip.file("xl/styles.xml", STYLES);
  const rows = values.map((v, i) => `<row r="${i + 1}"><c r="A${i + 1}" s="0"><v>${v}</v></c></row>`).join("");
  zip.file(
    "xl/worksheets/sheet1.xml",
    `${DECL}<worksheet xmlns="${MAIN}"><sheetData>${rows}</sheetData>${cf}</worksheet>`,
  );
  return new Uint8Array(await zip.generateAsync({ type: "uint8array" }));
};

/** The published texts of column A, top to bottom. */
const texts = async (values: readonly number[], cf: string): Promise<string[]> => {
  const { doc } = await extractXlsx(await workbook(values, cf), "en", PAGE_SIZED_LIMITS);
  const found: string[] = [];
  const walk = (node: unknown): void => {
    if (Array.isArray(node)) node.forEach(walk);
    else if (node !== null && typeof node === "object") {
      const record = node as Record<string, unknown>;
      if (typeof record["text"] === "string") found.push(record["text"]);
      Object.values(record).forEach(walk);
    }
  };
  walk(doc.blocks);
  return found.filter((t) => t !== "S");
};

const rule = (attributes: string, formulas: readonly string[] = []): string =>
  `<cfRule ${attributes}>${formulas.map((f) => `<formula>${f}</formula>`).join("")}</cfRule>`;
const block = (sqref: string, ...rules: string[]): string =>
  `<conditionalFormatting sqref="${sqref}">${rules.join("")}</conditionalFormatting>`;

describe("M3 (29/11) — a cellIs conditional format with a number format changes the cell's text", () => {
  it("greaterThan a constant: the matching cells take the rule's number format, the others keep their own", async () => {
    const cf = block("A1:A3", rule('type="cellIs" dxfId="0" priority="1" operator="greaterThan"', ["10"]));
    // Failure value: ["5.0", "10.0", "12.5"] (conditional formats never read).
    expect(await texts([5, 10, 12.5], cf)).toEqual(["5.0", "10.0", "12.50 big"]);
  });

  it("every operator, constants only", async () => {
    const cases: [string, string[], number, boolean][] = [
      ["lessThan", ["3"], 2, true],
      ["lessThanOrEqual", ["3"], 3, true],
      ["equal", ["3"], 3, true],
      ["notEqual", ["3"], 3, false],
      ["greaterThanOrEqual", ["3"], 3, true],
      ["greaterThan", ["3"], 3, false],
      ["between", ["1", "3"], 3, true],
      ["notBetween", ["1", "3"], 4, true],
    ];
    for (const [operator, formulas, value, matches] of cases) {
      const cf = block("A1", rule(`type="cellIs" dxfId="1" priority="1" operator="${operator}"`, formulas));
      expect(await texts([value], cf), operator).toEqual([matches ? `${value} small` : value.toFixed(1)]);
    }
  });

  it("by priority: the higher-priority true rule's format wins; stopIfTrue stops the rules below", async () => {
    const both = block(
      "A1",
      rule('type="cellIs" dxfId="1" priority="2" operator="greaterThan"', ["0"]),
      rule('type="cellIs" dxfId="0" priority="1" operator="greaterThan"', ["0"]),
    );
    expect(await texts([7], both)).toEqual(["7.00 big"]);
    const stopped = block(
      "A1",
      rule('type="cellIs" dxfId="2" priority="1" stopIfTrue="1" operator="greaterThan"', ["0"]),
      rule('type="cellIs" dxfId="0" priority="2" operator="greaterThan"', ["0"]),
    );
    expect(await texts([7], stopped)).toEqual(["7.0"]);
  });

  it("not evaluated: a formula operand, an expression rule above, or a colour-only stop of unknown truth keeps the cell's own format", async () => {
    const formulaOperand = block("A1", rule('type="cellIs" dxfId="0" priority="1" operator="greaterThan"', ["$B$1"]));
    expect(await texts([7], formulaOperand)).toEqual(["7.0"]);
    const expressionAbove = block(
      "A1",
      rule('type="expression" dxfId="1" priority="1"', ["MOD(A1,2)=1"]),
      rule('type="cellIs" dxfId="0" priority="2" operator="greaterThan"', ["0"]),
    );
    expect(await texts([7], expressionAbove)).toEqual(["7.0"]);
    const unknownStop = block(
      "A1",
      rule('type="top10" dxfId="2" priority="1" stopIfTrue="1" rank="1"'),
      rule('type="cellIs" dxfId="0" priority="2" operator="greaterThan"', ["0"]),
    );
    expect(await texts([7], unknownStop)).toEqual(["7.0"]);
  });

  it("a colour-only rule of any type, without stopIfTrue, changes no text and blocks nothing", async () => {
    const cf = block(
      "A1",
      rule('type="dataBar" priority="1"'),
      rule('type="cellIs" dxfId="0" priority="2" operator="greaterThan"', ["0"]),
    );
    expect(await texts([7], cf)).toEqual(["7.00 big"]);
  });
});

describe("M3 (29/11) — the cells whose format a rule we did not evaluate could change are counted", () => {
  const noticesOf = async (values: readonly number[], cf: string) =>
    (await extractXlsx(await workbook(values, cf), "en", PAGE_SIZED_LIMITS)).notices.filter(
      (notice) => notice.kind === "conditional-format-unread",
    );

  it("an expression rule with a number format over two numeric cells: one notice, count 2", async () => {
    const cf = block("A1:A2", rule('type="expression" dxfId="0" priority="1"', ["A1>0"]));
    // Failure value: [] (the abstention is silent).
    expect(await noticesOf([1, 2], cf)).toEqual([{ kind: "conditional-format-unread", sheet: "S", count: 2 }]);
  });

  it("an unevaluated stopIfTrue rule with no number format below it changes nothing: no notice", async () => {
    const cf = block("A1", rule('type="top10" dxfId="2" priority="1" stopIfTrue="1" rank="1"'));
    expect(await noticesOf([7], cf)).toEqual([]);
  });

  it("an evaluated rule and a colour-only rule: no notice", async () => {
    const cf = block(
      "A1",
      rule('type="dataBar" priority="1"'),
      rule('type="cellIs" dxfId="0" priority="2" operator="greaterThan"', ["0"]),
    );
    expect(await noticesOf([7], cf)).toEqual([]);
  });
});

describe("review 29/11, nit (b) — an Excel 2010 conditional format (x14, in extLst) is never evaluated: counted", () => {
  it("an x14 rule whose own dxf carries a number format: the cell keeps its format, one notice", async () => {
    const x14 =
      '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">' +
      '<x14:conditionalFormattings><x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">' +
      '<x14:cfRule type="expression" priority="1" id="{00000000-0000-0000-0000-000000000001}"><xm:f>A1&gt;0</xm:f>' +
      '<x14:dxf><numFmt numFmtId="300" formatCode="0.000"/></x14:dxf></x14:cfRule><xm:sqref>A1</xm:sqref>' +
      "</x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>";
    const { doc, notices } = await extractXlsx(await workbook([7], x14), "en", PAGE_SIZED_LIMITS);
    expect(JSON.stringify(doc)).toContain('"7.0"');
    // Failure value: no notice (extLst is never read).
    expect(notices.filter((n) => n.kind === "conditional-format-unread")).toEqual([
      { kind: "conditional-format-unread", sheet: "S", count: 1 },
    ]);
  });
});

describe("review 29/11, nit (c) — the word-loss reading applies the same conditional-format decision as the page", () => {
  it("a rule that hides the number (;;;): the page shows nothing, the reading expects nothing", async () => {
    const cf = block("A1", rule('type="cellIs" dxfId="3" priority="1" operator="greaterThan"', ["0"]));
    const bytes = await workbook([5, -1], cf);
    expect(await texts([5, -1], cf)).toEqual(["-1.0"]);
    const source = await readXlsxConservationSource(bytes, PAGE_SIZED_LIMITS);
    if (!isDeclaredFormatSource(source)) throw new Error("expected a declared-format source");
    // Failure value: [ "S!A1", "S!A2" ] (the reading never applied conditional formats).
    expect((source.numericCells ?? []).map((cell) => cell.ref)).toEqual(["S!A2"]);
  });
});

describe("counter-review 29/11, test gap — past the conditional-format bounds, the page counts every numeric cell as unread", () => {
  it("1 001 rules (past MAX_CONDITIONAL_RULES) with a number format over two numbers: they keep their format, count 2", async () => {
    const rules = Array.from({ length: 1_001 }, (_, i) =>
      rule(`type="cellIs" dxfId="0" priority="${i + 1}" operator="greaterThan"`, ["0"]),
    );
    const { doc, notices } = await extractXlsx(
      await workbook([1, 2], block("A1:A2", ...rules)),
      "en",
      PAGE_SIZED_LIMITS,
    );
    expect(JSON.stringify(doc)).toContain('"1.0"');
    expect(notices.filter((n) => n.kind === "conditional-format-unread")).toEqual([
      { kind: "conditional-format-unread", sheet: "S", count: 2 },
    ]);
  });
});

describe("counter-review 29/11, nit — the page and the reading count the same numeric cells for the bound", () => {
  it('a sheet repeating r="A1" right at the bound: both sides evaluate, the hidden A1 is expected nowhere', async () => {
    // 1 block + 9 998 ranges + 1 rule = 10 000 checks per cell: 1 000 distinct numbers sit exactly at the bound.
    const others = Array.from({ length: 9_997 }, (_, i) => `Z${i + 1}`).join(" ");
    const cf = `<conditionalFormatting sqref="A1 ${others}">${rule('type="cellIs" dxfId="3" priority="1" operator="greaterThan"', ["0"])}</conditionalFormatting>`;
    const zip = await JSZip.loadAsync(
      await workbook(
        Array.from({ length: 1_000 }, (_, i) => i + 1),
        cf,
      ),
    );
    const sheet = (await zip.file("xl/worksheets/sheet1.xml")?.async("string")) ?? "";
    // A second <c r="A1"> in a row of its own: one more raw cell, the same reference.
    zip.file(
      "xl/worksheets/sheet1.xml",
      sheet.replace("</sheetData>", '<row r="1001"><c r="A1" s="0"><v>1</v></c></row></sheetData>'),
    );
    const bytes = await zip.generateAsync({ type: "uint8array" });
    // No page caps: the sheet holds 1 000 rows.
    const source = await readXlsxConservationSource(bytes);
    if (!isDeclaredFormatSource(source)) throw new Error("expected a declared-format source");
    // Failure value: S!A1 expected (the reading counted 1 001 raw cells, passed the bound and evaluated nothing).
    expect((source.numericCells ?? []).map((cell) => cell.ref)).not.toContain("S!A1");
  });
});
