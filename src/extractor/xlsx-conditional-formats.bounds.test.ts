/**
 * Review of 29/11/2026, defect 1: the WORK of conditional formatting is bounded per sheet — numeric cells × (ranges +
 * rules) — not only the rule and range counts, which one `conditionalFormatting` with 10 000 single-cell ranges and 999
 * rules passed (about 10⁷ checks per cell). Past the bound, no rule is evaluated: every numeric cell keeps its own
 * format and counts as unread.
 */
import { describe, expect, it } from "vitest";

import { parseXml } from "./ooxml/xml";
import { conditionalFormatsOf, MAX_CONDITIONAL_CHECKS } from "./xlsx-conditional-formats";

const MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

const sheetOf = (rangeCount: number, ruleCount: number) => {
  const sqref = Array.from({ length: rangeCount }, (_, i) => `A${i + 1}`).join(" ");
  const rules = Array.from(
    { length: ruleCount },
    (_, i) =>
      `<cfRule type="cellIs" priority="${i + 1}" operator="greaterThan"${i === 0 ? ' dxfId="0"' : ""}><formula>${i}</formula></cfRule>`,
  ).join("");
  const root = parseXml(
    `<worksheet xmlns="${MAIN}"><sheetData/><conditionalFormatting sqref="${sqref}">${rules}</conditionalFormatting></worksheet>`,
  );
  if (!root) throw new Error("fixture does not parse");
  return root;
};

describe("review 29/11, defect 1 — the conditional-formatting work is bounded per sheet", () => {
  it("10 000 single-cell ranges × 999 rules over 10 000 numbers: past the bound, nothing evaluated, all unread", () => {
    const formats = conditionalFormatsOf(sheetOf(10_000, 999), ["0.00"], 10_000);
    // Failure value: an evaluator over ~10¹¹ checks (no work bound).
    expect(formats).toEqual({ overBounds: true });
  });

  it("the same rules over 3 numbers stay within the bound: evaluated", () => {
    expect(3 * (10_000 + 999)).toBeLessThan(MAX_CONDITIONAL_CHECKS);
    const formats = conditionalFormatsOf(sheetOf(10_000, 999), ["0.00"], 3);
    expect(formats.outcomeOf?.(0, 0, 5)).toEqual({ formatCode: "0.00" });
  });
});

describe("counter-review 29/11, defect 2 — the blocks count in the work, and an empty sqref holds none", () => {
  const sheetWith = (blocks: string): ReturnType<typeof parseXml> =>
    parseXml(`<worksheet xmlns="${MAIN}"><sheetData/>${blocks}</worksheet>`);

  it("100 000 empty conditionalFormatting blocks and one real rule: one block per cell to test", () => {
    const xml = sheetWith(
      '<conditionalFormatting sqref=""/>'.repeat(100_000) +
        '<conditionalFormatting sqref="A1"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>0</formula></cfRule></conditionalFormatting>',
    );
    if (!xml) throw new Error("fixture does not parse");
    const formats = conditionalFormatsOf(xml, ["0.00"], 100_000);
    // Failure value: undefined (the cost per cell is not known, and 100 001 blocks were tested per cell).
    expect(formats.checksPerCell).toBe(3);
    expect(formats.outcomeOf?.(0, 0, 5)).toEqual({ formatCode: "0.00" });
  });

});
