/**
 * M1 (29/11/2026): the formatter says WHY it writes nothing — the code is outside what we write (`code`: the cell is
 * published empty and counted), or the code is ours but cannot show this value (`value`: today's raw value). Every code
 * we write keeps its text exactly: `writeNumberCell` answers `formatNumberCell`'s own text whenever there is one.
 */
import fc from "fast-check";
import { describe, expect, it } from "vitest";

import { formatNumberCell, writeNumberCell } from "./xlsx-number-format";

describe("M1 (29/11) — why a number cell is not written", () => {
  it("a code outside what we write: [DBNum1], a scaling comma before the decimal point", () => {
    // Failure value: writeNumberCell does not exist / answers « value ».
    expect(writeNumberCell(5, "[DBNum1]0", false)).toEqual({ unwritten: "code" });
    expect(writeNumberCell(1234567, "0,.00", false)).toEqual({ unwritten: "code" });
    expect(writeNumberCell(5, "#,##?", false)).toEqual({ unwritten: "code" });
    expect(writeNumberCell(5, "0.0E+0%", false)).toEqual({ unwritten: "code" });
    expect(writeNumberCell(0.5, "hh:mm:ss.0000", false)).toEqual({ unwritten: "code" });
  });

  it("a code we write that cannot show this value: « value », today's raw value", () => {
    expect(writeNumberCell(0, "mm-dd-yy", false)).toEqual({ unwritten: "value" });
    expect(writeNumberCell(-3, "h:mm", false)).toEqual({ unwritten: "value" });
    expect(writeNumberCell(3_000_000, "yyyy-mm-dd", false)).toEqual({ unwritten: "value" });
    expect(writeNumberCell(5, "[>10]0;[<0]0", false)).toEqual({ unwritten: "value" });
  });

  it("a code we write: its text, exactly", () => {
    expect(writeNumberCell(1234.5, "#,##0.00", false)).toEqual({ text: "1,234.50" });
    expect(writeNumberCell(1234.5, "#,##0.00", false, "fr")).toEqual({ text: "1 234,50" });
  });

  const CODES = [
    "General",
    "0",
    "0.00",
    "#,##0",
    "#,##0.00",
    "0%",
    "0.00%",
    "0.00E+00",
    "##0.0E+0",
    "# ?/?",
    "# ??/??",
    "mm-dd-yy",
    "d-mmm-yy",
    "h:mm AM/PM",
    "[h]:mm:ss",
    "mmss.0",
    "#,##0 ;(#,##0)",
    "#,##0.00;[Red](#,##0.00)",
    '0.0" km"',
    "#,##0,,",
    "#\\ ##0",
    "[$€-40C] #,##0.00",
    "[DBNum1]0",
    "0,.00",
    "#,##?",
    "0.0E+0%",
    "hh:mm:ss.0000",
    "@",
    ";;;",
  ];

  it("property: the outcome agrees with formatNumberCell, and a one-section code refused as « code » never writes", () => {
    fc.assert(
      fc.property(
        fc.constantFrom(...CODES),
        fc.oneof(fc.double({ noNaN: true, min: -1e12, max: 1e12 }), fc.integer({ min: -5000, max: 80000 })),
        fc.oneof(fc.double({ noNaN: true, min: -1e12, max: 1e12 }), fc.integer({ min: -5000, max: 80000 })),
        fc.boolean(),
        (code, value, other, isFrench) => {
          const language = isFrench ? "fr" : "en";
          const text = formatNumberCell(value, code, false, language);
          const outcome = writeNumberCell(value, code, false, language);
          if (text !== undefined) expect(outcome).toEqual({ text });
          else expect("unwritten" in outcome).toBe(true);
          if ("unwritten" in outcome && outcome.unwritten === "code" && !code.includes(";"))
            expect(formatNumberCell(other, code, false, language)).toBeUndefined();
        },
      ),
      { numRuns: 3000, seed: 29_11_2026 },
    );
  });
});
