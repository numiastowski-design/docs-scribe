/** The number format a CONDITIONAL FORMAT gives a numeric cell (M3, 29/11/2026): a conditional format whose
 *  differential format (`dxf`, ECMA-376 Part 1 §18.8.14) carries a `numFmt` changes the cell's TEXT, not only its look.
 *  Decides: which rules are evaluated — `cfRule type="cellIs"` (§18.3.1.10) with the operators of §18.18.15
 *  ST_ConditionalFormattingOperator `lessThan`, `lessThanOrEqual`, `equal`, `notEqual`, `greaterThanOrEqual`,
 *  `greaterThan`, `between`, `notBetween`, and CONSTANT numeric operands (`formula`, §18.3.1.43) only — and their order:
 *  by `priority`, lowest first, the first true rule's number format winning over the rules below it, `stopIfTrue`
 *  ending the walk (§18.3.1.10 `priority`, `stopIfTrue`; the rules of one `conditionalFormatting`, §18.3.1.18, apply to
 *  its `sqref`).
 *  Abstains — the cell keeps its own format — when a rule it cannot evaluate (any other type, a formula operand, a
 *  missing priority, `between` with its bounds reversed) stands before the answer and could change the format (it
 *  carries a `numFmt`) or end the walk (`stopIfTrue`). A rule that changes only colours, fonts or borders changes no
 *  text and is passed over. An abstention is counted per cell (`xlsx.ts`: `conditional-format-unread`). Limit: text cells are not judged (a `numFmt` only writes numbers here).
 *  The word-loss reading (`pipeline/source-reading-xlsx.ts`) asks the same decision (review 29/11/2026).
 *  NOT here: writing the number (`xlsx-number-format.ts`), the cell's own format (`xlsx-cells.ts`).
 *  Called by: `xlsx-cells.ts`, `pipeline/source-reading-xlsx.ts`. */

import { isXsdTrue } from "../lib/ooxml-bool";
import { serialOfIsoDate } from "./xlsx-number-format";
import {
  attributeOf,
  childNodesOf,
  findChild,
  findChildren,
  qualifiedNameOf,
  textContentOf,
  type XNode,
} from "./ooxml/xml";

/** A cell range, zero-based and inclusive. */
interface Range {
  readonly startRow: number;
  readonly startCol: number;
  readonly endRow: number;
  readonly endCol: number;
}

type Operator =
  | "lessThan"
  | "lessThanOrEqual"
  | "equal"
  | "notEqual"
  | "greaterThanOrEqual"
  | "greaterThan"
  | "between"
  | "notBetween";

const OPERATORS: ReadonlySet<string> = new Set<Operator>([
  "lessThan",
  "lessThanOrEqual",
  "equal",
  "notEqual",
  "greaterThanOrEqual",
  "greaterThan",
  "between",
  "notBetween",
]);

interface Rule {
  /** Its `conditionalFormatting`, index into `ParsedRules.blocks`. */
  readonly block: number;
  readonly priority: number;
  /** Document order, the tie-break of equal priorities. */
  readonly order: number;
  readonly stopIfTrue: boolean;
  /** The `numFmt` code of its dxf; undefined when the dxf changes no number format. */
  readonly formatCode: string | undefined;
  /** The test, when this reader can evaluate it; undefined otherwise. */
  readonly test: ((value: number) => boolean) | undefined;
}

/** The conditional-formatting rules one sheet may declare before none is read (starting value to calibrate, 29/11/2026:
 *  no real workbook measured yet; a hostile file could multiply rules × ranges × cells). Past it every cell keeps its own
 *  format and counts as unread (when a rule carries a number format). */
export const MAX_CONDITIONAL_RULES = 1_000;
/** The ranges all `sqref`s of one sheet may name, same reason and same fallback. */
export const MAX_CONDITIONAL_RANGES = 10_000;

/** The number format code of each `dxf` (§18.8.14), indexed like `dxfs`: its `numFmt formatCode` (§18.8.30), or
 *  undefined when it changes no number format. */
export const dxfFormatCodesOf = (styles: XNode): (string | undefined)[] =>
  findChildren(styles, "dxfs").flatMap((dxfs) =>
    findChildren(dxfs, "dxf").map((dxf) => {
      const numFmt = findChild(dxf, "numFmt");
      return numFmt ? attributeOf(numFmt, "formatCode") : undefined;
    }),
  );

const CELL = /^\$?([A-Za-z]{1,3})\$?(\d{1,7})$/;

const cellOf = (text: string): { row: number; col: number } | undefined => {
  const match = CELL.exec(text);
  if (!match) return undefined;
  let col = 0;
  for (const letter of match[1]!.toUpperCase()) col = col * 26 + (letter.charCodeAt(0) - 64);
  const row = Number(match[2]);
  return row >= 1 ? { row: row - 1, col: col - 1 } : undefined;
};

/** The ranges of an `sqref` (§18.18.76: space-separated references); unreadable references are skipped. */
const rangesOf = (sqref: string): Range[] =>
  sqref
    .split(" ")
    .filter((part) => part.length > 0)
    .flatMap((part) => {
      const [firstText, secondText = firstText] = part.split(":");
      const first = cellOf(firstText ?? "");
      const second = cellOf(secondText ?? "");
      return first && second
        ? [
            {
              startRow: Math.min(first.row, second.row),
              startCol: Math.min(first.col, second.col),
              endRow: Math.max(first.row, second.row),
              endCol: Math.max(first.col, second.col),
            },
          ]
        : [];
    });

/** A constant numeric operand; a formula, a reference or anything else is not one. */
const constantOf = (formula: XNode | undefined): number | undefined => {
  const text = formula ? textContentOf(formula).trim() : "";
  if (text.length === 0 || text.length > 64 || !/^[-+]?(\d+\.?\d*|\.\d+)([eE][-+]?\d+)?$/.test(text)) return undefined;
  const value = Number(text);
  return Number.isFinite(value) ? value : undefined;
};

/** The test of a `cellIs` rule with constant operands; undefined when it is not one this reader evaluates. */
const cellIsTest = (cfRule: XNode): ((value: number) => boolean) | undefined => {
  const operator = attributeOf(cfRule, "operator");
  if (attributeOf(cfRule, "type") !== "cellIs" || operator === undefined || !OPERATORS.has(operator)) return undefined;
  const [first, second] = findChildren(cfRule, "formula").map(constantOf);
  if (first === undefined) return undefined;
  switch (operator as Operator) {
    case "lessThan":
      return (v) => v < first;
    case "lessThanOrEqual":
      return (v) => v <= first;
    case "equal":
      return (v) => v === first;
    case "notEqual":
      return (v) => v !== first;
    case "greaterThanOrEqual":
      return (v) => v >= first;
    case "greaterThan":
      return (v) => v > first;
    // Reversed bounds: how Excel orders them is not settled by the standard — not evaluated (limit).
    case "between":
      return second === undefined || second < first ? undefined : (v) => v >= first && v <= second;
    case "notBetween":
      return second === undefined || second < first ? undefined : (v) => v < first || v > second;
  }
};

/** The rules of a sheet, in evaluation order, each pointing at the ranges of its `conditionalFormatting` (`blocks`,
 *  shared by its rules: a range is tested once per cell, not once per rule). */
interface ParsedRules {
  readonly blocks: readonly (readonly Range[])[];
  readonly rules: readonly Rule[];
  readonly rangeCount: number;
  /** A bound on the rule or range COUNTS was passed: nothing past it was kept. */
  readonly overCounts: boolean;
  /** A rule carries a number format (kept or not). */
  readonly hasFormatRule: boolean;
}

/** The local name of a tag, whatever its prefix (the Excel 2010 namespaces are not ones the canonical tree renames). */
const localNameOf = (node: XNode): string => {
  const tag = qualifiedNameOf(node) ?? "";
  return tag.slice(tag.indexOf(":") + 1);
};
const childrenNamed = (node: XNode, localName: string): XNode[] =>
  childNodesOf(node).filter((kid) => localNameOf(kid) === localName);

/** One `conditionalFormatting` as this reader holds it: its ranges and, per rule, the number format it may set and
 *  whether this reader may evaluate it. */
interface Formatting {
  readonly ranges: readonly Range[];
  readonly rules: readonly {
    readonly node: XNode;
    readonly formatCode: string | undefined;
    readonly evaluable: boolean;
  }[];
}

/** The sheet's `conditionalFormatting` blocks (§18.3.1.18), then the Excel 2010 ones its `extLst` carries
 *  ([MS-XLSX] 2.6.2 CT_ConditionalFormatting, 2.6.27 CT_CfRule: `xm:sqref`, a rule's own `x14:dxf`). The latter are
 *  never evaluated: a number format they carry makes the cell unread (review 29/11/2026). */
const formattingsOf = (sheetXml: XNode, dxfCodes: readonly (string | undefined)[]): Formatting[] => {
  const main = findChildren(sheetXml, "conditionalFormatting").map((formatting) => ({
    ranges: rangesOf(attributeOf(formatting, "sqref") ?? ""),
    rules: findChildren(formatting, "cfRule").map((node) => {
      const dxfId = attributeOf(node, "dxfId");
      const formatCode = dxfId !== undefined && /^\d+$/.test(dxfId) ? dxfCodes[Number(dxfId)] : undefined;
      return { node, formatCode, evaluable: true };
    }),
  }));
  const extended = findChildren(sheetXml, "extLst")
    .flatMap((extLst) => findChildren(extLst, "ext"))
    .flatMap((ext) => childrenNamed(ext, "conditionalFormattings"))
    .flatMap((group) => childrenNamed(group, "conditionalFormatting"))
    .map((formatting) => ({
      ranges: childrenNamed(formatting, "sqref").flatMap((sqref) => rangesOf(textContentOf(sqref))),
      rules: childrenNamed(formatting, "cfRule").map((node) => {
        const numFmt = childrenNamed(node, "dxf").flatMap((dxf) => childrenNamed(dxf, "numFmt"))[0];
        return { node, formatCode: numFmt ? attributeOf(numFmt, "formatCode") : undefined, evaluable: false };
      }),
    }));
  return [...main, ...extended];
};

const rulesOf = (sheetXml: XNode, dxfCodes: readonly (string | undefined)[]): ParsedRules => {
  const blocks: (readonly Range[])[] = [];
  const rules: Rule[] = [];
  let rangeCount = 0;
  let overCounts = false;
  let hasFormatRule = false;
  for (const { ranges, rules: formattingRules } of formattingsOf(sheetXml, dxfCodes)) {
    // A block with no readable range applies to no cell: not kept, not tested (counter-review 29/11/2026).
    if (ranges.length === 0) continue;
    rangeCount += ranges.length;
    const block = blocks.length;
    blocks.push(ranges);
    for (const { node: cfRule, formatCode, evaluable } of formattingRules) {
      if (formatCode !== undefined) hasFormatRule = true;
      if (rules.length >= MAX_CONDITIONAL_RULES || rangeCount > MAX_CONDITIONAL_RANGES) overCounts = true;
      if (overCounts) continue;
      const priority = Number(attributeOf(cfRule, "priority"));
      const hasPriority = Number.isInteger(priority) && priority >= 1;
      rules.push({
        block,
        priority: hasPriority ? priority : Number.MAX_SAFE_INTEGER,
        order: rules.length,
        stopIfTrue: isXsdTrue(attributeOf(cfRule, "stopIfTrue")),
        formatCode,
        test: hasPriority && evaluable ? cellIsTest(cfRule) : undefined,
      });
    }
  }
  rules.sort((a, b) => a.priority - b.priority || a.order - b.order);
  return { blocks, rules, rangeCount, overCounts, hasFormatRule };
};

const inRanges = (ranges: readonly Range[], row: number, col: number): boolean =>
  ranges.some((r) => row >= r.startRow && row <= r.endRow && col >= r.startCol && col <= r.endCol);

/** What conditional formatting does to a numeric cell's format: `formatCode` replaces the cell's own; `abstained`: a
 *  rule this reader did not evaluate could have changed it (the cell keeps its own format, counted as
 *  `conditional-format-unread`). Neither: no rule changes it. */
export interface ConditionalOutcome {
  readonly formatCode?: string;
  readonly abstained?: true;
}

const NO_CHANGE: ConditionalOutcome = {};
const ABSTAINED: ConditionalOutcome = { abstained: true };

/** The checks one sheet's conditional formatting may cost: numeric cells × (blocks + ranges + rules), each cell
 *  visiting every block, testing every range once and walking the rules once (starting value to calibrate, 29/11/2026: a real sheet of 100 000 numbers under
 *  50 ranges and rules costs 5 000 000; the review's hostile sheet, 10 000 numbers × 10 999, costs 110 000 000). Past it
 *  no rule is evaluated: every numeric cell keeps its own format and counts as unread. */
export const MAX_CONDITIONAL_CHECKS = 10_000_000;

/** A sheet's conditional formatting for its numeric cells: `outcomeOf` answers each cell's outcome
 *  (`ConditionalOutcome`); `overBounds`: a rule with a number format exists but the rules were not evaluated (a count or
 *  work bound passed) — every numeric cell keeps its own format and counts as unread. Neither: no rule could change a
 *  number format. */
export interface ConditionalFormats {
  readonly outcomeOf?: (row: number, col: number, value: number) => ConditionalOutcome;
  /** What `outcomeOf` tests per cell: the blocks, their ranges and the rules. */
  readonly checksPerCell?: number;
  readonly overBounds?: true;
}

const NOT_NUMERIC_TYPES: ReadonlySet<string> = new Set(["s", "inlineStr", "str", "b", "e"]);

/** The numeric cells of a sheet, the count the work bound multiplies (counter-review 29/11/2026): one per distinct
 *  reference, the last `<c>` of a reference deciding (a cell's `r`, else the next column of its row; a row's `r`, else
 *  the next row: §18.3.1.73, §18.3.1.4), numeric when its `<v>` is a finite number (`t` absent, `n` or another type
 *  read as a number) or a `t="d"` date (`serialOfIsoDate`). The page and the word-loss reading both count with this
 *  function, so a sheet near the bound decides the same on both sides. */
export const numericCellCountOf = (sheetXml: XNode, date1904: boolean): number => {
  const numeric = new Map<string, boolean>();
  let rowIndex = -1;
  for (const sheetData of findChildren(sheetXml, "sheetData")) {
    for (const row of findChildren(sheetData, "row")) {
      const declaredRow = Number(attributeOf(row, "r"));
      rowIndex = Number.isInteger(declaredRow) && declaredRow >= 1 ? declaredRow - 1 : rowIndex + 1;
      let colIndex = -1;
      for (const cell of findChildren(row, "c")) {
        const at = cellOf(attributeOf(cell, "r") ?? "");
        const cellRow = at?.row ?? rowIndex;
        colIndex = at?.col ?? colIndex + 1;
        const v = findChild(cell, "v");
        const raw = v === undefined ? "" : textContentOf(v);
        if (raw.trim().length === 0) continue;
        const type = attributeOf(cell, "t") ?? "n";
        const isNumeric =
          !NOT_NUMERIC_TYPES.has(type) &&
          (type === "d" ? serialOfIsoDate(raw, date1904) !== undefined : Number.isFinite(Number(raw)));
        numeric.set(`${cellRow}:${colIndex}`, isNumeric);
      }
    }
  }
  let count = 0;
  for (const isNumeric of numeric.values()) if (isNumeric) count++;
  return count;
};

/** The conditional formatting of a sheet holding `numericCellCount` numeric cells (`ConditionalFormats`). */
export const conditionalFormatsOf = (
  sheetXml: XNode,
  dxfCodes: readonly (string | undefined)[],
  numericCellCount: number,
): ConditionalFormats => {
  const { blocks, rules, rangeCount, overCounts, hasFormatRule } = rulesOf(sheetXml, dxfCodes);
  if (!hasFormatRule) return {};
  const checksPerCell = blocks.length + rangeCount + rules.length;
  if (overCounts || numericCellCount * checksPerCell > MAX_CONDITIONAL_CHECKS) return { overBounds: true };
  return {
    checksPerCell,
    outcomeOf: (row, col, value) => {
      const covered = blocks.map((ranges) => inRanges(ranges, row, col));
      const covering = rules.filter((rule) => covered[rule.block]);
      for (const [index, rule] of covering.entries()) {
        if (rule.test === undefined) {
          // Unknown truth: it could set the format, or end the walk before a rule below that sets one — abstain;
          // otherwise it changes no text.
          if (rule.formatCode !== undefined) return ABSTAINED;
          if (rule.stopIfTrue && covering.slice(index + 1).some((below) => below.formatCode !== undefined))
            return ABSTAINED;
          continue;
        }
        if (!rule.test(value)) continue;
        if (rule.formatCode !== undefined) return { formatCode: rule.formatCode };
        if (rule.stopIfTrue) return NO_CHANGE;
      }
      return NO_CHANGE;
    },
  };
};
