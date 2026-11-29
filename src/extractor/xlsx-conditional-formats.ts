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
 *  Limit: the conservation reading (`pipeline/source-reading-xlsx.ts`) does not read conditional formats: a rule
 *  hiding a number (`;;;`) would be reported there as a missing cell, visible, never silent.
 *  NOT here: writing the number (`xlsx-number-format.ts`), the cell's own format (`xlsx-cells.ts`).
 *  Called by: `xlsx-cells.ts`. */

import { isXsdTrue } from "../lib/ooxml-bool";
import { attributeOf, findChild, findChildren, textContentOf, type XNode } from "./ooxml/xml";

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
  readonly ranges: readonly Range[];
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
 *  format, today's behaviour. */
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

/** The rules of a sheet, in evaluation order; empty past the bounds. */
const rulesOf = (sheetXml: XNode, dxfCodes: readonly (string | undefined)[]): Rule[] => {
  const rules: Rule[] = [];
  let rangeCount = 0;
  for (const formatting of findChildren(sheetXml, "conditionalFormatting")) {
    const ranges = rangesOf(attributeOf(formatting, "sqref") ?? "");
    rangeCount += ranges.length;
    for (const cfRule of findChildren(formatting, "cfRule")) {
      if (rules.length >= MAX_CONDITIONAL_RULES || rangeCount > MAX_CONDITIONAL_RANGES) return [];
      const priority = Number(attributeOf(cfRule, "priority"));
      const dxfId = attributeOf(cfRule, "dxfId");
      const hasPriority = Number.isInteger(priority) && priority >= 1;
      rules.push({
        ranges,
        priority: hasPriority ? priority : Number.MAX_SAFE_INTEGER,
        order: rules.length,
        stopIfTrue: isXsdTrue(attributeOf(cfRule, "stopIfTrue")),
        formatCode: dxfId !== undefined && /^\d+$/.test(dxfId) ? dxfCodes[Number(dxfId)] : undefined,
        test: hasPriority ? cellIsTest(cfRule) : undefined,
      });
    }
  }
  return rules.sort((a, b) => a.priority - b.priority || a.order - b.order);
};

const covers = (rule: Rule, row: number, col: number): boolean =>
  rule.ranges.some((r) => row >= r.startRow && row <= r.endRow && col >= r.startCol && col <= r.endCol);

/** What conditional formatting does to a numeric cell's format: `formatCode` replaces the cell's own; `abstained`: a
 *  rule this reader did not evaluate could have changed it (the cell keeps its own format, counted as
 *  `conditional-format-unread`). Neither: no rule changes it. */
export interface ConditionalOutcome {
  readonly formatCode?: string;
  readonly abstained?: true;
}

const NO_CHANGE: ConditionalOutcome = {};
const ABSTAINED: ConditionalOutcome = { abstained: true };

/** The outcome of conditional formatting for a numeric cell of the sheet (`ConditionalOutcome`); `undefined` itself
 *  when the sheet has no rule that could change a number format. */
export const conditionalNumberFormatOf = (
  sheetXml: XNode,
  dxfCodes: readonly (string | undefined)[],
): ((row: number, col: number, value: number) => ConditionalOutcome) | undefined => {
  const rules = rulesOf(sheetXml, dxfCodes);
  if (!rules.some((rule) => rule.formatCode !== undefined)) return undefined;
  return (row, col, value) => {
    const covering = rules.filter((rule) => covers(rule, row, col));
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
  };
};
