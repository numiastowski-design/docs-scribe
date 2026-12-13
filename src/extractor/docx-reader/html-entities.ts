/** The named character references of HTML, and the decoding of one text with them: the whole WHATWG table
 *  (https://html.spec.whatwg.org/entities.json, taken on 13/12/2026), kept to the names that end in « ; », each mapped
 *  to its characters (`html-entities.json`; its size is held by `html-tokens.test.ts`).
 *  Decides: a named reference ends in « ; », its name is matched with its case; a numeric reference follows the HTML
 *  rules for its value (0x80-0x9F read as windows-1252, U+FFFD for 0, a surrogate or past U+10FFFF); an unknown name
 *  or a bare « & » stays as written.
 *  Not read, on purpose: the 106 legacy names HTML also accepts without « ; » (« &eacute » alone). Google's HTML export
 *  ends every reference with « ; »; a text that does not keeps its « &eacute » as written.
 *  NOT here: where a text or an attribute starts and ends (`html-tokens.ts`).
 *  Called by: `html-tokens.ts`. */

import table from "./html-entities.json";

export const HTML_ENTITIES: Readonly<Record<string, string>> = table;

/** What HTML reads in place of a numeric reference to 0x80-0x9F (the windows-1252 characters); the five codes windows-1252
 *  leaves unassigned keep their value. */
const WINDOWS_1252: Readonly<Record<number, number>> = {
  0x80: 0x20ac,
  0x82: 0x201a,
  0x83: 0x0192,
  0x84: 0x201e,
  0x85: 0x2026,
  0x86: 0x2020,
  0x87: 0x2021,
  0x88: 0x02c6,
  0x89: 0x2030,
  0x8a: 0x0160,
  0x8b: 0x2039,
  0x8c: 0x0152,
  0x8e: 0x017d,
  0x91: 0x2018,
  0x92: 0x2019,
  0x93: 0x201c,
  0x94: 0x201d,
  0x95: 0x2022,
  0x96: 0x2013,
  0x97: 0x2014,
  0x98: 0x02dc,
  0x99: 0x2122,
  0x9a: 0x0161,
  0x9b: 0x203a,
  0x9c: 0x0153,
  0x9e: 0x017e,
  0x9f: 0x0178,
};

const REPLACEMENT = 0xfffd;

const numericCharacter = (value: number): string => {
  if (value === 0 || value > 0x10ffff || (value >= 0xd800 && value <= 0xdfff)) return String.fromCodePoint(REPLACEMENT);
  return String.fromCodePoint(WINDOWS_1252[value] ?? value);
};

/** A reference: `&#` decimal `;`, `&#x` hexadecimal `;`, or `&` name `;` (the longest name of the table has 31 letters). */
const REFERENCE = /&(?:#(\d+)|#[xX]([0-9a-fA-F]+)|([A-Za-z][A-Za-z0-9]{0,40}));/gu;

/** One text with every HTML character reference decoded. */
export const decodeHtmlReferences = (text: string): string =>
  text.replace(REFERENCE, (whole, decimal?: string, hexadecimal?: string, name?: string) => {
    if (decimal !== undefined) return numericCharacter(Number.parseInt(decimal, 10));
    if (hexadecimal !== undefined) return numericCharacter(Number.parseInt(hexadecimal, 16));
    return (name !== undefined && Object.hasOwn(HTML_ENTITIES, name) ? HTML_ENTITIES[name] : undefined) ?? whole;
  });
