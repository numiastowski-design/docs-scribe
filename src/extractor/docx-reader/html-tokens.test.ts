/** The tokens of an HTML text (`html-tokens.ts`): what the reading of Google's HTML export needs, and nothing more. Each
 *  case names the value the obvious wrong reading would give. */

import { describe, expect, it } from "vitest";

import { decodeHtmlReferences, HTML_ENTITIES } from "./html-entities";
import { htmlTokens } from "./html-tokens";

describe("htmlTokens", () => {
  it("gives text, start and end tags in order, the tag names in lower case", () => {
    expect([...htmlTokens("<P class=x>Hello <B>you</B></p>")]).toEqual([
      { kind: "start", tag: "p", attributes: new Map([["class", "x"]]) },
      { kind: "text", text: "Hello " },
      { kind: "start", tag: "b", attributes: new Map() },
      { kind: "text", text: "you" },
      { kind: "end", tag: "b" },
      { kind: "end", tag: "p" },
    ]);
  });

  it("reads attributes quoted either way or bare, their references decoded, and a self-closing tag", () => {
    // Failure value: a reader that splits on spaces cuts « width: 560.00px; height: 94.00px » in two.
    expect([
      ...htmlTokens(`<img src="images/image1.png" alt='a &amp; b' style="width: 560.00px; height: 94.00px" hidden/>`),
    ]).toEqual([
      {
        kind: "start",
        tag: "img",
        attributes: new Map([
          ["src", "images/image1.png"],
          ["alt", "a & b"],
          ["style", "width: 560.00px; height: 94.00px"],
          ["hidden", ""],
        ]),
      },
    ]);
  });

  it("decodes the references of a text", () => {
    // Failure value: the text as written, « caf&eacute;&nbsp;&#8217; ».
    expect([...htmlTokens("caf&eacute;&nbsp;&#8217;")]).toEqual([{ kind: "text", text: "café ’" }]);
  });

  it("skips comments and the doctype, and gives no tag for what a style or a script holds", () => {
    // Failure value: « <p> » inside the style read as a paragraph, the comment's text read as text.
    expect([
      ...htmlTokens('<!DOCTYPE html><!-- <p>no</p> --><style>p > a { x: "<p>" }</style><script>if (a<b) {}</script>ok'),
    ]).toEqual([
      { kind: "start", tag: "style", attributes: new Map() },
      { kind: "end", tag: "style" },
      { kind: "start", tag: "script", attributes: new Map() },
      { kind: "end", tag: "script" },
      { kind: "text", text: "ok" },
    ]);
  });

  it("keeps a lone « < » that opens no tag as text", () => {
    expect([...htmlTokens("a < b")]).toEqual([{ kind: "text", text: "a < b" }]);
  });
});

describe("decodeHtmlReferences", () => {
  it("holds the whole WHATWG table and reads numeric references as HTML does", () => {
    expect(Object.keys(HTML_ENTITIES)).toHaveLength(2125);
    // Failure value: String.fromCodePoint gives U+0080, and a case-blind lookup gives « É » twice.
    expect(decodeHtmlReferences("&#x80;&Eacute;&eacute;&#0;&nothing;")).toBe("€Éé�&nothing;");
  });
});
