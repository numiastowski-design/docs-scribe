/**
 * Third counter-review of 29/11/2026, defect 1: canonicalising a part never copies the namespace scope per element. A
 * part of 10 nested elements with 900 declarations each, above thousands of elements declaring one namespace, made
 * `parseXml` copy the 9 000-entry scope for each of them (603 KB took 63 s).
 */
import { describe, expect, it } from "vitest";

import { parseXml, qualifiedNameOf } from "./xml";

const declarations = (level: number): string =>
  Array.from({ length: 900 }, (_, i) => ` xmlns:p${level}x${i}="urn:${level}:${i}"`).join("");

describe("third counter-review 29/11, defect 1 — parseXml never copies the namespace scope per element", () => {
  it("10 levels of 900 declarations over 30 000 declaring elements cost about what the same tree with plain attributes costs", () => {
    // Same bytes and attributes on both sides: the baseline writes "xmlnsx" for "xmlns:" (a plain attribute), so the
    // ratio isolates the namespace scope.
    const tree = (declaring: boolean): string => {
      let inner = `${'<cp:a xmlns:z="v"/>'.repeat(30_000)}<cp:title>found</cp:title>`;
      for (let level = 9; level >= 0; level--) inner = `<cp:s${declarations(level)}>${inner}</cp:s>`;
      return `<cp:props xmlns:cp="urn:example:cover">${declaring ? inner : inner.replaceAll("xmlns:", "xmlnsx")}</cp:props>`;
    };
    // Each sample parses three times, so the plain baseline stays far above the clock's grain on a fast machine too.
    const timed = (xml: string): number => {
      const started = performance.now();
      for (let run = 0; run < 3; run++) parseXml(xml);
      return performance.now() - started;
    };
    const declaringXml = tree(true);
    const plainXml = tree(false);
    expect(qualifiedNameOf(parseXml(declaringXml) ?? {})).toBe("cp:props");
    expect(declaringXml.length).toBe(plainXml.length);
    const baseline = Math.min(timed(plainXml), timed(plainXml));
    expect(baseline).toBeGreaterThan(20);
    const ratio = Math.min(timed(declaringXml), timed(declaringXml)) / baseline;
    // Failure value: tens of times (the scope copied for each declaring element).
    expect(ratio).toBeLessThan(3);
  });

  it("the nearest declaration still wins, and a known namespace is still renamed", () => {
    const root = parseXml(
      '<a:root xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:x="urn:outer">' +
        '<x:k xmlns:x="http://schemas.openxmlformats.org/wordprocessingml/2006/main"/><x:k/></a:root>',
    );
    expect(JSON.stringify(root)).toContain('"w:k"');
    expect(JSON.stringify(root)).toContain('"x:k"');
  });
});

describe("fourth counter-review 29/11 — a prefix lookup costs one step, however deep the declarations", () => {
  /** A root of 65 declarations, 500 nested elements (each declaring one prefix when `declaring`), then 120 000 leaves. */
  const nested = (declaring: boolean): string => {
    const root = Array.from({ length: 65 }, (_, i) => ` xmlns:r${i}="urn:r${i}"`).join("");
    const open = Array.from({ length: 500 }, (_, i) => (declaring ? `<d xmlns:l${i}="u">` : "<d>")).join("");
    return `<root${root}>${open}${"<a/>".repeat(120_000)}${"</d>".repeat(500)}</root>`;
  };
  const timed = (xml: string): number => {
    const started = performance.now();
    parseXml(xml);
    return performance.now() - started;
  };

  it("500 declaring levels cost about what 500 plain levels cost (ratio, not a clock bound)", () => {
    const plainXml = nested(false);
    const declaringXml = nested(true);
    timed(plainXml); // warm-up
    const plain = Math.min(timed(plainXml), timed(plainXml));
    const declaring = Math.min(timed(declaringXml), timed(declaringXml));
    // Failure value: about 10× (each lookup walked up to 500 links).
    expect(declaring / plain).toBeLessThan(3);
  });

  it('the nearest declaration wins across deep nesting, xmlns="" undeclares the default, siblings stay isolated', () => {
    const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    const A = "http://schemas.openxmlformats.org/drawingml/2006/main";
    const deep = "<e>".repeat(200);
    const root = parseXml(
      `<x:root xmlns:x="${A}" xmlns="${W}">${deep}<x:k xmlns:x="${W}"><x:in/></x:k><x:k/><p xmlns=""/><p/>${"</e>".repeat(200)}</x:root>`,
    );
    const text = JSON.stringify(root);
    // The inner x: is WordprocessingML (w:), its sibling and the root keep DrawingML (a:).
    expect(text).toContain('"w:k"');
    expect(text).toContain('"w:in"');
    expect(text).toContain('"a:k"');
    expect(text).toContain('"a:root"');
    // xmlns="" leaves the first p in no namespace; its sibling is in the default (w:).
    expect(text).toContain('{"p":[],');
    expect(text).toContain('"w:p"');
  });
});
