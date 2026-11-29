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
  it("10 levels of 900 declarations over 3 000 declaring elements: parsed in well under a second", () => {
    let inner = `${'<cp:a xmlns:z="v"/>'.repeat(3_000)}<cp:title>found</cp:title>`;
    for (let level = 9; level >= 0; level--) inner = `<cp:s${declarations(level)}>${inner}</cp:s>`;
    const xml = `<cp:props xmlns:cp="urn:example:cover">${inner}</cp:props>`;
    const started = performance.now();
    const root = parseXml(xml);
    const elapsed = performance.now() - started;
    expect(root && qualifiedNameOf(root)).toBe("cp:props");
    // Failure value: several seconds (the scope copied for each declaring element).
    expect(elapsed).toBeLessThan(1_000);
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
