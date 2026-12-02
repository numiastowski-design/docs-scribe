import { readFileSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";

import { decode as decodeJpegJs, encode as encodeJpegJs } from "jpeg-js";
import { convertJpegToRgba, decodeJpeg, JpegDataError, JpegNotHandledError } from "jpeg-skryba";
import { describe, expect, it } from "vitest";

import { decodeJpegRgba } from "./decode";
import { fixtureJpegs, rgbaDistance } from "./jpeg-fixtures.test.support";

/** The decoding and the colours of grey, YCbCr and RGB pictures are jpeg-skryba's (libjpeg-turbo's rendering: accurate
 *  integer inverse DCT, fancy upsampling, fixed-point colour conversion); what this file holds is the CMYK to RGB rule
 *  kept here, the guards handed through, and the decoder's refusals reaching the caller.
 *  jpeg-js stays the second reading: the same pixels within a bound, never byte for byte (its inverse DCT and its
 *  replication of subsampled chroma are not libjpeg's). */
const GUARD = { maxResolutionInMP: 12, maxMemoryUsageInMB: 256 };
const FIXTURES_JPEG = join(dirname(fileURLToPath(import.meta.url)), "../../../fixtures/jpeg");

const reference = (bytes: Uint8Array) =>
  decodeJpegJs(bytes, { useTArray: true, formatAsRGBA: true, tolerantDecoding: false, ...GUARD });

/** Against jpeg-js, measured 02/12/2026 on the fixture JPEGs and the synthetic streams below: the worst level and the
 *  mean distance stay under these bounds (valeurs de départ à calibrer; the gap is libjpeg's fancy upsampling of
 *  subsampled chroma, where jpeg-js replicates, plus a level or so of inverse DCT rounding). */
const WORST = 120;
const MEAN = 6.5;
const nearJpegJs = (ours: Uint8Array, ref: Uint8Array, label: string): void => {
  expect(ours.length, label).toBe(ref.length);
  const { worst, mean } = rgbaDistance(ours, ref);
  expect(worst, `${label}: worst ${worst}`).toBeLessThanOrEqual(WORST);
  expect(mean, `${label}: mean ${mean}`).toBeLessThanOrEqual(MEAN);
};

/** The decoder's refusal: its class and reason. */
const refusal = (fn: () => unknown): string => {
  try {
    fn();
  } catch (error) {
    if (error instanceof JpegDataError || error instanceof JpegNotHandledError) return `${error.name}: ${error.reason}`;
    throw error;
  }
  throw new Error("expected a refusal");
};

// --- A DC-only baseline encoder, for samplings jpeg-js cannot write ----------

const u16 = (n: number): number[] => [(n >> 8) & 0xff, n & 0xff];
const seg = (marker: number, payload: number[]): number[] => [0xff, marker, ...u16(payload.length + 2), ...payload];
/** T.81 table K.3 (luminance DC) code of each category 0..11. */
const K3_CODES = [
  "00",
  "010",
  "011",
  "100",
  "101",
  "110",
  "1110",
  "11110",
  "111110",
  "1111110",
  "11111110",
  "111111110",
];
const K3_COUNTS = [0, 1, 5, 1, 1, 1, 1, 1, 1, 0, 0, 0, 0, 0, 0, 0];

interface DcSpec {
  width: number;
  height: number;
  /** [id, H, V] of each component. */
  components: [number, number, number][];
  adobe?: number;
  /** The DC (quantisation 1) of block (row, col) of component `ci`. */
  dc: (ci: number, row: number, col: number) => number;
}

/** A baseline stream whose blocks carry only a DC (AC table: EOB alone),
 *  every component interleaved, quantisation 1. */
const dcOnlyJpeg = (spec: DcSpec): Uint8Array => {
  const maxH = Math.max(...spec.components.map((c) => c[1]));
  const maxV = Math.max(...spec.components.map((c) => c[2]));
  const mcusX = Math.ceil(spec.width / (8 * maxH));
  const mcusY = Math.ceil(spec.height / (8 * maxV));
  let bits = "";
  const pred = spec.components.map(() => 0);
  for (let my = 0; my < mcusY; my++) {
    for (let mx = 0; mx < mcusX; mx++) {
      spec.components.forEach(([, h, v], ci) => {
        for (let j = 0; j < v; j++) {
          for (let i = 0; i < h; i++) {
            const value = spec.dc(ci, my * v + j, mx * h + i);
            const diff = value - pred[ci]!;
            pred[ci] = value;
            const category = diff === 0 ? 0 : Math.floor(Math.log2(Math.abs(diff))) + 1;
            const extra = diff >= 0 ? diff : diff + (1 << category) - 1;
            bits += K3_CODES[category]! + (category ? extra.toString(2).padStart(category, "0") : "") + "0";
          }
        }
      });
    }
  }
  bits += "1".repeat((8 - (bits.length % 8)) % 8);
  const data: number[] = [];
  for (const byte of bits.match(/.{8}/g)!.map((b) => parseInt(b, 2)))
    data.push(...(byte === 0xff ? [0xff, 0x00] : [byte]));
  const adobe =
    spec.adobe === undefined ? [] : seg(0xee, [0x41, 0x64, 0x6f, 0x62, 0x65, 0x00, 0x64, 0, 0, 0, 0, spec.adobe]);
  return new Uint8Array([
    0xff,
    0xd8,
    ...adobe,
    ...seg(0xdb, [0, ...new Array<number>(64).fill(1)]),
    ...seg(0xc0, [
      8,
      ...u16(spec.height),
      ...u16(spec.width),
      spec.components.length,
      ...spec.components.flatMap(([id, h, v]) => [id, (h << 4) | v, 0]),
    ]),
    ...seg(0xc4, [0x00, ...K3_COUNTS, ...K3_CODES.map((_, i) => i)]),
    ...seg(0xc4, [0x10, 1, ...new Array<number>(15).fill(0), 0x00]),
    ...seg(0xda, [spec.components.length, ...spec.components.flatMap(([id]) => [id, 0x00]), 0, 63, 0]),
    ...data,
    0xff,
    0xd9,
  ]);
};

/** A pattern of DCs that moves every 8 × 8 block and every component: samples 128 ± 120. */
const pattern = (ci: number, row: number, col: number): number => (((ci * 7 + row * 3 + col * 5) % 31) - 15) * 64;

const noiseRgba = (w: number, h: number, seed: number): Uint8Array => {
  const out = new Uint8Array(w * h * 4);
  let s = seed;
  for (let i = 0; i < out.length; i++) {
    s = (Math.imul(s, 1_103_515_245) + 12_345) >>> 0;
    out[i] = i % 4 === 3 ? 255 : s >>> 24;
  }
  return out;
};

const rgbComponents: [number, number, number][] = [
  [1, 1, 1],
  [2, 1, 1],
  [3, 1, 1],
];

// --- Tests ---------------------------------------------------------------------

describe("decodeJpegRgba against jpeg-js, a second reading, within a bound", () => {
  it("every JPEG of the fixtures, at its own size", async () => {
    const jpegs = await fixtureJpegs();
    expect(jpegs.length).toBeGreaterThan(0);
    for (const { id, bytes } of jpegs) {
      const ours = decodeJpegRgba(bytes, GUARD);
      const ref = reference(bytes);
      expect([ours.width, ours.height], id).toEqual([ref.width, ref.height]);
      nearJpegJs(ours.data, ref.data, id);
    }
  }, 300_000);

  it("JPEGs written by jpeg-js's encoder, sizes not multiple of 8, from 1 × 1 up", () => {
    for (const [w, h] of [
      [1, 1],
      [17, 9],
      [33, 65],
      [64, 8],
      [7, 300],
    ] as const) {
      const bytes = new Uint8Array(encodeJpegJs({ width: w, height: h, data: noiseRgba(w, h, w * 31 + h) }, 75).data);
      nearJpegJs(decodeJpegRgba(bytes, GUARD).data, reference(bytes).data, `${w}x${h}`);
    }
  });

  it("samplings jpeg-js cannot write: 4:2:2, 4:4:0, 4:2:0, 4:1:1, 3 × 1, 1 × 3, 2 × 2 on chroma, grey", () => {
    const three = (h: number, v: number, h2 = 1, v2 = 1): [number, number, number][] => [
      [1, h, v],
      [2, h2, v2],
      [3, 1, 1],
    ];
    const cases: [string, [number, number, number][]][] = [
      ["4:2:2", three(2, 1)],
      ["4:4:0", three(1, 2)],
      ["4:2:0", three(2, 2)],
      ["4:1:1", three(4, 1)],
      ["3x1", three(3, 1)],
      ["1x3", three(1, 3)],
      ["chroma 2x2", three(2, 2, 2, 2)],
      ["grey", [[1, 1, 1]]],
    ];
    for (const [name, components] of cases) {
      for (const [width, height] of [
        [50, 37],
        [8, 8],
        [97, 13],
      ] as const) {
        const bytes = dcOnlyJpeg({ width, height, components, dc: pattern });
        nearJpegJs(decodeJpegRgba(bytes, GUARD).data, reference(bytes).data, `${name} ${width}x${height}`);
      }
    }
  });

  it("CMYK (APP14 transform 0) and YCCK (transform 2), four components, turned into RGB by jpeg-js's formulas", () => {
    const four: [number, number, number][] = [
      [1, 1, 1],
      [2, 1, 1],
      [3, 1, 1],
      [4, 1, 1],
    ];
    const subsampled: [number, number, number][] = [
      [1, 2, 2],
      [2, 1, 1],
      [3, 1, 1],
      [4, 2, 2],
    ];
    for (const adobe of [0, 2]) {
      for (const components of [four, subsampled]) {
        const bytes = dcOnlyJpeg({ width: 41, height: 23, components, adobe, dc: pattern });
        nearJpegJs(decodeJpegRgba(bytes, GUARD).data, reference(bytes).data, `adobe ${adobe}`);
      }
    }
  });

  it("three components with APP14 transform 1 or 2 are YCbCr", () => {
    for (const adobe of [1, 2]) {
      const bytes = dcOnlyJpeg({ width: 24, height: 16, components: rgbComponents, adobe, dc: pattern });
      nearJpegJs(decodeJpegRgba(bytes, GUARD).data, reference(bytes).data, `adobe ${adobe}`);
    }
  });

  it("three components with APP14 transform 0 are RGB, as libjpeg reads them: each pixel is the decoded components", () => {
    const bytes = dcOnlyJpeg({ width: 16, height: 16, components: rgbComponents, adobe: 0, dc: pattern });
    const raw = decodeJpeg(bytes);
    expect(raw.transform).toBe(false);
    const ours = decodeJpegRgba(bytes, GUARD).data;
    for (let pixel = 0; pixel < 256; pixel++)
      expect([ours[pixel * 4], ours[pixel * 4 + 1], ours[pixel * 4 + 2]], `pixel ${pixel}`).toEqual([
        raw.data[pixel * 3],
        raw.data[pixel * 3 + 1],
        raw.data[pixel * 3 + 2],
      ]);
  });
});

// Since 02/12/2026 the colours are libjpeg's (jpeg-skryba's conversion: fixed point, rounded), no longer a float
// conversion truncated by the byte store, which read 0 or 1 level darker than libjpeg on 0 to 99 % of a picture's
// pixels (47 % of the pixels of the 31 fixture JPEGs, never more than 1 level).
describe("grey, YCbCr and RGB pictures are converted as libjpeg converts them", () => {
  it("every fixture JPEG of one or three components: the bytes of jpeg-skryba's conversion of its components", async () => {
    const differing: string[] = [];
    let checked = 0;
    for (const { id, bytes } of await fixtureJpegs()) {
      const raw = decodeJpeg(bytes, GUARD);
      if (raw.numComponents === 4) continue;
      checked++;
      if (Buffer.compare(decodeJpegRgba(bytes, GUARD).data, convertJpegToRgba(raw)) !== 0) differing.push(id);
    }
    expect(checked).toBe(31);
    expect(`${differing.length} of ${checked} differ`).toBe("0 of 31 differ");
  }, 300_000);

  it("rounds where a truncated float conversion reads one level darker", () => {
    // Y 100, Cb 129, Cr 128. G = 100 - 0.344 = 99.656: libjpeg 100, truncated 99. B = 100 + 1.772 = 101.772:
    // libjpeg 102, truncated 101.
    const bytes = dcOnlyJpeg({
      width: 8,
      height: 8,
      components: rgbComponents,
      // The level of a flat block is 128 + DC / 8.
      dc: (ci) => [(100 - 128) * 8, 8, 0][ci]!,
    });
    const raw = decodeJpeg(bytes);
    expect([raw.data[0], raw.data[1], raw.data[2]]).toEqual([100, 129, 128]);
    const ours = decodeJpegRgba(bytes, GUARD).data;
    expect([ours[0], ours[1], ours[2], ours[3]]).toEqual([100, 100, 102, 255]);
  });
});

// The CMYK conversion was taken from jpeg-js with no source (IJG renders CMYK as it is and leaves RGB to the
// application). Two independent readings must agree: ours and Pillow's, on a real Photoshop CMYK JPEG
// (fixtures/jpeg/README.md). Measured: mean 0.3, at most 3 levels of 255 apart.
describe("a real Adobe CMYK JPEG, against a second, independent reading", () => {
  it("decodes within 3 levels of Pillow's reading, on every channel of every pixel", () => {
    const jpeg = new Uint8Array(readFileSync(join(FIXTURES_JPEG, "pillow-sample-cmyk.jpg")));
    const pillow = new Uint8Array(readFileSync(join(FIXTURES_JPEG, "pillow-sample-cmyk.pillow-rgb.bin")));
    const ours = decodeJpegRgba(jpeg, GUARD);
    expect([ours.width, ours.height]).toEqual([100, 100]);
    let worst = 0;
    for (let i = 0; i < ours.width * ours.height; i++) {
      for (let c = 0; c < 3; c++) worst = Math.max(worst, Math.abs(ours.data[i * 4 + c]! - pillow[i * 3 + c]!));
    }
    expect(worst).toBeLessThanOrEqual(3);
  });
});

describe("the decoder's refusals reach the caller", () => {
  it("an image over the pixel guard", () => {
    const bytes = dcOnlyJpeg({ width: 4000, height: 3001, components: [[1, 1, 1]], dc: () => 0 });
    expect(refusal(() => decodeJpegRgba(bytes, GUARD))).toBe("JpegDataError: resolution-limit");
  });

  // Review of 02/12/2026: the decoder reads 1 to 4 components, and the conversion knows 1, 3 and 4. A two-component
  // picture fell into the four-component branch (reading the next pixel's samples, past the buffer on the last one) and
  // a garbage picture came back. Our decoder refused it before 0.10.0, and so does this conversion again.
  it("🔴 a two-component JPEG is refused, never converted as if it were CMYK", () => {
    const bytes = dcOnlyJpeg({
      width: 8,
      height: 8,
      components: [
        [1, 1, 1],
        [2, 1, 1],
      ],
      dc: pattern,
    });
    expect(decodeJpeg(bytes).numComponents).toBe(2);
    expect(refusal(() => decodeJpegRgba(bytes, GUARD))).toBe("JpegNotHandledError: component-count");
  });

  it("an image over the memory guard; under 256 MB a 12 MP colour JPEG passes", () => {
    const bytes = dcOnlyJpeg({ width: 4000, height: 3000, components: rgbComponents, dc: () => 0 });
    expect(decodeJpegRgba(bytes, GUARD).data.length).toBe(4000 * 3000 * 4);
    expect(refusal(() => decodeJpegRgba(bytes, { maxResolutionInMP: 12, maxMemoryUsageInMB: 1 }))).toBe(
      "JpegDataError: memory-limit",
    );
  }, 60_000);

  it("a fixture cut in the middle of its scan, and one cut before its frame", async () => {
    const [first] = await fixtureJpegs();
    for (const length of [Math.floor(first!.bytes.length / 2), 20]) {
      const cut = first!.bytes.subarray(0, length);
      expect(refusal(() => decodeJpegRgba(cut, GUARD))).toMatch(/^Jpeg(Data|NotHandled)Error: [a-z-]+$/);
    }
  });

  // docs-scribe's review of 06/10/2026: refinement scans that only carry end-of-band runs walk every coefficient of
  // every block for a few bytes each; 255 of them on 12 MP took 7.5 s. The decoder sums the work from the scan headers
  // and refuses before decoding the scan that would pass 8 times the picture's coefficients (jpeg-skryba 0.3.0).
  it("🔴 progressive scans that would walk more than 8 times the image's coefficients", () => {
    const one = [0, 1, ...new Array<number>(14).fill(0)];
    const head = [
      0xff,
      0xd8,
      ...seg(0xdb, [0, ...new Array<number>(64).fill(1)]),
      ...seg(0xc2, [8, 0, 64, 0, 64, 1, 1, 0x11, 0]),
      ...seg(0xc4, [0x00, ...one, 0]),
      ...seg(0xc4, [0x10, ...one, 0]),
    ];
    // Each scan carries enough zero bits for its 64 blocks (2 bits a block: the only code, DC 0 or end of band), so the
    // stream is valid and only the work guard can stop it.
    const scan = (ss: number, se: number, ahal: number): number[] => [
      ...seg(0xda, [1, 1, 0x00, ss, se, ahal]),
      ...new Array<number>(16).fill(0),
    ];
    const refinements = Array.from({ length: 9 }, () => scan(1, 63, 0x10)).flat();
    const bytes = new Uint8Array([...head, ...scan(0, 0, 0x00), ...scan(1, 63, 0x01), ...refinements, 0xff, 0xd9]);
    expect(refusal(() => decodeJpegRgba(bytes, GUARD))).toBe("JpegDataError: work-limit");
  });

  // Counter-review of 06/10/2026: a DC scan counts at least 8 coefficients per block (255 DC refinements on 12 MP took
  // 3 s when it counted 1).
  it("🔴 70 DC refinement scans count over the guard, though they walk one coefficient per block", () => {
    const one = [0, 1, ...new Array<number>(14).fill(0)];
    const head = [
      0xff,
      0xd8,
      ...seg(0xdb, [0, ...new Array<number>(64).fill(1)]),
      ...seg(0xc2, [8, 0, 64, 0, 64, 1, 1, 0x11, 0]),
      ...seg(0xc4, [0x00, ...one, 0]),
      ...seg(0xc4, [0x10, ...one, 0]),
    ];
    const scan = (ahal: number): number[] => [...seg(0xda, [1, 1, 0x00, 0, 0, ahal]), ...new Array<number>(16).fill(0)];
    const refinements = Array.from({ length: 70 }, () => scan(0x10)).flat();
    const bytes = new Uint8Array([...head, ...scan(0x01), ...refinements, 0xff, 0xd9]);
    expect(refusal(() => decodeJpegRgba(bytes, GUARD))).toBe("JpegDataError: work-limit");
  });

  it("a caller's invalid guard is a bug: plain Error", () => {
    const bytes = dcOnlyJpeg({ width: 8, height: 8, components: [[1, 1, 1]], dc: () => 0 });
    expect(() => decodeJpegRgba(bytes, { maxResolutionInMP: Number.NaN, maxMemoryUsageInMB: 1 })).toThrow(
      /^decodeJpegRgba: /,
    );
    expect(() => decodeJpegRgba(bytes, { maxResolutionInMP: 1, maxMemoryUsageInMB: -1 })).toThrow(/^decodeJpegRgba: /);
  });
});
