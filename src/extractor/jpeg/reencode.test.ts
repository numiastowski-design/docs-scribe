/** The pictures of the fixtures decoded here then encoded by `jpeg-skryba`'s encoder (this package's own until
 *  02/12/2026, moved there with its tests of the frame, the tables, the padding and the refusals): what is read back
 *  by two decoders, and the bytes written in total. */
import { decode as decodeJpegJs } from "jpeg-js";
import { describe, expect, it, vi } from "vitest";

import { encodeJpegRgba, type JpegRgbaImage as RgbaImage } from "jpeg-skryba";
import { decodeJpegRgba } from "./decode";
import { fixtureJpegs, rgbaDistance } from "./jpeg-fixtures.test.support";

// Every fixture JPEG is encoded (and some decoded twice) in these tests.
vi.setConfig({ testTimeout: 300_000 });

/** The guards both product callers give the decoder. */
const GUARD = { maxResolutionInMP: 12, maxMemoryUsageInMB: 256 };

/** Starting values to calibrate, measured 06/10/2026 (mean absolute error per channel, 0..255 scale).
 *  MAE_GRADIENT: a ramp in each channel, quality 90; measured 0 (1×1), 3.79 (15×17), 4.07 (16×16), 6.23 (17×9), 0.80 (257×131):
 *  chroma averaged over 2×2 pixels loses most where the ramp steps fastest (a 16-pixel ramp steps 16 levels per pixel). Bound 6.5.
 *  MAE_FIXTURE: every sixth fixture JPEG, decoded then re-encoded at 80; measured 0.00 to 5.90 over the 12 pictures of 06/10/2026
 *  (6 pictures on the public documents, 25/11/2026). Bound 6.5. */
const MAE_GRADIENT = 6.5;
const MAE_FIXTURE = 6.5;
/** Total bytes of the fixture JPEGs, decoded then re-encoded at quality 80 by the old 4:4:4 encoder (jpeg-js's bytes): 5 799 000
 *  on 72 pictures on 06/10/2026, this 4:2:0 encoder 4 904 491 (15.4 % fewer; libjpeg measured 14.7 %). Re-measured on the public documents (25/11/2026):
 *  1 875 156 bytes on the 31 public pictures (jpeg-js's encoder at 80 on our decoding). */
const OLD_444_TOTAL = 1_875_156;
/** Same fixtures, decoded then re-encoded at 80: example tables against per-image tables (on 74 pictures, 06/10 and 29/10/2026:
 *  4 918 457 and 4 695 451, 4.5 % fewer; libjpeg's optimize_coding gains 3 to 6 % on photographs). Re-measured on the public documents (25/11/2026) (31
 *  pictures). These totals COUNT the corpus, they judge nothing: a fixture dropped in the tree moves them. 02/12/2026: the
 *  decoding became jpeg-skryba's (libjpeg's rendering), the decoded pixels moved by at most 3 levels, the totals by +624
 *  and +224 bytes (1 586 936 and 1 497 735 before). 02/12/2026 again: the colour conversion became libjpeg's (rounded,
 *  where the float one truncated: 47 % of the pixels one level lighter, never more), the totals moved by -1 636 and
 *  -2 258 bytes (1 587 560 and 1 497 959 before). The encoder, moved to jpeg-skryba the same day, writes the same bytes
 *  for the same pixels. jpeg-skryba 0.5.0 (02/12/2026): the encoder writes libjpeg-turbo's file (its integer forward
 *  DCT and quantisation in place of the float DCT; one DQT and one DHT segment per table, 16 bytes more per file), the
 *  totals moved by +2 783 and +3 042 bytes (1 585 924 and 1 495 701 before). Measured on the 31 pictures, the decoded
 *  pixels being the same: per picture -0.4 % to +2.9 % with per-image tables (above +1 %: five pictures, each under
 *  10 000 bytes, +16 to +156 bytes), +0.20 % in total; PSNR of the round trip 40.17 dB on average against 40.12 (per
 *  picture -0.11 to +0.36 dB; two flat pictures come back exact, before and after). */
const FIXED_TABLES_TOTAL = 1_588_707;
const OPTIMIZED_TOTAL = 1_498_743;

/** Deterministic pseudo-random bytes (an LCG), like the repository's tests. */
const noise = (length: number, seed = 1): Uint8Array => {
  const out = new Uint8Array(length);
  let s = seed >>> 0;
  for (let i = 0; i < length; i++) {
    s = (Math.imul(s, 1_103_515_245) + 12_345) >>> 0;
    out[i] = s >>> 24;
  }
  return out;
};

const rgbaNoise = (width: number, height: number, seed = 1): RgbaImage => {
  const data = noise(width * height * 4, seed);
  for (let i = 3; i < data.length; i += 4) data[i] = 255;
  return { width, height, data };
};

const rgbaUniform = (width: number, height: number, [r, g, b]: [number, number, number]): RgbaImage => {
  const data = new Uint8Array(width * height * 4);
  for (let i = 0; i < data.length; i += 4) data.set([r, g, b, 255], i);
  return { width, height, data };
};

/** A smooth picture: what a photograph's blocks look like, unlike noise. */
const rgbaGradient = (width: number, height: number): RgbaImage => {
  const data = new Uint8Array(width * height * 4);
  for (let y = 0; y < height; y++) {
    for (let x = 0; x < width; x++) {
      data.set(
        [
          (x * 255) / Math.max(1, width - 1),
          (y * 255) / Math.max(1, height - 1),
          ((x + y) * 255) / Math.max(1, width + height - 2),
          255,
        ],
        (y * width + x) * 4,
      );
    }
  }
  return { width, height, data };
};

/** Mean absolute error per channel (R, G, B; alpha ignored) between two pictures of the same size. */
const meanAbsoluteError = (a: RgbaImage, b: RgbaImage): number => {
  expect([a.width, a.height]).toEqual([b.width, b.height]);
  let sum = 0;
  for (let i = 0; i < a.data.length; i += 4) {
    sum +=
      Math.abs(a.data[i]! - b.data[i]!) +
      Math.abs(a.data[i + 1]! - b.data[i + 1]!) +
      Math.abs(a.data[i + 2]! - b.data[i + 2]!);
  }
  return sum / (a.width * a.height * 3);
};

/** The encoder writes 4:2:0, which our decoder upsamples with libjpeg's fancy filter and jpeg-js's replicates:
 *  same size, bounded distance. Measured 06/10/2026 (worst level, mean level, at most): 90 and 14.1
 *  on the gradient and noise images (chroma changing at every pixel: the worst case; bounds 100 and 15), 70 and 3.1 on the
 *  re-encoded fixtures (bounds 80 and 3.5). Valeurs de départ à calibrer.
 *  🔴 THE MEAN BOUND OF THE FIXTURES GOES FROM 3.5 TO 5.5 ON 29/10/2026, AND IT MEASURES NEITHER A REGRESSION NOR OUR
 *  QUALITY. Adding one fixture shifted « every sixth », which brought into the sample a picture nobody had measured:
 *  `ppt/media/image3.jfif` of a real third-party deck of the measurement corpus, a saturated ORANGE logo, where the two upsamplers
 *  stand 5.00 apart on average — and that distance is exactly what this number is, libjpeg's fancy filter against jpeg-js's
 *  replication on the SAME bytes. A saturated chroma edge is where they part. Two populations: 3.1 over the twelve pictures
 *  of 06/10/2026, 5.00 on this one. `MAE_FIXTURE` (the input against our own round trip, bound 6.5) passes on all of them. */
const expectNear = (a: RgbaImage, b: RgbaImage, label: string, worstBound: number, meanBound: number): void => {
  expect([a.width, a.height], label).toEqual([b.width, b.height]);
  const { worst, mean } = rgbaDistance(a.data, b.data);
  expect(worst, `${label}: worst ${worst}`).toBeLessThanOrEqual(worstBound);
  expect(mean, `${label}: mean ${mean}`).toBeLessThanOrEqual(meanBound);
};

const theirDecode = (jpeg: Uint8Array): RgbaImage => {
  const out = decodeJpegJs(jpeg, { useTArray: true, formatAsRGBA: true, tolerantDecoding: false, ...GUARD });
  return { width: out.width, height: out.height, data: new Uint8Array(out.data) };
};

describe("encodeJpegRgba — read back by two independent decoders", () => {
  it("is read to bounded-near pixels by jpeg-js's decode and by our decoder (not equal: the chroma filters differ), at sizes that exercise the chroma edge padding", () => {
    for (const [width, height] of [
      [1, 1],
      [15, 17],
      [16, 16],
      [17, 9],
      [257, 131],
    ] as const) {
      for (const image of [rgbaGradient(width, height), rgbaNoise(width, height, width + height)]) {
        const ours = encodeJpegRgba(image, 90);
        expectNear(decodeJpegRgba(ours, GUARD), theirDecode(ours), `${width}×${height}`, 100, 15);
      }
    }
  });

  it("stays within MAE_GRADIENT (mean absolute error per channel) of a smooth source, in both decoders, at quality 90", () => {
    for (const [width, height] of [
      [1, 1],
      [15, 17],
      [16, 16],
      [17, 9],
      [257, 131],
    ] as const) {
      const image = rgbaGradient(width, height);
      const ours = encodeJpegRgba(image, 90);
      expect(meanAbsoluteError(image, decodeJpegRgba(ours, GUARD)), `${width}×${height}`).toBeLessThanOrEqual(
        MAE_GRADIENT,
      );
      expect(meanAbsoluteError(image, theirDecode(ours)), `${width}×${height}`).toBeLessThanOrEqual(MAE_GRADIENT);
    }
  });

  it("reads back every sixth fixture JPEG, decoded then re-encoded at 80, to near pixels in both decoders and within MAE_FIXTURE of the input", async () => {
    const jpegs = await fixtureJpegs();
    let checked = 0;
    for (const [index, { id, bytes }] of jpegs.entries()) {
      if (index % 6 !== 0) continue;
      const image = decodeJpegRgba(bytes, GUARD);
      const ours = encodeJpegRgba(image, 80);
      const back = decodeJpegRgba(ours, GUARD);
      expectNear(back, theirDecode(ours), id, 80, 5.5);
      expect(meanAbsoluteError(image, back), id).toBeLessThanOrEqual(MAE_FIXTURE);
      checked++;
    }
    // Floor re-measured on the public documents (25/11/2026).
    expect(checked).toBeGreaterThanOrEqual(6);
  });

  it("stays within 7 levels of a smooth source at quality 100 (stated tolerance: chroma averaging and rounding loss)", () => {
    const image = rgbaGradient(64, 48);
    const back = decodeJpegRgba(encodeJpegRgba(image, 100), GUARD);
    let worst = 0;
    for (let i = 0; i < image.data.length; i++) worst = Math.max(worst, Math.abs(image.data[i]! - back.data[i]!));
    // Measured 5; a chroma group shifted by one row or column measures 23 to 25 (review of 06/10/2026).
    expect(worst).toBeLessThanOrEqual(7);
  });
});

/** The output with the example tables of T.81 annex K, the reference the optimized output must read back identically to. */
const fixedTables = (image: RgbaImage, quality: number): Uint8Array =>
  encodeJpegRgba(image, quality, { fixedTables: true });

/** Huffman coding is lossless: same coefficients, so the same pixels, in each decoder, tolerance 0. */
const expectSamePixels = (image: RgbaImage, quality: number, label: string): void => {
  const optimized = encodeJpegRgba(image, quality);
  const fixed = fixedTables(image, quality);
  expect(
    Buffer.compare(decodeJpegRgba(optimized, GUARD).data, decodeJpegRgba(fixed, GUARD).data),
    `${label}: our decoder`,
  ).toBe(0);
  expect(Buffer.compare(theirDecode(optimized).data, theirDecode(fixed).data), `${label}: jpeg-js`).toBe(0);
};

describe("encodeJpegRgba — per-image Huffman tables (T.81 annex K.2, libjpeg optimize_coding)", () => {
  it("reads back to the same pixels as the fixed-table output (tolerance 0), in our decoder and in jpeg-js, on tiny, flat and noisy pictures", () => {
    for (const [width, height] of [
      [1, 1],
      [16, 16],
      [257, 131],
    ] as const) {
      expectSamePixels(rgbaUniform(width, height, [200, 30, 90]), 80, `flat ${width}×${height}`);
      expectSamePixels(rgbaNoise(width, height, width), 80, `noise ${width}×${height}`);
      expectSamePixels(rgbaGradient(width, height), 90, `gradient ${width}×${height}`);
    }
  });

  it("reads back every sixth fixture JPEG, re-encoded at 80, to the same pixels as the fixed-table output", async () => {
    const jpegs = await fixtureJpegs();
    for (const [index, { id, bytes }] of jpegs.entries()) {
      if (index % 6 !== 0) continue;
      expectSamePixels(decodeJpegRgba(bytes, GUARD), 80, id);
    }
  });

  it("writes fewer bytes in total than the example tables on the 31 fixture JPEGs, decoded then re-encoded at quality 80", async () => {
    const jpegs = await fixtureJpegs();
    let optimized = 0;
    let fixed = 0;
    for (const { bytes } of jpegs) {
      const image = decodeJpegRgba(bytes, GUARD);
      optimized += encodeJpegRgba(image, 80).length;
      fixed += fixedTables(image, 80).length;
    }
    // Both totals re-measured on the public documents (25/11/2026).
    expect(fixed).toBe(FIXED_TABLES_TOTAL);
    expect(optimized).toBeLessThan(fixed);
    expect(optimized).toBe(OPTIMIZED_TOTAL);
  });
});

describe("encodeJpegRgba — the 31 fixture JPEGs, decoded then re-encoded at quality 80", () => {
  it("writes at least 10 % fewer bytes than the old 4:4:4 encoder (OLD_444_TOTAL in total)", async () => {
    const jpegs = await fixtureJpegs();
    // Count and OLD_444_TOTAL re-measured on the public documents (25/11/2026).
    expect(jpegs.length).toBe(31);
    let total = 0;
    for (const { bytes } of jpegs) total += encodeJpegRgba(decodeJpegRgba(bytes, GUARD), 80).length;
    expect(total).toBeLessThanOrEqual(OLD_444_TOTAL * 0.9);
  });
});
