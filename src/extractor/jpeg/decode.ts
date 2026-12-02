/** A JPEG decoded to RGBA pixels: the components come from `jpeg-skryba` (baseline, extended or progressive Huffman
 *  JPEG, rendered as libjpeg-turbo renders them: accurate integer inverse DCT and fancy upsampling, with its resolution,
 *  memory and scan-work guards), and only their conversion to RGBA is done here. Any refusal of the decoder is the
 *  caller's to catch (`image-reduction.ts#decodeJpegGuarded` keeps such a picture as it is).
 *  Decides: YCbCr to RGB (T.871 constants, truncated as byte stores truncate), CMYK and YCCK (Adobe APP14) to RGB through
 *  jpeg-js's formulas, grey to RGB, alpha 255.
 *  NOT here: the decoding itself (`jpeg-skryba`), the encoder (`jpeg/encode.ts`), what the callers do with the pixels
 *  (`extractor/image-reduction.ts`).
 *  Called by: `extractor/image-reduction.ts`, `jpeg/encode.test.ts`, `jpeg/decode.test.ts`. */

import { decodeJpeg, JpegNotHandledError, type RawComponents } from "jpeg-skryba";

/** The two guards the callers give, in the decoder's units (megapixels of 10^6, MiB): handed to it as they are. */
export interface JpegDecodeGuard {
  /** Largest width × height, in millions of pixels (10^6). */
  readonly maxResolutionInMP: number;
  /** Largest memory allocated by the decode, in MiB (2^20 bytes). */
  readonly maxMemoryUsageInMB: number;
}

export interface DecodedJpeg {
  readonly width: number;
  readonly height: number;
  /** RGBA, alpha 255, row-major. */
  readonly data: Uint8Array;
}

const clamp = (value: number): number => (value < 0 ? 0 : value > 255 ? 255 : value);

/** YCbCr to RGB, one channel at a time (a tuple would allocate once per pixel); the expressions keep their float order. */
const ycbcrRed = (y: number, cr: number): number => clamp(y + 1.402 * (cr - 128));
const ycbcrGreen = (y: number, cb: number, cr: number): number =>
  clamp(y - 0.344136 * (cb - 128) - 0.714136 * (cr - 128));
const ycbcrBlue = (y: number, cb: number): number => clamp(y + 1.772 * (cb - 128));

/** C, M, Y and K as the JPEG holds them (Adobe's inverted convention), to one RGB channel, as jpeg-js computes it: its
 *  intermediate buffer holds bytes, so `255 - C` is stored and truncated before the K mix. */
const cmykChannel = (ink: number, black: number): number => {
  const inkByte = (255 - ink) & 0xff;
  const blackByte = (255 - black) & 0xff;
  return 255 - clamp(inkByte * (1 - blackByte / 255) + blackByte);
};

/** The decoder's interleaved components, turned into RGBA. Three components are YCbCr unless the decoder says they are
 *  not transformed (Adobe APP14 transform 0: RGB, as libjpeg reads it); four are YCCK when it says so, CMYK otherwise. */
const toRgba = (raw: RawComponents): Uint8Array => {
  const { width, height, numComponents, data } = raw;
  const pixels = width * height;
  const out = new Uint8Array(pixels * 4);
  for (let pixel = 0, from = 0, to = 0; pixel < pixels; pixel++, from += numComponents, to += 4) {
    const first = data[from]!;
    out[to + 3] = 255;
    if (numComponents === 1) {
      out[to] = first;
      out[to + 1] = first;
      out[to + 2] = first;
      continue;
    }
    const second = data[from + 1]!;
    const third = data[from + 2]!;
    if (numComponents === 3) {
      if (raw.transform) {
        out[to] = ycbcrRed(first, third);
        out[to + 1] = ycbcrGreen(first, second, third);
        out[to + 2] = ycbcrBlue(first, second);
      } else {
        out[to] = first;
        out[to + 1] = second;
        out[to + 2] = third;
      }
      continue;
    }
    const black = data[from + 3]!;
    const cyan = raw.ycck ? 255 - ycbcrRed(first, third) : first;
    const magenta = raw.ycck ? 255 - ycbcrGreen(first, second, third) : second;
    const yellow = raw.ycck ? 255 - ycbcrBlue(first, second) : third;
    out[to] = cmykChannel(cyan, black);
    out[to + 1] = cmykChannel(magenta, black);
    out[to + 2] = cmykChannel(yellow, black);
  }
  return out;
};

export const decodeJpegRgba = (bytes: Uint8Array, guard: JpegDecodeGuard): DecodedJpeg => {
  const { maxResolutionInMP, maxMemoryUsageInMB } = guard;
  if (
    !Number.isFinite(maxResolutionInMP) ||
    maxResolutionInMP < 0 ||
    !Number.isFinite(maxMemoryUsageInMB) ||
    maxMemoryUsageInMB < 0
  ) {
    throw new Error("decodeJpegRgba: guards must be finite numbers >= 0");
  }
  const raw = decodeJpeg(bytes, { maxResolutionInMP, maxMemoryUsageInMB });
  // The decoder reads 1 to 4 components; the conversion knows grey, three and four. Two components have no colour
  // reading here: refused, as this package's own decoder refused them before 0.10.0.
  if (raw.numComponents !== 1 && raw.numComponents !== 3 && raw.numComponents !== 4)
    throw new JpegNotHandledError("component-count");
  return { width: raw.width, height: raw.height, data: toRgba(raw) };
};
