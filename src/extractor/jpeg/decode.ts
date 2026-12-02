/** A JPEG decoded to RGBA pixels by `jpeg-skryba` (baseline, extended or progressive Huffman JPEG, rendered as
 *  libjpeg-turbo renders it: accurate integer inverse DCT, fancy upsampling, its colour conversion, with the decoder's
 *  resolution, memory and scan-work guards). A grey, YCbCr or RGB picture is decoded straight to RGBA, each row
 *  converted as it is decoded. Any refusal of the decoder is the caller's to catch
 *  (`image-reduction.ts#decodeJpegGuarded` keeps such a picture as it is).
 *  Decides: CMYK to RGB, which libjpeg does not do, through jpeg-js's formula (a YCCK picture is first turned into
 *  CMYK by the decoder's package); the refusal of two components, which have no colour reading.
 *  NOT here: the decoding and the other conversions (`jpeg-skryba`), what the callers do with the pixels
 *  (`extractor/image-reduction.ts`).
 *  Called by: `extractor/image-reduction.ts`, `jpeg/reencode.test.ts`, `jpeg/decode.test.ts`. */

import {
  convertJpegToCmyk,
  decodeJpeg,
  decodeJpegToRgba,
  JpegNotHandledError,
  readJpegFrame,
  type RawComponents,
} from "jpeg-skryba";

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

/** C, M, Y and K as the JPEG holds them (Adobe's inverted convention), to one RGB channel, as jpeg-js computes it: its
 *  intermediate buffer holds bytes, so `255 - C` is stored and truncated before the K mix. */
const cmykChannel = (ink: number, black: number): number => {
  const inkByte = (255 - ink) & 0xff;
  const blackByte = (255 - black) & 0xff;
  return 255 - clamp(inkByte * (1 - blackByte / 255) + blackByte);
};

/** Four decoded components turned into RGBA: CMYK as they are, YCCK (Adobe APP14 says which) once converted to CMYK as
 *  libjpeg converts it. */
const cmykToRgba = (raw: RawComponents): Uint8Array => {
  const cmyk = raw.ycck ? convertJpegToCmyk(raw) : raw.data;
  const end = raw.width * raw.height * 4;
  const out = new Uint8Array(end);
  for (let at = 0; at < end; at += 4) {
    const black = cmyk[at + 3]!;
    out[at] = cmykChannel(cmyk[at]!, black);
    out[at + 1] = cmykChannel(cmyk[at + 1]!, black);
    out[at + 2] = cmykChannel(cmyk[at + 2]!, black);
    out[at + 3] = 255;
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
  const limits = { maxResolutionInMP, maxMemoryUsageInMB };
  // One and three components are decoded straight to RGBA. The direct decoding refuses any other count: two
  // components have no colour reading (`JpegNotHandledError`, `component-count`), as before 0.10.0.
  if (readJpegFrame(bytes)?.components !== 4) return decodeJpegToRgba(bytes, limits);
  const raw = decodeJpeg(bytes, limits);
  // The frame header read above and the decoder's own reading are two readings: only four components are CMYK.
  if (raw.numComponents !== 4) throw new JpegNotHandledError("component-count");
  return { width: raw.width, height: raw.height, data: cmykToRgba(raw) };
};
