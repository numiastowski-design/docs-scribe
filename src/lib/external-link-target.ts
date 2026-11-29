/** The ONE provenance filter for a link read from an Office file: which declared target may become an href.
 *  Decides: only the target of an External relationship, and never the anchor form the library mints (`#<name>`).
 *  A `drive:` target, or any other scheme, passes as the file writes it: a consumer that rewrites hrefs into its own
 *  forms guards them itself.
 *  NOT here: the schemes a link may be published with (`lib/link-schemes.ts`), nor rendering a link.
 *  Called by: `extractor/docx-reader/body.ts`, `extractor/pptx-reader/text.ts`, `extractor/xlsx-cells.ts`,
 *  `extractor/google-sheet.ts`. */
import { RESERVED_HREF_FORM } from "doc-ir/internal";

/** The target of an External relationship, unless it spells the form the library reserves (`doc-ir/internal#RESERVED_HREF_FORM`);
 *  `undefined` otherwise. The scheme is not judged here. */
export const externalLinkTarget = (link: { external: boolean; target: string } | undefined): string | undefined =>
  link?.external && !RESERVED_HREF_FORM.test(link.target) ? link.target : undefined;
