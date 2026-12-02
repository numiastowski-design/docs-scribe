/** The README's code examples, held true. The npm page shows the README: every `ts`/`js` block of it is type-checked,
 *  strict, against the public entries as a caller imports them (`docs-scribe`, `docs-scribe/light`…), resolved to their
 *  sources so no build is needed; the complete example is run on two fixtures, one read and one refused; and the
 *  versioning sentence is held to the major version of `package.json`.
 *  The same file, its preamble and runs aside, lives in doc-ir, pdf-skryba and jpeg-skryba. */

import { mkdtempSync, readFileSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { pathToFileURL } from "node:url";
import ts from "typescript";
import { beforeAll, describe, expect, it, vi } from "vitest";

// ---- What differs from one repository to the next ----

/** The free names the examples use without defining them, typed from the package. */
const PREAMBLE = `
import type { DeclaredFormatConservationSource, IRDoc } from "docs-scribe/light";
declare global {
  const bytes: Uint8Array;
  const doc: IRDoc;
  const source: DeclaredFormatConservationSource;
  const myPublishedTexts: string[];
  const extractDocx: typeof import("docs-scribe").extractDocx;
  const extractXlsx: typeof import("docs-scribe").extractXlsx;
}
export {};
`;

/** How many blocks the README holds: a block the extraction misses would otherwise pass unseen. */
const EXPECTED_BLOCKS = 6;

/** The example that is run, by the heading above it. */
const RUN_HEADING = "A complete example";

// ---- The same in every repository ----

const ROOT = resolve(import.meta.dirname, "..");
const README = readFileSync(join(ROOT, "README.md"), "utf8").replace(/\r\n/g, "\n");
const PACKAGE = JSON.parse(readFileSync(join(ROOT, "package.json"), "utf8")) as {
  name: string;
  version: string;
  exports: Record<string, { types: string }>;
};

interface Block {
  index: number;
  lang: "ts" | "js";
  heading: string;
  code: string;
}

const LANGS: Record<string, "ts" | "js"> = { ts: "ts", typescript: "ts", js: "js", javascript: "js" };

/** The fenced blocks tagged ts/js/typescript/javascript, in order; `sh`, `json` and untagged blocks are skipped. */
function codeBlocks(markdown: string): Block[] {
  const blocks: Block[] = [];
  let heading = "";
  let open: { lang: string; lines: string[] } | undefined;
  for (const line of markdown.split("\n")) {
    if (open !== undefined) {
      if (line.startsWith("```")) {
        const lang = LANGS[open.lang];
        if (lang !== undefined) blocks.push({ index: blocks.length, lang, heading, code: open.lines.join("\n") });
        open = undefined;
      } else open.lines.push(line);
    } else if (line.startsWith("```")) open = { lang: line.slice(3).trim(), lines: [] };
    else if (line.startsWith("#")) heading = line.replace(/^#+\s*/, "");
  }
  return blocks;
}

/** The public entries, as a caller imports them, mapped to the sources their declarations are built from. The
 *  publisher-only entries are left out: an example that imports one fails. */
function publicEntries(): Map<string, string> {
  const entries = new Map<string, string>();
  for (const [subpath, target] of Object.entries(PACKAGE.exports)) {
    if (/first-party|internal/.test(subpath)) continue;
    const source = target.types.replace("./dist/types/", "src/").replace(/\.d\.ts$/, ".ts");
    entries.set(PACKAGE.name + subpath.slice(1), join(ROOT, source));
  }
  return entries;
}

const slash = (path: string): string => path.replace(/\\/g, "/");

/** Type-checks every block in one program; returns the formatted diagnostics of each, by block index. */
function typeCheck(blocks: readonly Block[]): string[][] {
  const virtualDir = slash(join(ROOT, "readme-examples.virtual"));
  const files = new Map<string, string>([[`${virtualDir}/preamble.d.ts`, PREAMBLE]]);
  // `export {}` makes every block a module: its own names shadow the preamble's, and top-level await is allowed.
  const blockFile = (block: Block): string => `${virtualDir}/block-${block.index}.${block.lang}`;
  for (const block of blocks) files.set(blockFile(block), `${block.code}\nexport {};\n`);
  const options: ts.CompilerOptions = {
    strict: true,
    target: ts.ScriptTarget.ES2022,
    module: ts.ModuleKind.ESNext,
    moduleResolution: ts.ModuleResolutionKind.Bundler,
    lib: ["lib.es2022.d.ts", "lib.es2024.string.d.ts"],
    types: ["node"],
    typeRoots: [join(ROOT, "node_modules/@types")],
    allowJs: true,
    checkJs: true,
    noEmit: true,
    skipLibCheck: true,
    paths: Object.fromEntries([...publicEntries()].map(([name, source]) => [name, [source]])),
  };
  const host = ts.createCompilerHost(options, true);
  const fileExists = host.fileExists.bind(host);
  const readFile = host.readFile.bind(host);
  const getSourceFile = host.getSourceFile.bind(host);
  host.fileExists = (name) => files.has(slash(name)) || fileExists(name);
  host.readFile = (name) => files.get(slash(name)) ?? readFile(name);
  host.getSourceFile = (name, version, ...rest) => {
    const text = files.get(slash(name));
    return text === undefined ? getSourceFile(name, version, ...rest) : ts.createSourceFile(name, text, version);
  };
  const program = ts.createProgram([...files.keys()], options, host);
  return blocks.map((block) => {
    const file = program.getSourceFile(blockFile(block));
    if (file === undefined) return ["the block was not compiled"];
    return [...program.getSyntacticDiagnostics(file), ...program.getSemanticDiagnostics(file)].map((diagnostic) => {
      const line = diagnostic.start === undefined ? 0 : file.getLineAndCharacterOfPosition(diagnostic.start).line;
      return `line ${line + 1}: ${ts.flattenDiagnosticMessageText(diagnostic.messageText, "\n")}`;
    });
  });
}

interface Run {
  logs: unknown[][];
  errors: unknown[][];
  exitCode: typeof process.exitCode;
}

/** Runs one example as a caller would, its imports of the package pointed at the sources, with `argv` after the
 *  script name. What it prints and its exit code are captured, then the process is left as it was. */
async function runExample(code: string, argv: readonly string[]): Promise<Run> {
  const entries = publicEntries();
  const source = code.replace(/from "([^"]+)"/g, (whole, name: string) => {
    const target = entries.get(name);
    return target === undefined ? whole : `from ${JSON.stringify(pathToFileURL(target).href)}`;
  });
  const dir = mkdtempSync(join(tmpdir(), "readme-example-"));
  const file = join(dir, "example.ts");
  writeFileSync(file, source);
  const logs: unknown[][] = [];
  const errors: unknown[][] = [];
  const log = vi.spyOn(console, "log").mockImplementation((...args: unknown[]) => void logs.push(args));
  const error = vi.spyOn(console, "error").mockImplementation((...args: unknown[]) => void errors.push(args));
  const { argv: savedArgv, exitCode: savedExitCode } = process;
  process.argv = [process.argv0, "read.js", ...argv];
  try {
    await import(pathToFileURL(file).href);
    return { logs, errors, exitCode: process.exitCode };
  } finally {
    process.argv = savedArgv;
    process.exitCode = savedExitCode;
    log.mockRestore();
    error.mockRestore();
    rmSync(dir, { recursive: true, force: true });
  }
}

const BLOCKS = codeBlocks(README);

describe("README examples", () => {
  let diagnostics: string[][] = [];
  beforeAll(() => {
    diagnostics = typeCheck(BLOCKS);
  }, 120_000);

  it(`finds the ${EXPECTED_BLOCKS} ts/js blocks of the README`, () => {
    expect(BLOCKS).toHaveLength(EXPECTED_BLOCKS);
  });

  it.each(BLOCKS.map((block) => [block.index, block.code.split("\n")[0], block] as const))(
    "block %i type-checks against the public entries (%s)",
    (index, firstLine, block) => {
      expect(diagnostics[block.index], `README block ${index} (${firstLine})`).toEqual([]);
    },
  );

  it("the versioning sentence says `0.x` exactly when the version is 0.x", () => {
    const section = README.split("\n## ").find((part) => part.startsWith("Versioning\n"));
    expect(section, "a `## Versioning` section").toBeDefined();
    expect(/`0\.x`/.test(section ?? ""), `version ${PACKAGE.version}`).toBe(PACKAGE.version.startsWith("0."));
  });
});

// ---- The run of the complete example, on fixtures of this repository ----

describe("README complete example, run", () => {
  const example = BLOCKS.find((block) => block.heading === RUN_HEADING);

  it("reads a Word document and prints its counts", async () => {
    const run = await runExample(example?.code ?? "", [join(ROOT, "fixtures/docx/07-Fiche-Contact.docx")]);
    expect(run.errors).toEqual([]);
    expect(run.exitCode).toBeUndefined();
    expect(run.logs.map((args) => String(args[0]))).toEqual([
      expect.stringMatching(/^blocks: [1-9]\d*$/),
      expect.stringMatching(/^notices: \d+$/),
    ]);
  });

  it("refuses a password-protected document, with its code and exit code 1", async () => {
    const run = await runExample(example?.code ?? "", [
      join(ROOT, "fixtures/docx/refuses/09-Fiche-Contact-Protegee.docx"),
    ]);
    expect(run.logs).toEqual([]);
    expect(run.errors).toEqual([["refused: DOCUMENT_PASSWORD_PROTECTED"]]);
    expect(run.exitCode).toBe(1);
  });
});
