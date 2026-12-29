# rdocx-wasm

<p>
  <img src="https://raw.githubusercontent.com/tensorbee/rdocx/main/docs/assets/rdocx-logo.svg" alt="rdocx logo" width="80">
</p>

`@tensorbee-io/rdocx-wasm` runs the Rust `rdocx` DOCX engine in browsers,
bundlers, and Node.js through WebAssembly. Create or open `.docx` files from
`Uint8Array` bytes, edit paragraphs and tables, compare documents into tracked
redlines, accept or reject revisions, and export deterministic PDF, HTML, or
Markdown completely client-side without a server or Office runtime.

## Installation

```sh
npm install @tensorbee-io/rdocx-wasm
```

Requires Node.js 18+ or any modern browser or bundler with WebAssembly and ES
module support (Vite, webpack 5, Rollup, esbuild, Next.js, Deno).

## Capabilities

- Create a document or open complete DOCX bytes from `Uint8Array`.
- Add paragraphs, headings, bold paragraphs, and tables, extract text, count
  paragraphs, and replace literal placeholders.
- Compare two documents into non-mutating redline DOCX bytes (`run`, `word`, or
  `character` granularity, strict or best-effort) and accept or reject all
  tracked revisions.
- Export DOCX, deterministic PDF (accepted or tracked views, `plain`/`legal`/
  `word` revision styles, and optional caller-supplied font bytes), HTML, HTML
  fragments, and Markdown.
- Preserve unmodelled parts, relationships, and safe producer XML across byte
  round trips.

## Use it when

Install `@tensorbee-io/rdocx-wasm` from npm when you want browser, bundler, or
Node.js DOCX editing, redline comparison, and deterministic PDF/HTML/Markdown
export without native toolchain dependencies.

## Relationship

The wrapper owns a real `rdocx::Document` compiled to `wasm32-unknown-unknown`
and bundles deterministic open-licensed fonts for PDF output. The npm package
ships one `.wasm` binary with conditional `exports` (`./node.mjs` for Node.js
ESM and `./rdocx_wasm.js` for browsers and bundlers), while the Rust crate
stays `publish = false` on crates.io.

## Example

### Browser and bundlers (Vite, webpack, esbuild, plain ESM)

```javascript
import init, { WasmDocument } from "@tensorbee-io/rdocx-wasm";

await init();

const doc = new WasmDocument();
doc.addHeading("Quarterly Summary", 1);
doc.addParagraph("Prepared for {{client}}.");
doc.replacePlaceholder("{{client}}", "Acme Corp");
doc.addTable(2, 3);

const docxBytes = doc.toDocxBytes();
const pdfBytes = doc.toPdf();
const html = doc.toHtml();
const markdown = doc.toMarkdown();

doc.free();
```

### Node.js (ESM, Node 18+)

The Node entrypoint loads the bundled `.wasm` binary synchronously from disk.
Calling `await init()` is safe and idempotent in universal code, or you can
import `WasmDocument` directly:

```javascript
import { readFileSync, writeFileSync } from "node:fs";
import { WasmDocument } from "@tensorbee-io/rdocx-wasm";

const input = new Uint8Array(readFileSync("contract.docx"));
const doc = WasmDocument.fromBytes(input);

console.log(doc.paragraphCount(), doc.getText());
writeFileSync("contract.pdf", doc.toPdf());

doc.free();
```

### Comparing documents and rendering with caller fonts

```javascript
import init, { WasmDocument } from "@tensorbee-io/rdocx-wasm";

await init();

const original = WasmDocument.fromBytes(originalBytes);
const edited = WasmDocument.fromBytes(editedBytes);

const redlineBytes = original.compareToDocxBytes(
  edited,
  "Alice",
  "2026-12-25T00:00:00Z",
  "word",
  true,
);

const redline = WasmDocument.fromBytes(redlineBytes);
const trackedPdf = redline.toPdfWithOptions("tracked", "word", [
  ["Inter", interRegularTtfBytes],
]);
const acceptedCount = redline.acceptAllRevisions();

original.free();
edited.free();
redline.free();
```

## TypeScript API (`WasmDocument`)

All fallible methods throw a JavaScript `string` error message on failure. Call
`free()` when finished to release WebAssembly linear memory promptly.

| Method | Description |
|---|---|
| `new WasmDocument()` | Create a new empty DOCX document using standard Word package setup. |
| `WasmDocument.fromBytes(data: Uint8Array)` | Open an existing DOCX package from raw bytes. |
| `addParagraph(text: string): void` | Append a body paragraph with plain text. |
| `addHeading(text: string, level: number): void` | Append a heading paragraph (`level` clamped to `1..=6`). |
| `addBoldParagraph(text: string): void` | Append a paragraph with a single bold run. |
| `addTable(rows: number, cols: number): void` | Append an empty table with `rows` rows and `cols` columns. |
| `getText(): string` | Extract plain text from the document body. |
| `paragraphCount(): number` | Return the number of top-level body paragraphs. |
| `replacePlaceholder(placeholder: string, value: string): number` | Replace literal placeholder occurrences and return the replacement count. |
| `toDocxBytes(): Uint8Array` | Serialize the complete DOCX package, preserving unmodelled parts and safe XML. |
| `toPdf(): Uint8Array` | Render deterministic PDF using bundled fonts (accepted view). |
| `toPdfWithOptions(revisionView?, revisionStyle?, fonts?): Uint8Array` | Render PDF with `"accepted"` or `"tracked"` view, `"plain"`, `"legal"`, or `"word"` revision style, and up to 256 `[familyName, Uint8Array]` caller fonts. |
| `compareToDocxBytes(edited, author, timestamp, granularity?, bestEffort?): Uint8Array` | Compare this document against `edited` and return redline DOCX bytes without mutating either input. |
| `acceptAllRevisions(): number` | Accept all tracked revisions in place and return the count accepted. |
| `rejectAllRevisions(): number` | Reject all tracked revisions in place and return the count rejected. |
| `toHtml(): string` | Export a standalone HTML document. |
| `toHtmlFragment(): string` | Export body HTML without `<html>`/`<body>` wrappers. |
| `toMarkdown(): string` | Export Markdown text. |
| `free(): void` | Release the underlying WebAssembly instance memory. |

## Building from source

```sh
wasm-pack build --target web --scope tensorbee-io --release crates/rdocx-wasm --out-name rdocx_wasm --out-dir pkg
python3 scripts/sprint_workflow.py stage-npm-package rdocx pkg
```

The second command generates `node.mjs`, copies `README.md` and `LICENSE`, and
writes conditional `exports` into `pkg/package.json` for local Node.js and
browser consumption.
