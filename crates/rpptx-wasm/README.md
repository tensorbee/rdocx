# rpptx-wasm

`@tensorbee-io/rpptx-wasm` runs the Rust `rpptx` PPTX engine in browsers,
bundlers, and Node.js through WebAssembly. Create PowerPoint (`.pptx`) decks
from the bundled template, open existing packages from `Uint8Array` bytes,
inspect slide counts, add slides by layout, and serialize complete packages
preserving relationships and safe unmodelled XML without a server.

## Installation

```sh
npm install @tensorbee-io/rpptx-wasm
```

Requires Node.js 18+ or any modern browser or bundler with WebAssembly and ES
module support (Vite, webpack 5, Rollup, esbuild, Next.js, Deno).

## Capabilities

- Create a presentation from the bundled template or open existing PPTX bytes.
- Serialize the complete package and inspect slide counts in presentation order.
- Add slides from existing master layout indexes.
- Keep rendering and bundled fonts out of the default npm profile so the
  gzipped WebAssembly binary stays compact (under 1 MB).
- Add optional deterministic PDF export (`toPdf()`) when building locally with
  the `render` feature enabled.
- Preserve relationship-backed parts and safe unmodelled XML across byte round
  trips.

## Use it when

Install `@tensorbee-io/rpptx-wasm` from npm when you want compact browser,
bundler, or Node.js PPTX creation, slide authoring, and lossless package round
trips without native toolchain dependencies.

## Relationship

The wrapper owns a real `rpptx::Presentation` compiled to
`wasm32-unknown-unknown`. Its default profile excludes rendering, while the
optional `render` feature adds the shared renderer and bundled fonts. The npm
package ships one `.wasm` binary with conditional `exports` (`./node.mjs` for
Node.js ESM and `./rpptx_wasm.js` for browsers and bundlers), while the Rust
crate stays `publish = false` on crates.io.

## Example

### Browser and bundlers (Vite, webpack, esbuild, plain ESM)

```javascript
import init, { WasmPresentation } from "@tensorbee-io/rpptx-wasm";

await init();

const deck = new WasmPresentation();
deck.addSlide(0);
console.log(deck.slideCount());

const bytes = deck.toBytes();
deck.free();
```

### Node.js (ESM, Node 18+)

The Node entrypoint loads the bundled `.wasm` binary synchronously from disk.
Calling `await init()` is safe and idempotent in universal code, or you can
import `WasmPresentation` directly:

```javascript
import { readFileSync, writeFileSync } from "node:fs";
import { WasmPresentation } from "@tensorbee-io/rpptx-wasm";

const input = new Uint8Array(readFileSync("deck.pptx"));
const deck = WasmPresentation.fromBytes(input);

deck.addSlide(0);
console.log(deck.slideCount());
writeFileSync("updated.pptx", deck.toBytes());

deck.free();
```

## TypeScript API (`WasmPresentation`)

All fallible methods throw a JavaScript `string` error message on failure. Call
`free()` when finished to release WebAssembly linear memory promptly.

| Method | Description |
|---|---|
| `new WasmPresentation()` | Create a new presentation from the bundled default PPTX template. |
| `WasmPresentation.fromBytes(data: Uint8Array)` | Open an existing PPTX package from raw bytes. |
| `slideCount(): number` | Return the number of slides in presentation order. |
| `addSlide(layoutIndex: number): void` | Append a slide using a zero-based layout index from the presentation master. |
| `toBytes(): Uint8Array` | Serialize the complete PPTX package, preserving relationships and safe unmodelled XML. |
| `free(): void` | Release the underlying WebAssembly instance memory. |

### Optional deterministic PDF rendering

Build locally with `--features render` to add `deck.toPdf(): Uint8Array`:

```sh
wasm-pack build --target web --scope tensorbee-io --release crates/rpptx-wasm --out-name rpptx_wasm -- --features render
```

## Building from source

```sh
wasm-pack build --target web --scope tensorbee-io --release crates/rpptx-wasm --out-name rpptx_wasm --out-dir pkg
python3 scripts/sprint_workflow.py stage-npm-package rpptx pkg
```

The second command generates `node.mjs`, copies `README.md` and `LICENSE`, and
writes conditional `exports` into `pkg/package.json` for local Node.js and
browser consumption.
