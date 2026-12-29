# F-X544, Package the Word and PowerPoint WebAssembly bindings for npm

**Status**: completed
**Sprint**: S99.2
**Size**: M

## Spec reference

- `docs/hld/10-bindings-spec.md`, WASM package exports and packaging.
- `docs/hld/15-build-and-toolchain.md`, unified release workflow.

## Consumer map and acceptance

The npm consumers are the browser and bundler entrypoint, the Node ESM
entrypoint, and TypeScript consumers. The package includes the family WASM
binary and declarations. CI builds and installs the package and checks the
public exports. The unified release workflow validates the family versions,
attests the selected archive, and publishes it using trusted publishing.

Local consumer rehearsal covered both npm packages, Word PDF and redline
operations, and PowerPoint serialization. Final-source hosted packaging and
trusted publisher checks remain due. The implementation is integrated, and
F-X591 owns the release-version and publication preflight.

## HLD impact

- `docs/hld/02-scope-and-non-goals.md`
- `docs/hld/10-bindings-spec.md`
- `docs/hld/12-testing-strategy.md`
- `docs/hld/15-build-and-toolchain.md`

## Risk routing

WASM and release packaging require the target build, packaged import tests,
exact archive validation, confirmed npm scope ownership, and separate release
approval at the reviewed SHA.
