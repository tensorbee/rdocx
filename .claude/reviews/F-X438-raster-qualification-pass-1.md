# F-X438, raster qualification, pass 1

**Reviewed**: working diff on `f0d779d639debb0a7f90ef104b1e71858116fc97`, 2 files, 30 additions and 17 deletions
**Verdict**: 0 defects, 0 smells, 0 nitpicks

## Acceptance

- A1 and A2. The stated RGB layout, white matte and bounds correspond to
  `crates/oxml-pdf/src/raster.rs:117` and the controls at
  `crates/oxml-pdf/src/raster.rs:3312` and `crates/oxml-pdf/src/raster.rs:3412`.
  Those controls passed individually on the worker. The second fixture
  page and the PNG decoder provide a distinct row-order and pixel comparator.
- A3. The independent painted rectangle and rotated gradient tests passed
  on the reviewed baseline with Poppler 26.01.0. The final integrated rerun
  remains due.
- A4. Inspected the retained private probe source and verified the observed
  child exits, both executable digests, the two pages and two DPIs, and the
  complete alternating pair sequences. The probe constructs the layout
  outside the measurement loop, checks equality during warmup, and consumes
  both outputs. The allocation and timing lanes have separate binaries.
  The review retains no measurements in tracked files.

## Not found

No correctness, HLD contract, test discrimination, structure or hygiene
findings. The released API and existing test entry points are unchanged.
Private evidence is retained outside the worker for the active sprint gate.
Final WASM, Poppler and deterministic hash qualification remains pending.
