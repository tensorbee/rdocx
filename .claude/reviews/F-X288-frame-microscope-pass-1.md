# F-X288, frame implementation microscope, pass 1

**Reviewed**: frozen working candidate in `rdocx-s961-f-x288-codex`, Base `066b2932db2802709a65008e5ccfd7823567eb62`. Seven tracked paths,967 insertions and37 deletions. This includes the adopted plan copy, three existing Rust files and exactly HLD03/08/12. The implementer did not perform this independent review.

**Verdict**:1 defect,0 smells,0 nitpicks. The defect concerns a missing test discriminator. No production logic defect was found in the inspected source. This is a source-only review, with no compile, test, render, native action or extraction executed.

## Defects

### D1, the prepared automatic frame-height fallback case never runs

`/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x288-codex/crates/rdocx-layout/src/engine.rs:33149`

The negative matrix iterates a fixed case list that omits `rule`, although its match contains the intended `h_rule = Some("auto")` mutation at33190. Consequently that otherwise qualifying real-produced frame never tests the automatic-height fallback. The listed `line` case removes the paragraph's exact-height fact instead, so it cannot distinguish a classifier that incorrectly accepts an automatic frame with an exact paragraph. The retained older automatic/atLeast controls at33609 and33614 also have other disqualifying properties, including alignment or missing declared height. They do not isolate this boundary.

The adopted contract explicitly retains the auto/nonexact branch as an unchanged negative in `.claude/plans/F-X288-design.md:360` and requires nonexact dimensions to exercise fallback at363. The matrix already prepares the correct distinct mutation, but its roster must actually reach it. This finding does not assert that the present production predicate is wrong. Its exact-rule check is present in `crates/rdocx-layout/src/paginator.rs:7093`.

## Smells

Zero.

## Nitpicks

Zero.

## Not found

- **Correctness**: zero additional findings. The exhaustive frame-property predicate and complete shaped-group checks precede all three selected policies. Each paragraph carries its own resolved scalar. The existing group-height expression is shared without changing its arithmetic. Placement stores one final rectangle and copies its wrap value to the applicable inventories. All three locate calls receive the actual footer argument.
- **Contract**: zero additional findings. The selected bottom-overflow minimum is the expressly adopted finite policy, not a claimed Word law. Every present anchor lock declines admission. Existing fallback remains available. Original source fonts, offsets, seven cases and0.5pt criteria are retained. HLD03/08/12 describe current intended behavior while retaining unqualified native status.
- **Panics**: zero findings. New classification checks empty groups and equal slice lengths before pairing data. New numeric admission checks preserve finite dimensions and supported content. Existing group slices and prepared-placement expectations remain backed by the engine's adjacent complete-property grouping. No unsafe code or new untrusted indexing path was introduced.
- **OOXML**: zero findings. No parser, serializer, namespace resolver or package mutation changes. Namespace-declaration extras remain preserved metadata rather than source authority. The real-reader false/unknown collision is explicitly tested as the same typed value, with every present value on the old path.
- **Tests**: no additional findings beyond D1. The three semantic bodies and their helper are byte-identical in the predecessor and candidate. They use existing layout APIs and inspect actual positioned output before their intended assertions. Additive classifier checks are separate. Retained rotated controls keep their numerical assertions. Same-owner controls compare held results, reused/cold engines and actual XML reparsing, without claiming full public save/reopen qualification.
- **Structure**: zero findings. The concrete private enum has two actual producers with distinct authorities. The predicate and content-height helper perform substantive work in existing files. No public signature, module, dependency, trait, generic algorithm or cache family was added. Existing retained-byte accounting includes the inline semantics size.

The inspected routes include `engine.rs:15438`, `engine.rs:15531`, `engine.rs:15260`, `engine.rs:4443`, `paginator.rs:464`, `paginator.rs:630`, `paginator.rs:5699`, `paginator.rs:7050`, `paginator.rs:7279` and `block.rs:1647` in the frozen worker. The existing32-state solver, actual reflow, context/font/notes cache gates and transactional publication remain in place. The classifier is shared by placement and frame paint rather than duplicated.

## Authenticated boundary

Packet: `/private/tmp/rdocx-s961-f288-production-implementation-1`.

- MANIFEST SHA256 `86081160e6f110f8bc9958020cb7dd8fe4615184a38a68b107faf61ca10c85ef`. All ten declared members matched their exact sizes and hashes.
- SOURCE_INPUTS SHA256 `a77a760fbb437c3018e25d99e4bef6b38303e26ae948f7c027737ae83bfde32e`. All4,440 candidate files and all4,440 predecessor files matched. The immutable archive's4,440 blobs independently matched the actual Base Git tree. Exactly the declared seven candidate paths differ, with4,433 unchanged. The predecessor differs only by the appended engine controls.
- INCREMENT SHA256 `8a7f5202229ec91aa28be19faed7f4433105f5274a624323f1af65d480803fc5` matched the actual complete working diff.
- Approved plan SHA256 `915a64469d6ec00269a9c027457a2f33fe96f0ff7696bcf4ce26114eb943bb33` and independent contract pass2 SHA256 `2e041e99a183936361a1d405535963b91108cee3a1f5b445cc8bfd45703b8030` matched their live pinned files.
- Rust source hashes: block `94ce6f9b6144a71c7040ea69b5ec9d2cbcfaf0ccaa91d3aa205b56aeca9ee43a`, engine `01671fc33b23ea4f1c7f87c5b07f9af61173a43c416d0e8db2917225d91d376c`, paginator `5c2b6b51d6c447c666d35e26745fc4b74888f0288a93d191376fe244d3ae3ece`.

## Evidence limits and final debt

The candidate is type/runtime-unproved. The prepared predecessor3, candidate21, check and lint phases are unexecuted. No actual new RED or GREEN is inferred from source assertions, rustfmt parsing or this review. The separate controller preflight records its own findings.

A1/A2 original absolute native edges, A3 bounded affected native placement, A4 applicable unaffected controls, A5 actual public held/fresh/save/reopen and selected variants, and A6 integrated refusal/resource/hash evidence remain due. The original seven failures, unexplained native-0.08pt response residual, exact0.5pt limits, font qualification, source preservation, schema, installed consumers and final composed gates remain unchanged. No completion or provider acceptance follows.
