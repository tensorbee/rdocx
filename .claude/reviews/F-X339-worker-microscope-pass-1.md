# F-X339 worker microscope pass 1

Reviewed the working diff on `work/f-x339-codex`, Base `113ed678a30f3c9d7ad3409877e27269637e0b96`. The unstaged diff is `fc9eca36ac9ea48182421feecf8d8661448823adf48e3dd9e780be74abad93d2`. It changes seven files with 6,870 additions and 774 deletions.

**Verdict** 2 defects, 1 smell, 0 nitpicks.

## Defects

### D1. Superseded assembly copy remains on disk

`/private/tmp/s962-f339-claimed-scope/template.rs:1` is a 594,203-byte assembly copy that compares byte for byte with the actual worker file. The worker candidate and the retained site-range patch already preserve its contents. The current build uses the worker source and its source manifest. No process has the assembly copy open, and the plan and receipt runner do not reference it. Remove this duplicate. Retain the patch, active build artifacts, logs and evidence manifests.

### D2. HLD omits how a retained original chooses among in-loop references

`docs/hld/10-bindings-spec.md:3330` specifies original-note behavior for an outside reference. The rule that follows applies to references within one import. It leaves the original-note case with only in-loop references unspecified. The approved HLD impact at `.claude/plans/F-X339-design.md:503` requires a retained original to choose its own closest original reference, independently of the deferral chosen for each copied note. State that rule and its physical tie order explicitly. The working routing distinguishes the two cases at `crates/rdocx/src/template.rs:5521` and `crates/rdocx/src/template.rs:5683`.

## Smells

### S1. Alias slot lookup still scans the full paired inventory for each structural item

The position partition at `crates/rdocx/src/template.rs:5059` eliminates the previous full occurrence-list scan for each child. The alias lookup at `crates/rdocx/src/template.rs:5051` still linearly searches all slots before every item and child range lookup at `:5107` and `:5126`. The paired text-box producer emits one row per checked structural slot at `crates/rdocx/src/document.rs:28659` and fills its counterpart ranges at `:28706`. A paired text box with N note-bearing paragraphs therefore incurs a quadratic number of primary-range comparisons even when each query finds only one matched occurrence. Index the existing inventory once by exact primary range. Preserve range membership and the physical alias order already maintained by the checked producer.

## Nitpicks

None.

## Other aspects and evidence

- Correctness and contract. Reviewed actual original and copied note identities, namespace-qualified observation, closest and earliest route selection, static cycles, opaque comment anchors, copied story and note drain, and all-owner formatter preflight. The original graph skips unusable reference IDs and preserves explicit signed IDs. The actual selected import retains the old strict reader. The earlier-note priority and real reached refusal have separate positive and negative evidence.
- Panics and OOXML. The new partition uses monotone physical positions from the checked XML reader and half-open ranges. Its subslices follow the two partition points. Reviewed child and alias range membership, paired branch topology, normal versus special notes, and the generated companion and callback owner checks. No additional concrete finding here.
- Tests. Independently verified the private predecessor's 208-selector receipt `d3f91f677c1ffe28803e47e927345383526517b31a696b4065b10bf2da01b576`, matching source manifest and strict Clippy receipt `fda22111fd6291e300f2b5ecb52e73a69b71aca3f6d4896a0ff60597f31e6af5`. The predecessor covers the prior raw ID and error priority findings, authored continuation payload, custom note parts, active and static graph cases, nested opaque Endnote cases and physical companion paths. Those artifacts precede the working partition change. The exact worker rerun, claim-Base semantic comparison and applicable restored-source mutations remain pending under the approved plan. Final workspace, installed bindings, hash and applicable document oracles belong to the integrated gate. Historical counts of 32 original and 17 later cases retain their separate attribution under the user's authorization to rebuild the missing fixtures.
- Structure and hygiene. Existing test entrypoints and public APIs remain in use. The working diff contains no new module, public binding or workflow artifact. No untracked worker files, generated samples or whitespace defects were present. Active private source and runtime evidence remain in use. The review made no product changes and ran no Cargo commands.
