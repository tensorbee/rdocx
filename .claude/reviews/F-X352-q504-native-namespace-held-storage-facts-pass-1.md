# F-X352 Native namespace storage facts pass 1

Independent assessment of Root's `.claude/scratch/F-X352-q504-native-namespace-held-storage-facts-20261122/FACTS.md`, SHA256 `39e69fd2abc621fcc8cc713d5d6e18413a4d3f4ebc0efa09115bb8e646690b27`. The reviewer authored adjacent numeric-bridge, Document acquisition and raw-part work, not these namespace field/producer facts. Those adjacent artifacts are not independently certified here.

Read HND, full FACTS, PINS, MANIFEST and the cited ordinary Native document.rs. All three members and the sole4621396-byte input authenticate. ND below is `/private/tmp/s961-f352-model-acquisition-current1/crates/rdocx/src/document.rs`, SHA256 `6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87`. No recursive predecessor or other source domain was authenticated. No source/shared file changed, Cargo ran or target/helper/script/controller/generator/process evidence/held tree was used. Only this report was written.

## Findings

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

## Assessment

FACTS.md:5 correctly identifies four actual facade-owned Vec<(String,String)> fields at ND8416,8418,8420 and8495. They are distinct from the shared typed main/footnotes models. Equal namespace meaning or pair contents does not collapse their separate owned storage.

The producer trace at FACTS.md:7 is accurate. ND2851 document_namespace_scopes clones inherited scope separately from namespace_declarations output, clones root declarations where selected, and moves root/body/local-binding vectors through its Start and Empty body returns. ND30443-30445 moves those distinct results into the facade. This creates actual owned String storage, without a hidden shared namespace allocation.

FACTS.md:9 correctly preserves lexical declaration names. ND3257 selects exact xmlns or starts_with xmlns:, retains the original lexical name, decodes/normalizes the value through the existing producer, replaces an exact-name predecessor and pushes the pair. The inherited scope uses that same updater. ND43021 separately applies namespace_prefix when producing a different bare-prefix map. Acquisition would read the held Strings rather than repeat normalization or infer binding authority.

The footnotes path at FACTS.md:11 preserves the real old behavior. ND30292 resolves/borrows the actual target and applies root_namespace_declarations followed by transpose and absence default. ND3235 returns the first Start/Empty root's declarations and errors at EOF without a root. This is separate from typed footnotes parsing and does not invent a namespace member inside CT_Footnotes. The actual result moves into its facade field at ND30479.

FACTS.md:13-15 accurately separates staged copies from opening history. ND27848-27850 and27892 clone the four owned vectors, while model Arcs are shared independently. Parsed has its own namespace vectors at ND8551 onward, populated separately at ND8577 onward. It may describe opening state, not automatically current eligible storage. Its existence cannot justify another forest contribution or equality-based dedup of current owned vectors.

ND33160 genuinely consumes root/body declarations for writer shadow checks, but those uses do not select new MODEL eligibility. The bounded packet correctly leaves complete membership, checked initialization, API/provider, binding/Source authority and final acceptance unselected. This clean result applies to the four-field producer facts only and grants no source lease, component implementation or forest qualification. Review pass ends here.
