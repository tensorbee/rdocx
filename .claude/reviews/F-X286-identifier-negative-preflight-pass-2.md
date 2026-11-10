# F-X286, identifier negative preflight, pass 2

**Reviewed**: Source16 affected cfgtest correction and its321-line recorder, against the immutable Source15 attempt. Source-only review. No generator, compiler, product import or runtime was executed.
**Verdict**: 0 remaining defects, 0 smells, 0 nitpicks within the affected pre-runtime scope.

## Preserved failure and correction

Pass1 is retained unchanged. Subsequent actual Source15 generation and build succeeded, but Normal exited101 at `qualification-carriers-source-15/after/crates/rdocx/src/document.rs:92626`. The control incorrectly required the lexical validator's `InvalidName(...)` wrapper inside a public setter panic that instead carried `Other(...)`. The same underlying mismatch was present. The first validation atomicity checkpoint was reached. Post-refusal atomicity, clone, final outputs and IdentifierParts execution were not reached. Neither case is qualified by that attempt.

The retained `native-nonxml-two-1/case-Normal.stderr.log` and `LOCAL_RECEIPT.json` corroborate this distinction. The Source15 producer remains incomplete, with actual generation0, build0, exact-list0 and Normal101. Its immutable producer SHA is `973967ea10c57512da934cb7f0181319d1725ee8f0f0731fabd00ee23377a771`. Its retained artifact SHA is `de882249cafcb4e469e529cdfab19d0dd0cb88bbc9028ffa4d3e7f770f8f6b9e`.

## Defects

None remaining in the reviewed correction.

## Smells

None found.

## Nitpicks

None found.

## Error identity and consumer review

Packet root: `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x286-codex/.claude/scratch/f-x286-private-mechanics/qualification-carriers-source-16/`. Native citations below refer to its `after/crates/rdocx/src/document.rs`. Other source citations refer to the authenticated private `source/` tree.

- Native `:92607` requires the typed `OxmlError::Xml` variant, then `quick_xml::Error::IllFormed(MismatchedEndTag)` with expected `w:p` and found `w:body`. An unrelated parser error cannot satisfy the pattern. `:92645` additionally requires the complete known cause string.
- The locked primary source `/Users/atulsharma/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/quick-xml-0.41.0/src/errors.rs:126` defines the actual tag fields. Its `:171` and `:288` define the mismatch and IllFormed Display wrappers. These agree with the sealed actual failure.
- `crates/oxml-core/src/xml.rs:156` maps that reader error to `XmlLexicalError::InvalidName`. Native `:92649` checks its exact Debug representation. `crates/oxml-core/src/error.rs:7` defines the typed XML Display wrapper, checked separately at Native `:92656`.
- `crates/rdocx/src/comments.rs:3696` inventories actual story parts and `:3739` invokes the real marker reader. Reconciliation at `:4136` propagates that cause. Native `:43323` supplies the public setter's actual expect prefix. `crates/rdocx/src/error.rs:61` defines Other. Native `:92660` requires the exact resulting public panic, without substring acceptance, stripping or normalization.
- Native `:92667` retains the complete typed/package/mandatory post-refusal atomicity assertion after those exact identity checks. Clone and raw package observations remain in the same order. The affected test patch changes no other carrier behavior, production function or comparator.

## Input, source and recorder assessment

All24 packet members match their declared lengths and hashes. All4419 actual private source hashes match SOURCE.json. Only Native document.rs differs from Source15. The TEST_ONLY.patch exactly reproduces that difference. Removing the full current insertion recovers the complete Source14 Native bytes. The other4418 prior files and other4415 Base files remain exact. The ordinary worker is clean, with all four owner files Base-identical.

All six files in REUSED_SUPPLEMENT_INPUTS.json were independently authenticated, including the three supplement files and actual failed producer, result manifest and local receipt. The retained subject has exactly11 unique ordered members, and every declared member length and hash matches. Its identity is `4f06e5be749a4ed486124757cab53e7cdd1ddaea2f6139deae15dd3907ff7964`. All14 original input hashes remain unchanged. This is actual post-failure custody, not a backdated pre-generation seal.

`nonxml_controller.py:74` binds the failed Source15 producer, result manifest and artifact. At84 it verifies the current source boundary against that actual compiled closure. At92 it admits the fixed expected six-file manifest before tool or child work. At200 it copies the three retained supplemental files and validates their original derivation, ordered membership and complete payload map. There is no generator invocation path.

The existing configuration and negative override checks remain at `nonxml_controller.py:110`. Before and after every child, `:162` checks source4419, original14, controller, reused manifest, all six retained inputs, supplement copies and any completed Normal baseline. At191 the actual child outcome and guards are persisted before first failure stops. At222 a fresh successful Cargo build must emit the single retained test artifact. At247 each fresh process must list exactly its selected case and then report one pass. Normal's assertions and collector must finish before IdentifierParts can launch.

At `nonxml_controller.py:282`, complete raw30 mandatory identifier records and exact checkpoint membership remain enforced. At304 each corresponding direct/live report, typed reader error and public refusal string must equal its actual Normal counterpart. At306 complete raw current ZIP bytes must match. The only sorting remains the previously declared unordered identifier collections. No error, package, XML or consumer wrapper is normalized.

## Authenticated pins

| Input | SHA-256 |
|---|---|
| MANIFEST.json | `17b744e12c59dc971389d4f993f0e4dcc0294a056f1763b78a638c5c488bd29f` |
| SOURCE.json | `05c50e1638cda8ed3a2751e69aece0fc59fd1dfbf147f4f609e52d77f2b010f1` |
| ACTUAL_PRIVATE.patch | `3acda926e244010db15dede6f74b112c1bb2bd056130e55d9a583bebceff8cf4` |
| TEST_ONLY.patch | `a81cdc43b8b875de233999a19df5f53736fd78a94cda89226422e58bf8ec3297` |
| nonxml_controller.py | `d715d58b9a7c75c89c901d39490c388cf6aee97d57c12aa6113920562b5db7cd` |
| REUSED_SUPPLEMENT_INPUTS.json | `b43e050db3c60a2f586935b2c0258eec7d8d8e7fdeeda75932e22c9457c15731` |

## Scope and pending evidence

Correctness, contract, panic classification, OOXML/error preservation, test discrimination and structure were checked for this affected correction. No additional issue was found. The correction preserves the actual malformed-input refusal rather than broadening accepted errors or changing public behavior.

Both Source16 cases remain unexecuted. The incomplete Normal case and never-executed IdentifierParts case still require actual fresh build, exact membership, semantic and collector outcomes under a separate Root lease. The retained supplement is schema-negative and earns no SDK-positive credit. Original failures remain intact.

OpeningModel source applicability remains narrow. FrameRead and genuine StylesUnserializable constructor gaps remain. LocalCell/NativeAll and BindingPieces/PythonAll remain unqualified. Full C1, public partial collection, transitive destructor, history, final composition, installed qualification, calibration and RSS debt remain. No HLD, product policy, Source allowance or final qualification changed.
