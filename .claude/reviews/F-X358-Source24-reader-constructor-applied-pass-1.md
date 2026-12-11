# F-X358 Source24 interim reader and constructor applied pass 1

Disposition: 1 defect, 0 smells, 0 nitpicks in the checkpoint6 increment. This is an interim immutable-source audit, not whole Source24 approval, a type-check result or completed provider qualification.

## Authenticated boundary

Read checkpoint6 HANDOVER first, 7671 bytes, SHA-256 `7f78fd853cbe77416e450810da04678b317fc4d4329cbbfe0683901447a7f910`. The actual MANIFEST.json schema is a top-level array of 33 path/bytes/hash objects. All members authenticate against SHA-256 `3ceffd712a07d9fe59651e19893d2111489f7d6378c4c5fa5903dbb1d11bbccc`. No array-versus-flat assumption was used to bypass authentication.

Frozen text.rs is 3184986 bytes, SHA-256 `dcfe60318ef4dd14b7a2b67cc66851343d4ee835dbafb494aefcf58f15d0984f`. Progress is 116130 bytes, SHA-256 `d668a0d7250d0eb1fca66b390539c090b785da7d24123961b2bbea2b75caa839`. The operative canonical contract is 1827351 bytes, SHA-256 `e4b1917e9171e701a9de476734cee9407fb7fb6fd254deeb54ed89d3634bf1c6`.

Read the complete check5-to-check6 diff, its actual frozen source definitions/callers and eighteen named source-only controls, against adopted crop4.7/Q2132 and work/fixture4.8/4.9/4.10. Source23-to-current maps and broader implementation remain custody/context. No mutable worker source, target, compiler controller or runtime result was inspected. All source citations below are under `.claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT6/SOURCE/`.

## Defect

### D1. The substantive six-vector copy core omits the adopted element-visit accounting

The new WordSourceMap clone/account core at `.claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT6/SOURCE/crates/rdocx-oxml/src/document.rs:893` clones each of the six actual vectors and invokes publication_vector once per vector at lines 895 through 907. It measures actual initialized bytes and completed destination capacity and counts the real publication/window Weak copies. However publication_vector at `.claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT6/SOURCE/crates/rdocx-oxml/src/text.rs:6560` adds exactly one range_visit at line 6561, regardless of length. There is no element-visit charge elsewhere in that clone core.

Adopted revision4.8 explicitly requires both the actual vector and element visits through range_visits at `.claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT6/canonical.md:9975`. Revision4.9 changes the impossible all-six-nonempty fixture conjunction, not that work definition. The new arithmetic test fixes publication_vector(3,5,7) to visits1 at `.claude/scratch/F-X358-implementation-source24-20261202/INTERFACE-CHECKPOINT6/SOURCE/crates/rdocx-oxml/src/text.rs:75564` and line 75568, thereby retaining the omission rather than discriminating it. Its merge/overflow tail also expects the same undercount at line 75588.

Account the real initialized element visits alongside each completed vector visit using checked existing work arithmetic. Do not introduce a replay clone or a second payload traversal solely to account for them. Update the independent zero/one/many formula and merge/overflow expectations to distinguish vector visits from copied elements, retaining exact payload/capacity/Weak semantics and ordinary Clone/None behavior. This is a concrete defect in the implemented substantive core even though its eventual genuine snapshot/forwarding seats remain explicitly unfinished. It is not a finding that those open integration seats have not yet been connected.

## Other reviewed increment behavior

The reader captures Start property facts after successful old paired parsing, preserves later Empty encounters separately, and retains the actual final paired-source selection and typed snapshot. The raw-slot bag distinguishes genuine child intervals from synthetic metadata None slots, and token-to-content associations are captured at the actual content push. Old parse Results remain the deciding construction frontier, with reached work merged outside the result closure. The new controls distinguish paired/Empty order, paired-empty Some from None and an old malformed-property failure.

Complex fields now use the same-read canonical physical inventory rather than optional legacy source transcripts. Begin/Separate/End consume their actual raw-slot indices. Field rows reference physical runs numerically and keep only their own selected result-token indices. Nested instruction rows travel with the actual nested Field through numeric grammar occurrences into real argument/switch destinations. Closed cached children retain actual constructor positions. The shared PRE/MID/POST two-Field control uses one physical run with distinct marker/token ownership and outside-inclusive envelopes, rather than identifying Fields by equal source or display.

Actual group and splitter pushes bind root logical indices at their existing publication seats. Right-to-left splices retain actual removed/inserted totals and perform one final row rebase. Append adds the actual child physical-inventory base. Three revision retirement consumers now use a checked retained-slot map and mark unavailable metadata on missing references rather than silently accepting a stale numeric reference. These operations do not grant Source identity or turn physical equality into authority.

Existing paragraph/control/hyperlink writer branches retain full actual container indices and restore publication path prefixes before returning each old Result. The new separate publication payload/Arc/Weak units use the existing checked merge and stay distinct from property-snapshot units. D1 concerns their omitted element visits, not hidden allocator overhead or shared backing payload.

The eighteen selectors remain authored/unrun. They cover actual parser facts and physical slots, constructor association, checked units, retained property payload/capacity and real clone/handle/scratch contrasts. Their presence is not compilation or semantic evidence. The generic arithmetic control is specifically affected by D1. The independent graph/source-role positives still require their real approved construction and execution.

## Explicit unfinished boundary

The packet openly identifies ordered-paragraph/postorder pending remapping, deferred/control read transport, parent crop/shell/assembly, dedicated/stored sidecars, final physical/logical pairing, genuine old-source/fact/map holds and revalidation, strict current/source predicate and whole prior Ruby alias state as unfinished. I do not report their mere pending status as manufactured defects. Nothing in this review certifies that unfinished graph or permits provider completion.

G1 still requires genuine direct initial admission with actual retained registry/facts and drained tapes. G2/G3/G4 remain separate genuine producer-specific controls. No single retained entry is required to have all six vectors nonempty, and no fabricated origin, extra tape snapshot or new getter is authorized. Existing source-role refusal, old errors, handback, LOCAL and final gates remain binding.

No Rust compile, runtime, formatter, target or executable action was performed. Root's queued check may establish only its actual type outcome when ended. This report makes no assumption about that outcome and does not count an unused substantive helper as end-to-end accounting success.

## Counts

- Defects: 1.
- Smells: 0.
- Nitpicks: 0.

The interim review ends here and returns disposition, remediation and execution authority to INT.
