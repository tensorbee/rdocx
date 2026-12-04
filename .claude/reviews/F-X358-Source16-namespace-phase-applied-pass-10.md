# F-X358 namespace phase applied pass 10

**Reviewed**: frozen PREFIX14 namespace implementation against canonical881ac and the prior clean PREFIX6 boundary. Eleven source files differ from PREFIX6, with3522 added and543 removed unified-diff lines. The complete cumulative original-baseline packet contains twelve source files.

**Verdict**: 2 defects, 0 smells, 0 nitpicks. Q2277 concerns infallible new optional namespace clone storage. Q2278 concerns missing discriminating actual value-consumer controls. This is an independent applied source review, not a passing runtime gate or full F358 acceptance. No remediation occurred.

## Authenticated boundary

Read `.claude/scratch/F-X358-Source16-namespace-implementation-20261203/PREFIX14/HANDOVER.md` first,5309bytes SHA-256 `b27634f73ee8474c9665449a508d5fdf230dea5e931e0c1b3040be85c22cfa0d`. Independently authenticated all67 actual repository-relative array members. The14716-byte manifest SHA-256 is `fe716c4838d02367a0bd221806cc77b0a3a675909e61f6137332a0d9cd36b983`.

All T citations below expand to `.claude/scratch/F-X358-Source16-namespace-implementation-20261203/PREFIX14/text.FINAL.rs`. CC citations expand to the same directory's `content_control.FINAL.rs`. K citations expand to its `canonical.md`,1973262bytes SHA-256 `881ac4c9d01e8da5e6b69c53c58e19f9481c29558d821c3dca76e669dda0dbb7`. Other short source names refer to that same immutable PREFIX14 directory. No moving worker source was reviewed.

Read the canonical microscope command, applicable workflow, canonical namespace acquisition/representation/API, shared value-policy bridge, Q2253/Q2254 accounting and adopted SDT revision2 clauses. Reused the unaffected prior pass9 fixture assessment. The prior support census and the later concrete four-block reachability proof are inputs, not independent applied acceptance. Applicable HLD source/publisher preservation, unknown/default context, Ruby typed boundary/layout and binding transaction contracts remain controlling. Their broader F358 updates and final evidence are still due.

Independently reconstructed every complete cumulative forward and inverse diff in memory against its actual before/final pair. All twelve matched both ways. The separate13B-to14 text delta and inverse also matched exactly. Independently located and hashed every complete body named in OLD66-BODIES-BYTEEXACT.json, across text and content_control, and matched each byte block to13B. All66 complete bodies are preserved. The new67th body is additive. Those static checks do not claim that any body executed.

## Defects

### Q-S961-INT-2277, new optional namespace clone vectors allocate infallibly

Primary source: `.claude/scratch/F-X358-Source16-namespace-implementation-20261203/PREFIX14/text.FINAL.rs:118` and `:144`. RetainedNamespace derives Clone with a Pieces(Vec) variant, and its explicit publication clone first executes self.clone. The new optional vector therefore uses infallible Vec clone allocation before its later accounting. RetainedNamespace is also cloned through the real FieldSource strong-COW frontier at T:17882. T:106 copies this same optional enum in CapturedWordRaw::from_retained, reached by the existing inline projection at T:25139.

This is a supported populated state. The genuine part-reader fixture at T:82305 constructs five physical Pieces through the actual header/paragraph parser at T:82317-82333. Its real strong sibling is created at T:82344 and the actual COW operation runs at T:82355. Weak-only and unique paths are distinguished independently. This finding is not based on a manually fabricated namespace enum or an assertion that a runtime allocation failure has been observed.

The replay counterpart has the same causal gap. `.claude/scratch/F-X358-Source16-namespace-implementation-20261203/PREFIX14/text.FINAL.rs:376` derives Clone for NamespaceReplayReplacement, whose pieces is another optional Vec. Its explicit publication clone uses Vec::with_capacity at T:406. A pending SDT edit owns that receipt at CC:1325-1328. The ordinary staged setter clones its existing candidate at CC:1447, and the publication snapshot explicitly clones the receipt at CC:5588. The genuine shared SDT setter control reaches a nonempty pending receipt at CC:4372-4377. The genuine changed producer control also invokes the publication receipt clone at T:81912.

The contract requires all optional growing storage to be fallible and optional detail loss to remain invalid/pending with old Results, bytes and error priority retained, K:11125-11127. A try_reserve used for a different destination does not cover these Vec clone/with_capacity allocations. Accounting after the clone cannot handle its allocation failure. A new metadata allocation failure can therefore escape the selected optional-failure path rather than leave unavailable proof while the existing substantive operation keeps its prescribed behavior.

Recommendation: make the newly added namespace vector copies fallible at their actual clone frontiers, retaining Invalid/pending on failure and truthful reached work, initialized rows, exposed capacity and copied handles. Keep the existing old source/model byte cloning and source-Arc behavior separate. Do not replace an old semantic Result, add a global allocator handler or derive success from an empty failed vector. Cover ordinary strong COW, explicit publication clone and pending receipt clone through their genuine existing owners. Preserve Weak-only move and unique no-clone behavior. This is distinct from Q2254's unused Weak census and actual strong-census visit charging.

### Q-S961-INT-2278, actual MC/xsi value qualification lacks its refusal discriminator

Primary test source: `.claude/scratch/F-X358-Source16-namespace-implementation-20261203/PREFIX14/text.FINAL.rs:82502`. The new actual-consumer body builds a genuine shared retained cohort with value-only MC/xsi dependencies at T:82503-82508. Its only destination scope is the matching original x/default scope at T:82522. Both Source and Publication execute that same healthy scope at T:82523-82533. The later negative at T:82535-82546 concerns a legacy Unknown Word/default source and its complete partner, not a known value-only dependency mismatch.

The actual new rule is T:35679-35685, after copied attribute-name and byte correspondence. Removing or ignoring its known-value dependency loop can preserve the matching-context positives, helper extraction tests and the separate legacy Unknown refusal. The current body therefore does not discriminate that concrete wrong implementation. The maintained external client tests the public extraction helper and cumulative counters, not this retained source/destination consumer.

The adopted contract explicitly requires genuine retained Source refusal under a changed value-only prefix/default, contrasted with Publication's actual covering declaration/receipt and compatible local declarations, K:10988-10996. These are requirements of this namespace increment. They are not the separately deferred full-provider or current/read acceptance campaign. Existing value-bearing old controls at T:60642, T:60760 and T:60805 exercise raw/root writer behavior. They do not assert this new collected retained-proof Source mismatch versus Publication closure law. The existing generated Source/Publication tape control at T:79654 covers a foreign QName in an attribute name and actual declaration transport, not value-only x/default refusal.

The supported trigger is already available from T:82503-82508: retain that actual original shared cohort and its source-held x binding, then use a real changed destination x while preserving Word, MC and xsi names. Keep the old writer's actual successful byte/map outcome and require the collected Source proof to refuse. Its Publication partner must use the real planner's declaration and receipt, not a fabricated Source frame. Contrast a copied local declaration covering the value, the same declaration on an unrelated sibling, and an actually unused changed prefix. An unprefixed xsi value needs the independent default/reset comparison, with MC bare QName behavior remaining separate.

Recommendation: add these discriminating cases through the existing actual retained writer/receipt route. Preserve every existing fixture, assertion, expected byte/map and refusal tail. Pair meaningful positives with the known-context negatives so wholesale context omission or conservative all-bindings equality cannot pass. Assert the reached optional failure and old byte/error behavior independently. No helper-only dependency extraction, invented receipt, manufactured Source hold or unrun success claim discharges this requirement. This finding reports a concrete validation gap, not a claimed runtime reproduction of a production miscomparison.

## Other aspects examined

### Physical acquisition, source domains and lifecycle

The seven public consumed-owner methods use the actual supplied resolver and their existing preservation cores. Actual acquisition at T:956 clones and pops the genuine resolver once, decodes actual active values and compares opening/context instead of reconstructing hidden ancestry from semantic aliases. Closed, open, Unknown, Invalid, fixed xml and default reset remain distinct. Real original part readers retain their lexical wrapper stack separately from semantic dispatch prefixes. The new frame invalidity remains sticky without replacing a later old parser error. Controls at T:81685 and T:81735 distinguish old reader errors and visible construction work from opaque dependency storage.

RetainedNamespace storage is value metadata, not Source authority. StoredScope borrows the exact encoded dictionary when it matches. Pieces retain selected component frames through actual assembly, group, detach and repeated shell copies. Ordinary Field clone remains source-Arc sharing. The Q2254 repair at T:17878-17915 avoids a populated-row census for Weak-only moves and bills actual strong vector/census and handle operations separately. The real populated control at T:82305 distinguishes unique, Weak, strong, repeated unique, a fresh shared frontier and reached overflow. This aspect found no additional census defect, while Q2277 still blocks clone failure completeness.

### Existing readers and actual replay ownership

The added borrowed replay follows actual captured input cuts and same-Reader coordinates. Synthetic paragraph prefixes use their real lengths. The component-root field at T:367 and the actual interior-cut decision at T:748 preserve Q2272's original lexical ancestor/reset behavior. The genuine nested reader control at T:82219 compares child source parents under real inner shadow and default reset.

The four block SDT calls remain legitimate None for the current replacement-replay entry domain. Both Field replay roots reach CT_P through existing synthetic paragraphs, whose typed control call fixes owner Inline. Recursive SDT preserves that owner and the actual owns gate captures p/tbl/tr/tc raw before those four helper calls. Setter replay accepts existing run/simpleField input. Revision branches return through run or paragraph constructors, and Ruby admits run children. Original block/part callers are independently real but begin with replay None. This is the pinned caller proof, not a claim that block methods are globally unreachable or permission to waive a later new block replay consumer.

### Actual output, stage identity and failure order

Requested source-replacement and detach producers register their real Ordinary FieldXmlRecord and Writer only on Some branches. Old None keeps its existing Vec writer. Namespace copy lookup checks the registered actual Writer before consulting a source dictionary. Successful bytes are written before position/count observation. Child stages finalize before parent append, replacement or splice. Missing handback makes proof unavailable. Temporary comparison publication at T:38150 suspends the channel and restores it on Result and unwind.

The new retained-root owned materialization observes actual Transport, literal and escaped writes in the same old producer. Its Word override counterpart observes the actual prefix/declaration/suffix appends. T:11921 onwards binds the concrete temporary Vec and only updates the parent copy operation after the original produced-buffer prerequisites. The new control at T:81920 checks real owned Publication, ordinary override, mapped override and final streaming, complete Copy/Generated partition and source-held URI values. Its late old map error is independently asserted alongside optional overflow at T:81985-82010. None performs no additional target/source/ledger lookup in that materialization seam. No additional source allowance or second serialization is selected.

The stage controls at T:82014 exercise both existing sink configurations, real child append and later splice, successful positions, wrong targets, old error and caught unwind, missing handback and inactive comparison writers. Co-owned SDT edit bytes and receipt preserve logical equality and staged receiver commit. Source-held root/content DATA does not claim final destination placement.

### Shared policy, compatibility and evidence limits

The public NamespaceValueWork uses the exact five borrowed fields and the single existing root_attribute_value_prefixes policy. Its None behavior and old production callers stay separate from selected Some work. Known attribute namespace is established before the value policy, and the substantive consumer is the existing emitted grammar pass at T:35704, called after the real writer in T:36045. Copy/generated declaration correspondence and old grammar/map/copy error priority are retained. Counter/partial-row controls exist, but Q2278's missing actual mismatch cases remain necessary.

The external client is the exact adopted additive4549-byte source SHA-256 `58e011d302ed95b9f4d150ec778ce29e757ea0e7919669b38c270e2c962c22b4`. Its original seven owner calls are retained. Compilation/link/runtime is still pending. No old metadata-only companion result is promoted to this client or source epoch.

No new trait, generic framework, module, parser, Reader, Writer adapter or public API beyond the adopted seven methods and shared helper/view was found in this increment. The concrete metadata owners reduce transport ambiguity. No additional structural smell or taste nit is reported.

## Required handback

Root registers/adopts Q2277 and Q2278, then enters a separate normal remediation phase. Preserve this exact candidate and all prior evidence. A genuinely different affected applied pass must inspect the repair. The67 original complete bodies, any added discriminators and maintained public client then require the separately granted Root-owned compiler and actual linked execution. No full-suite, oracle, metadata or final gate was executed in this pass.

Full F358 current/read comparison, each owner hold, final destination, provider, complete resource/import/COW measurements, HLD/API, three-host SemVer/F321, final F286 and sprint obligations remain explicit. This review neither marks F358 complete nor turns its honest future integration debt into additional manufactured defects.

## Counts and execution boundary

- Defects: 2, Q-S961-INT-2277 and Q-S961-INT-2278.
- Smells: 0.
- Nitpicks: 0.

No source, progress, canonical, runtime, Cargo, formatter, target, process, controller, held-tree or stopped-task action occurred. Only this review report was written. END.
