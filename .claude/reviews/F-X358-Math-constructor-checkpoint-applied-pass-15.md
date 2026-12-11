# F-X358 Math constructor checkpoint, applied pass15

Verdict: 2 defects, 0 smells, 0 nitpicks in the frozen applied constructor/foundation subset. Q2303 is a concrete standalone constructor panic, and Q2304 is premature Math backing acquisition for unrelated QName roots. This is not a full Source17 review or provider acceptance. Named unfinished comparison/control/integration work remains pending rather than becoming a new finding merely because this checkpoint does not implement it.

## Frozen authority and preservation

Read CHECKPOINT-MATH-CONSTRUCTOR1-20261203/HANDOVER.md first,6999 bytes SHA-256ccae9c03f6000de19fdd553c2dcf2e41b1e850ad5667730f56d8d1cc6e15afa6. Authenticated every81 root-relative array manifest member. Manifest20397 bytes is75085f43eb5d0be6f240868e5cbd4e3d8bdaa714fe519d9e8df7c3f06d5d9ace. Read frozen operative canonical2022288-byte b6d15df8, adopted Math revision3/normalization policy/Q2295 and the namespace diagnostic-invalidity support. No moving product source was read.

P below is .claude/scratch/F-X358-Source16-namespace-implementation-20261203/CHECKPOINT-MATH-CONSTRUCTOR1-20261203. M means P/math.CURRENT.rs253354 bytes SHA-25685ddeb09d9dc6ca30f7c23d3cb85cad22780537c0a9d2c1f12cd172e1e5285f3. T,D,V,R mean its text/document/revision/ruby CURRENT files. All citations are immutable checkpoint source seats.

Reconstructed exact full forward and inverse diffs for all13 allowed files against their BASE16B snapshots. Only text,document,revision,ruby,math differ. The frozen7807 tracked inventories have exactly those five changed paths and preserve modes. SOURCE355,CONFIG29,HLD5 agree with the current inventory. Independently matched all69 complete namespace body bytes/hashes against BASE16B. Recovered the complete old52268-byte Math test module1890169f after only the two explicitly disclosed private None-operand inverses. No old assertion or expected value changed.

Authenticated all11 WIP preservation evidence members and exact text/document removal and restoration diffs. The58 temporarily removed uncalled definitions are preserved as beforeimages/removed bodies/inverses. Their full comparison and later actual caller closure are expressly unfinished. This review neither treats them as implemented nor manufactures missing-feature defects from that disclosed scope. The maintained client and earlier namespace88437 milestone remain historical evidence, not a run at this checkpoint.

## Defects

### Q-S961-INT-2303, standalone Math constructors classify an absent root node before the observer can create it

Primary citation: .claude/scratch/F-X358-Source16-namespace-implementation-20261203/CHECKPOINT-MATH-CONSTRUCTOR1-20261203/math.CURRENT.rs:357.

MathReadBuilder::new at M:105-111 starts with an empty MathReadEvidence.nodes and no backing. Public CT_OMath::from_xml at M:660-668 creates that builder and node0 MathParseContext, then calls read_in. At M:682 read_in immediately calls classify(false), BEFORE validate_xml_depth and the existing fixed-prefix observer at M:683-685. classify at M:353-358 checks diagnostic invalidity, adds one frame visit and then indexes evidence.nodes[self.node]. No root event has executed, so the index is0 into an empty vector.

The same order exists in CT_OMathPara::from_xml at M:757-765 and read_in M:778-782, and both private standalone from_raw paths create the same fresh node0 context. Their actual current source therefore panics before its old parsing Result on a healthy standalone `<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"/>`, and on an independently valid display equation. Malformed standalone inputs also lose their old Result frontier to this metadata index. This is a static supported-call causal finding, not a runtime panic observation.

The paragraph OfficeMath::from_raw route at M:904-923 first runs the safety reader with capture and can create nodes before calling read_in, explaining why that route does not prove standalone safety. The public APIs and existing whole Math tests remain real consumers, so a paragraph-only compile or source-preservation check cannot discharge this defect.

Recommendation: keep the actual old depth/prefix/root/error order and acquire/classify the root only once its actual observer node exists. Handle every standalone and paragraph/recursive entry coherently, without precreating a fictitious source node, suppressing the old error or marking all standalone data unavailable. Add actual standalone inline/display healthy and malformed/error-order discriminators alongside the preserved paragraph path. No additional Reader, metadata success placeholder or changed public signature is needed. Root reserved Q2303 for this cause.

### Q-S961-INT-2304, local-name-only lazy selection allocates a Math record bank for a non-Math raw child

Primary citation: .claude/scratch/F-X358-Source16-namespace-implementation-20261203/CHECKPOINT-MATH-CONSTRUCTOR1-20261203/math.CURRENT.rs:212.

M:196-218 selects optional storage by extracting the bytes after the first colon and comparing only oMath/oMathPara. M:215 allocates Arc<OnceLock<MathReadEvidence>> before it establishes the actual Math namespace or completes the old fixed-prefix safety decision. M:222/M:226 then acquire a namespace frame and node. Every descendant opening of that raw subtree can acquire more flat metadata even if the root's expanded identity is foreign.

This reaches an actual production caller: T:34733 attempts OfficeMath::from_raw on each selected raw paragraph child with its still-live physical parent. A preserved raw `<x:oMath xmlns:x="urn:foreign"/>` has the selected local bytes but is not an OfficeMath root. The current safety reader calls capture.opening BEFORE its old semantic prefix checks at M:4080-4101. With no conflicting m declaration it finishes normally, while actual math_local_name at M:4198-4202 requires namespace==M_NS and returns None. OfficeMath's old root dispatch at M:912-919 consequently returns None and drops the newly acquired backing. A started foreign subtree can thus create an entire discarded node/use/frame bank. A local m:oMath with an unsafe m binding can also allocate its backing before the old fixed-prefix false at M:4112-4117.

This contradicts the checkpoint's explicit applied lazy-root/no-metadata-Arc-for-unrelated-raw-slots promise in P/HANDOVER.md:15. It is a real newly introduced constructor/None resource path, not an assertion that the foreign raw XML becomes a typed Math value or receives Source authority. Old output may remain identical while the unrelated input acquires avoidable fixed/dynamic allocation and retained-temporary peak work.

Recommendation: select Math backing/node acquisition only after the actual existing root QName/namespace and fixed-prefix eligibility justify an OfficeMath attempt. Reuse the actual current Reader/root admission data or existing concrete namespace operands at that event, preserving old read/error/None behavior and legitimate inherited/local Math aliases. Do not add another Reader, preallocate a generic raw profile bank or make Unknown context into favorable root proof. Keep actual-Math positive, foreign-local-name collision and unsafe-prefix partner controls, with truthful zero new Math backing for unrelated slots. Root reserved Q2304 for this distinct cause.

## Smells

0.

## Nitpicks

0.

## Other applied aspects examined

Apart from those entry-selection defects, the acquisition architecture uses actual constructors and existing readers. The fixed-prefix scanner at M:4062-4130 is the designated observer. No additional Reader is inserted. Event-owned sibling/subtree ordinals at M:136-174/M:306-346 correspond to the actual parse_element child cases at M:3553-3629: elements, nonwhitespace Text, comments and PI. Child contexts follow actual constructor loops, and opaque versus modeled classification follows those constructors rather than deriving Source from equal XML elsewhere.

Property/container decomposition is moved from actual existing validation parse results. M:390-435 retains actual unknown attribute Strings and checked child ranges, with modeled attribute identity checked against the physical Math namespace. M:437-475 acquires selected text-carrier attributes at the real old text validation event and records actual xml:space state. The child-range association at M:3598-3618 checks the actual capture bytes before recording a range. These are constructor DATA, not a second XML bank, a serialization/readback oracle or a Math Ruby receipt. Healthy lexical capture, unknown residue and local/default/shadow/MC/xsi controls still require their declared actual tests.

The physical parent is handed from the live CapturedWordRaw at T:34733 before staging loss. Public standalone roots explicitly choose closed parent, legacy inherited-only boundaries choose Unknown, and moved cloned views retain original immutable backing. Root backing is OnceLock-sealed after the old constructor returns, with missing/unsealed/invalid views refused by current_data. No XML/source Arc or new identity is held by the record. Preservation and PreservedChild manual Eq at M:622-639 compare exactly their former fields, excluding constructor data. Old is_empty/fallback/writer selection cannot change through metadata equality.

The MC/xsi selector is factored from the existing concrete extraction rule in T:2212-2234, retaining all three MC QName-list attributes and the distinct xsi:type default dependency. Math opening uses actual expanded attribute namespace and records name/value dependency kinds. Declaration storage is not treated as payload equality. The private borrowed namespace binding comparisons distinguish closed absence, fixed xml, invalid and unresolved data. The full current typed/ordered Math comparator is not connected, so these primitives alone are not a claim of complete namespace/context or thirteen-variant qualification.

Math acquisition entry/exit guards consult actual construction/value invalidity. Existing RetainedNamespaceFrame::opening keeps the old diagnostic-Some law: an active old declaration loop may finish, while a failed Math view becomes unusable and future optional acquisition stops. No global Some-invalid semantic early return or newly fabricated Invalid parent is added. The actual standard normalization wrapper at T:54-85 records submitted bytes, successful CowOwned count/len/capacity, observable unknown-entity payload and unknown failed internal Escape storage. Standard fixed backing/variable normalization allocation exceptions remain ordinary panic/abort APIs, with all other new owned metadata growth checked and fallibly reserved. Work invalidity is not exact suffix accounting, favorable proof or Source credit. The relevant Some/None preservation and M10/final resource controls remain unrun.

Q2295 uses publication_arc_copies for each actual new immutable-view clone in the existing Math snapshot helpers, leaving old property units and assertions intact. Parent inline size charges already include the view header, while immutable evidence backing is not rebilled as fresh publication payload. Actual constructor/clone/layout/None/RSS/timing costs remain required, including transient storage retained from otherwise discarded old validation results.

Applied WordSourceMap optional cloning at D:894 onward uses checked reserves and reached work, preserving the actual map value rather than substituting generated Source. The Instruction variant and row-only transport foundations in T:7559 onward and T:10569 onward distinguish plain rows from optional map ownership. Genuine whole Ruby state staging at R:646-660 shares the actual state/fact Arcs with reached counters, rather than reconstructing source identity from returned metadata. Actual final installation, no-map/frame/crop/splice transport and revalidated per-owner holds are expressly incomplete. This review does not treat their declarations or the removed WIP definitions as complete consumer closure, and does not invent new defects from those named pending duties.

## Handback and pending evidence

Return Q2303/Q2304 to Root for registration and a separate normal bounded fix, followed by a different affected pass. No remediation occurred in this audit. The defects are independently reviewable without waiting for compiler feedback. No type-check, runtime panic, body PASS/RED, client result or namespace gate is asserted for this source.

Full thirteen-variant/property/order comparison, M1-M16 controls, Instruction transport, Field/cache/control/revision/drawing current predicates, actual per-owner map/fact holds before all three writers, revision original read context, late whole-prior Ruby installation and full provider/resource/HLD/final gates remain pending exactly as disclosed. A narrow compiler checkpoint is not full Source17, scoped/full verification or completion.

Only this review file was written. No product/source/progress/method/canonical/tracker edit, fix, compiler/runtime, formatter, target/artifact, process, held/stopped-task or commit action occurred. END.
