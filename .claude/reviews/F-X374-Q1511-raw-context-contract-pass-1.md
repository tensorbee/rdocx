# F-X374 Q1511 RAW context contract pass 1

Defects: 1. Smells: 0. Nitpicks: 0.

## Scope and provenance

Independent complete assessment of raw-context contract3, not source application or runtime. All seven manifest payloads authenticate under3a3bed54786e4b3155955614bd4c6d4835f5df3b838f5b67eae04ce22f8734cf, including handoverc6bc1fea8899211c4f171248c92575d5c635901f83cb506115f2677922182c73. Every pinned ordinary source/evidence input independently matches. I read the contract, coordination and both textual inventories, then traced the actual admission, capture, paragraph/run/control/revision readers, metadata handling and literal emitters. The21 paragraph and49 transform rows remain textual inventories, not runtime counts. I did not author this candidate, execute code or modify a worker.

## D1, the RAW-only fact still has no callable handoff into the captured Run reader

`.claude/scratch/F-X374-Q1511-raw-context-contract3-20261130/CONTRACT.md:66`

`.claude/scratch/F-X374-Q1511-raw-context-contract3-20261130/CONTRACT.md:93`

The contract correctly requires capture to return its third RAW context member even when field_origins and the second WordFieldInput member are None. The selected signatures, however, cover produced, bind_capture and capture_element only. They do not supply an independent RAW operand at the next real captured-Run reader boundary.

Actual CT_P parsing captures each started run at `crates/rdocx-oxml/src/text.rs:22125`, then calls parse_run_raw_with_observation at22132 with only mapped.as_ref(). That substantive helper's current signature at11856 accepts no RAW context or existing parent cursor. At11867 it obtains its sole cursor from WordFieldInput::cursor. Thus ordinary Bytes with field_origins=None loses the known third capture fact before CT_R can install its RAW owner record. Merely adding a field to ControlSourceCursor or WordFieldInput cannot cross this call when the latter remains None, as the contract expressly requires.

This is necessary to the promised C3 textbox route, rather than an optional produced-map extension. The textbox's w:pict is captured as literal run RAW at `crates/rdocx-oxml/src/text.rs:10750`, and its inherited grant must reach that actual Run owner. Its enclosing paragraph can have no direct literal RAW slot, so an outer paragraph record is not a substitute for the missing Run fact. See the required C3 route at CONTRACT.md87 and the RAW-only installation boundary at99.

The same closure issue appears in the named actual derived readers. Wrapper projection at `crates/rdocx-oxml/src/text.rs:17935` and revision projection at `crates/rdocx-oxml/src/revision.rs:2113` obtain their slice/shell and cursor solely through Option<WordFieldInput>. The content-control fallback explicitly filters a parent by has_field_origins at `crates/rdocx-oxml/src/content_control.rs:2539`. The contract's independent RAW fact and required real capture paths cannot become unavailable legacy context merely because those old Field-only gates return None. These are distinct from the explicitly unproved map-only producers allowed to stay legacy.

Complete the bounded private reader handoff with concrete operands/signatures and current callers: transport the actual third capture fact through the substantive captured-Run parser, RAW-only control rebind and required actual wrapper/revision slice-shell readers independently of the optional Field registry. Name the cursor construction/binding that has real current bytes and the proved capture fact when no WordFieldInput exists. Preserve the old Field result, map, constructor/errors and typed dispatch. No new public method, Field registry, Source authority, second parser or global producer framework is needed. Add the existing-carrier discriminator for a genuine ordinary Bytes capture with no Field registry reaching the Run RAW writer, including the C3 textbox partner and required derived capture, rather than testing only a paragraph-direct raw atom.

## Other assessed contract

The current-input distinction is appropriate. Independent admission-built URI links/regions, explicit known-empty versus unavailable context and after-old-success installation avoid treating an old ConstructorFailures cache, namespace spelling or SourceMap as fresh MC authority. Cumulative resolved URI grants, own lexical rebinding, blank lists and sibling restoration are specified. Optional malformed/unresolved/other-MC handling retains old errors and makes no false complete-preservation claim. See `.claude/scratch/F-X374-Q1511-raw-context-contract3-20261130/CONTRACT.md:15`,35 and37.

Capture/slice/shell/namespace transforms require actual event intervals and the executing source/output transcript, checked coordinates and independently retained facts. Generated framing/declarations do not mint grants. This is a coherent transport constraint once D1 supplies the missing RAW-only reader handoff. None on genuinely unproved produced-map callers remains an explicit legacy limit, and does not itself require a new producer framework. See CONTRACT.md64 through74.

The reserved-position RAW record remains distinct from a complete paragraph frame and document payload. Its checked private schema and position-aware recognition, metadata filtering before ordinal arithmetic and separation from root-attribute replay are concrete. It does not change typed dispatch, normal generated-name qualification or existing modified-save guards. Required local root closure preserves opaque payload/QName meanings, own tokens and collision bindings while extending only actual known source grants. Existing emitted scope may avoid redundant closure but supplies no source authority. See CONTRACT.md97 through113 and actual literal branches at `crates/rdocx-oxml/src/text.rs:30647` and `crates/rdocx-oxml/src/text.rs:11657`.

The proposal names real admission/record/region/alias/map/copy/storage work and retains existing quotas rather than crediting Bytes as Source or assigning a fake constant counter. F387 union coordination is explicit and still required before applying overlapping lower text changes. Its receipt/route/origin data remains a separate obligation. No new Source kind, public model field, public method, module, trait or generic is selected. See CONTRACT.md119 through121 and `.claude/scratch/F-X374-Q1511-raw-context-contract3-20261130/COORDINATION.md:3`.

## Remaining qualification

Resolve D1 before contract adoption or source application. Then freeze the complete affected reader/initializer/caller union and obtain the actual required Native/Python controls, meaningful omission/restoration outcomes, source-work observations and normal LOCAL/HLD/microscope gates. Existing Source3 failures and Source4 test corrections remain their own unrun or failed epochs. No whole-feature, all-RAW-origin, F387 provenance, schema, native or final sprint acceptance follows from this design review. No additional smell or nitpick is asserted.

END.
