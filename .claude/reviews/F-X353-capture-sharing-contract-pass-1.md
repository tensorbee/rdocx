# F353 capture-sharing supporting contract review, pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Disposition: coherent prospective private sharing mechanism. This does not establish implemented helpers, compiled borrowing, public API compatibility, a successful chunk consumer or Complex closure. I authored the preceding independent chunks review, not this proposal.

## Authentication and epochs

Read HANDOVER first, full CONTRACT/PINS, current relevant sole-plan/progress and actual core/lower source. The output was absent and Git-untracked. Manifest `736a60cb259cabb630e20e0066e0ebe7e3ea308cf34f1a7490d5030ab4551338` authenticates all three members. All twelve current pins match actual hash/length. Reauthenticated all three derived-chunks packet members against `a879b784`.

The historical chunks plan pin `4cbd255a` is exactly the prior packet's recorded plan identity. It is deliberately distinguished from the current adoption pin `ddf3348f`, which matches the actual sole plan. This documentary change does not imply product drift: canonical core raw_xmle603414b and lower text77b779b1/document3863ab1f remain separately authenticated. The report does not claim that every inherited old authority pin is still current.

Let P mean `.claude/scratch/F-X353-capture-sharing-contract-20261121/CONTRACT.md`.

## Concrete accessor and proof coupling

The proposed private projection returns the actual dereferenced immutable slice, with its lifetime safely limited to the outer borrow. Its higher-ranked function-pointer type is appropriate for the shared generic loop's temporary observation of R=&[u8]. It owns no buffer or mutable state. No reader/configuration reset or alternate remaining-data allocation is proposed (P:26, P:43).

The public plain capture supplies no proof or projection. The unchanged slice-only mapped entry alone runs begin and supplies the slice projection (P:47, P:49). This preserves the current API separation: capture_element_with_source_ranges accepts the actual slice reader, original input and opening coordinates (`crates/oxml-core/src/raw_xml.rs:21`). A generic chunk input cannot obtain a mapped transcript through the plain entry, and a missing private projection yields unproved transport rather than invented numeric authority.

The extracted position calculation preserves all checked operations and both original predicates: suffix length and actual input-suffix data pointer. begin remains slice-specific and retains mode, logical/physical displacement, original BOM, trim, opening-end and actual initial Start-event checks (`crates/oxml-core/src/raw_xml.rs:40`, `:50`, P:58 through P:72). Passing observations as arguments does not replace that proof with byte equality. The stored original input still supplies source coordinates and bytes.

## Shared-loop order and lifetime feasibility

The three affected position sites are the current begin, pre-read and post-read calls. The proposed temporary borrowed remaining view is consumed immediately, leaving only Option<usize>, so it need not overlap the subsequent mutable reader call. The Event borrows the read buffer while post-read projection briefly borrows reader input. This is a concrete borrow argument requiring later source/compiler confirmation, not a compiled result (P:76 through P:86).

Current code evaluates post-read position in the same tuple as before and event.as_ref, including when the event Result is Err. It validates record geometry before Writer emission, discards an unproved transcript, then matches the original event/error (`crates/oxml-core/src/raw_xml.rs:229`, `:233`). P:86 and P:88 explicitly preserve that schedule and NLL-compatible proof-discard point. No early error propagation, new refusal, partial outward transcript or Generated success is substituted.

The proposed loop retains actual Writer/event semantics rather than raw concatenation: Start/End/Empty/Text/CData/Comment/PI/Decl/DocType/GeneralRef, matching-name depth, EOF partial return, malformed-read conversion, clearing positions and ignored reserve hint (`crates/oxml-core/src/raw_xml.rs:206`, `:309`, `:315`, `:316`, P:94 through P:98`). The unchanged record method still handles trim windows, normalized lexical gaps and original-to-output offsets. This is important because captured output need not preserve every accepted lexical end-tag byte.

## Scope, costs and unresolved qualification

The optional function pointer is private and has only the substantive immutable projection role. It does not expose a public callback, configurable event algorithm, custom trait/input enum or core dependency on lower Word types. Plain ranges-None calls make no projection observations. Mapped calls retain the same logical observations through the projection. P:100 correctly counts indirect calls and generic monomorphization as real costs without promising layout, inlining or performance.

Actual slice consumers exist. Reader<WordXmlInput> capture is a required future production consumer, not an already instantiated success. P:51 prevents justifying the generic solely with a test double or a completed derived Vec split into slices. The ordinary public capture function's new type parameter remains a real API/source-compatibility change. Local inference plausibility or a static absence of function-value uses does not establish external compatibility (P:110).

The old core/mapped tests, function-pointer coercion, real chunk-backed consumer, F357 compatibility, cross-chunk prepared inputs, trim/BOM/backing/opening/mode/error/EOF/unread-tail controls and affected formats remain future qualification (P:112). The proposed core-file scope and API adjustment are not current source. Complex close/postconditions, current-summary equality, chunks/windows, scalar locks, G3/G4/facts/Native/F333/F362 and all scoped/HLD/microscope/LOCAL/full/final obligations remain open (P:116). No source modification or execution occurred in this review.
