# F352 Q504 postscan decoder contract pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

## Independence and authentication

Independent finite assessment of the new decoder packet. I did not author it. I authored adjacent Q504 observation/view/failure-owner proposals and earlier F362 material. Those are comparison context, not recertified here. This pass covers only the actual feature-bounded decoder operand and the honest broader stop.

Read HND first and complete CONTRACT/PINS. All reference and output pins match actual bytes/hashes, including CONTRACTa7c1f5a1fcd042973bf04a67890cff1354b26442d4dd3628e4f1a1dc3f9df4b2. Authenticated the cached quick-xml0.41.0 archive SHA-256 e660451e55124f798a69a5af3f49ccfbefbd41910eefd25caf2393e1f3473ec1 against the exact locked checksum, then independently compared all nine inspected library members byte-for-byte with that archive. Authenticated the three exact committed Cargo blobs through git show. No extraction, dependency execution or network was used.

The exact quick_xml artifact in saved107 compile JSON matches PINS and has features [default]. The pinned manifest defines default=[] and encoding=[encoding_rs]. Thus encoding is absent in this ACTUAL graph. Lock data alone would not prove feature selection, but the artifact supplies the finite resolved-build evidence. The requested report was absent.

C denotes .claude/scratch/F-X352-q504-postscan-decoder-contract-20261121/CONTRACT.md. Q denotes the exact authenticated cached quick-xml source directory named in PINS. D/LD are its frozen drawingacc5a69b/document0e1af9ac references.

## Closed current-graph fact

Q/src/encoding.rs:78-89 makes Decoder's encoding member feature-gated, and :123-130 decodes through UTF-8 when encoding is disabled. Q/src/reader/state.rs:370-389 confirms the same feature gate on the value returned by decoder and default state. Declaration refinement at :283-288 is also gated. Reader and NsReader use the same actual ReaderState default path.

Consequently the existing numeric Reader's decoder copied before first read and each genuine fresh postscan reader's decoder are equal in this verified no-encoding graph. No declaration, unknown label or later reader history can change that decoder choice here. The proposal properly keeps ordinary parser/attribute errors and input acceptance separate from this equality. Initial BOM handling can affect geometry without changing the fixed decoder, and no geometry or namespace proof is inferred.

The actual relationship value owner uses reader.decoder and Implicit1_0. The existing selected Q513 callable accepts Decoder by value and returns a Cow tied to the borrowed attribute, so a copied pre-read operand introduces no reader borrow, XML copy or event lifetime extension. Actual normalization-owned Cow allocations and errors remain real. Q/src/events/attributes.rs:256-273 first uses the supplied decoder and then actual version-selected normalization. A declaration version does not replace the existing explicit Implicit1_0 policy.

Capturing the concrete existing operand locally avoids a new reader, private decoder construction, trait, public API or forwarding-only helper. The packet does not claim that its still-unimplemented numeric call is reachable merely because this codec input is now understood.

## Feature-general stop is substantive

The broader encoding-enabled graph is expressly outside the claim. Q/src/reader/mod.rs:616-646 distinguishes refinable Implicit/BomDetected from locked Explicit/XmlDetected. Q/src/reader/state.rs:283-288 can lock an actual recognized declaration. A fresh fragment reader and a whole reader already locked by an outer declaration need not share later transition history. Unknown labels need not lock. This source distinction suffices to reject universal equality without inventing an executed public fixture.

The inspected APIs do not provide a public Decoder-from-Encoding or Reader decoder-state setter that can simply implement the missing fresh transition. Decoder's field/constructor are crate-private, BytesDecl encoder is feature-gated and returns Encoding rather than Decoder, and the separate DecodingReader setter is not the selected existing reader. The proposal does not call a gated API unconditionally, copy library decoding policy or introduce a hidden reader. Changed feature graphs require reassessment rather than an unsupported-input decline or a broad readiness claim.

## Finite disposition

No concrete defect, smell or nitpick was identified. The current actual no-encoding graph proof is coherent, with a required feature-applicability rider. It does not establish arbitrary downstream Cargo feature graphs, actual per-attempt context/literalness/predecessor membership, physical_since, decoder-general delivery, constructor/nonvisual/chart/sdt release or complete scheduling.

Only this review was written. No source/live/target/Rust/controller/process/probe/held-tree action or new execution occurred. No SourceReady, Source/input/allowance, funding/provider/formal or final qualification follows. End of pass.
