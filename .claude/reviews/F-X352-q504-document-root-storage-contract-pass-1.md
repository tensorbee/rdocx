# F-X352 typed Document storage contract, pass 1

Independent review of q524's finite typed-document acquisition proposal. The reviewer authored adjacent numeric/provenance, borrowed-view and Native carrier feasibility work, not this document-root proposal. This pass does not certify the reviewer's adjacent contracts or the complete Native entry forest.

Read HND, full CONTRACT, PINS, both preserved pre-citation images and explicitly pinned ordinary sources. All five manifest members and four direct input pins authenticate. CONTRACT is 016a8db18139259e2e3136a49876f10cef611b88201aa3cf29b31dea6133a4bc. MANIFEST is 3adbf769d92c0d2ca86de23bbd7b9a888b61c0d284ebdfab458f4818fc556091. The pre-seal changes correct only the stated Body-dispatch, observer and write_part anchors. The sole-plan hash is historical authority context. Accepted122 HND is comparison context, not a new runtime assessment in this pass.

LD denotes /private/tmp/s961-f352-model-acquisition-current1/crates/rdocx-oxml/src/document.rs, hashd98fed5264ac6cbddec2acd952b4fd6da16e62bb72d931db1a8bb019427d6967. ND denotes that root's crates/rdocx/src/document.rs, hash6ba15d6715602be611a9f7a136e87ebad180565d316c7f2e87817903f208aa87. NF denotes its crates/rdocx/src/field.rs, hash958aff38fea1e45b471040595ab651126b5c42d4f57d03f225063f21bba68f76. LD:14380 and equivalent citations below resolve to those exact pinned paths. No source, shared record, Cargo, target, script, generator, controller, process evidence or held tree was changed or used.

## Defects

0.

## Smells

0.

## Nitpicks

0.

## Verified component and boundaries

The five-field census is exhaustive at LD:14380: Body, dedicated extra_namespaces, optional background_xml, background_extra_xml and root_attributes. The actual constructor at LD:14656 supplies the same set. CONTRACT.md:7 restricts the extension to acquisition-only node/kind/namespace-slot variants and one substantive dispatcher arm. It does not change WordOwner or old resource/admission traversal. A distinct Document kind separates the root from its first-field Body even if their addresses coincide.

The existing observer machinery supports the proposed operands directly. Dedicated namespace pairs use Name/Value observation at LD:35206 and LD:35296. Mixed root attributes use the exact lexical namespace test at LD:35223, preserving the distinction between dedicated stored context and mixed bags. Optional owned background and indexed extra-background bytes use existing owned/raw slots at LD:35185 and LD:35253. Equal owned Vec/String contents remain separate slots. The real Body dispatcher at LD:35451 already supplies root bytes, shared BodyItem successors and optional section metadata. The new Document arm can enqueue that actual Body without a copied traversal, temporary child vector or public helper.

The proposal correctly distinguishes held storage from writer output. The ordinary parser separates namespace/nonnamespace vectors after decoding at LD:14519 and LD:14531. The acquisition does not repeat that decoding. Fixed root_start declarations at LD:14998 are synthesized writer data. Replay at LD:15025 does not make mc:Ignorable or generated declarations eligible input. The publicly authored fixture vectors test storage classification, not namespace validity or parser/Source provenance.

Owner/slot/Arc dedup and fallibility remain concrete. observe_owned checks addition before membership reserve/insertion and commits bytes afterward at LD:35197. Shared XML uses its separate actual Arc allocation key at LD:35237. Owner reserve, Active/Complete and Finish operations remain at LD:35383 and LD:35393. Enqueue has its own fallible reserve at LD:35178. CONTRACT.md:41 and :43 explicitly retain full Err rather than partial usize and disclose the new acquisition frontier before later unvisited old work. No copied validator, new error cache, hidden state or blanket allocation-success claim appears.

The fixture sums are independently consistent. Dedicated namespaces8 plus two separately owned backgrounds4+4 plus the matching mixed namespace attribute9 give document metadata25. Body raw root bytes contribute21 and a shared four-byte raw BodyItem contributes4, yielding50. Repeated Document/Body/BodyItem roots retain50 under the actual owner keys. Real CT_Document::clone deep-copies root metadata at LD:14401 and Body root bytes at LD:13667, while cloning BodyContent Arc handles. Two separately owned metadata groups46 each plus one shared payload4 yield96. Replacing both clone slots with one different equal four-byte allocation yields100. The explicit sect_prNone premise avoids charging unrelated default section state. Neither test derives expectations from the fold or serializer.

Native sharing is correctly separate. DocumentModel's actual payload is Arc<CT_Document> at ND:8328. Its Clone shares that target at ND:8337, Deref lends it at ND:8375 and mutable descent uses Arc::make_mut at ND:8382. Keying the target means two wrappers over the same value do not create two owned-document inputs. The real deep-clone controls assess stored-byte dedup only. CONTRACT.md:47, :76 and :78 forbid converting candidate clone/COW into renewed operation capacity. The component's genuine held consumer at NF:4451 does not turn later canonical/restored source bytes into original typed storage.

The complete Native package/part/model forest, production acquisition and MODEL initialization, frozen/current pairing, public parent API, Body output/refusal and true accepting finalizers remain explicit stops at CONTRACT.md:80. No new public API, source lease, implemented provider, execution or formal qualification follows from this finite clean contract assessment. The review ends here.
