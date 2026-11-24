# F-X352 shared and namespace storage source pass 1

Independent changed-source assessment of q524's private candidate. I authored the adjacent notes/comments source and namespace component contract, not this shared/namespace source implementation. The namespace contract already has a different independent assessment. This pass checks actual source conformance and preservation and does not independently certify my adjacent authored artifacts.

Packet: `.claude/scratch/F-X352-q504-shared-namespace-storage-source-prep-20261122`. HND SHA-256 is `196895f3850273b72230e4335f0985dc7fe9f6216d8f2196d1bc85f08842045d`. MANIFEST SHA-256 is `19086b48297ffcb736a5a24093c904f93224a436afc4302353bdc0549ebad932`. All 16 ordinary packet members and all 10 direct named inputs authenticate. Read the selected complete shared and namespace contracts, their different independent assessments, all additions, diffs, protection notes and relevant unchanged source. Mutable plan/progress observations have advanced and remain historical context. No predecessor membership was recursively authenticated.

D and T below mean the candidate's `prepared/crates/rdocx-oxml/src/document.rs` and `prepared/crates/rdocx-oxml/src/text.rs`. Complete prepared hashes are `767d19a393efc7a1fcf7f550381ada0463547c3c20bc8edfb964b0f67bddb9f7` and `8a246ffa33b46f95428b0eac5dcaf86b0c005758eb2d5b5e1b55416038f2c137`.

## Findings

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

## Actual changed-source assessment

Exactly six UTF8_BYTES insertion spans reconstruct both complete prepared files. Removing their exact prepared-coordinate additions recovers the complete qualified before images, document ff6d7d35 and text8200ac32. Both directional diffs independently reproduce exactly. The entire 1482513-byte pre-acquisition document prefix retains hash `4b9148e6f2527827e6d17e2605cc0eaac9b1785fdb42f3eb5013e78565348efa`. The complete old text image is an exact prefix. No old product, observer, helper or test byte changes.

The two new kinds and nodes are inside existing cfg(test) declarations at D34995 and D35130. Their key arms at D35330 use the actual Arc target and actual borrowed Vec header, respectively. The Arc key is independent of handle location and byte-buffer identity. The Vec key remains meaningful for distinct empty containers without asserting distinct empty data pointers. References remain borrowed for the existing acquisition lifetime. No wrapper allocation, new slot, helper, public API, module or WordOwner edge is added.

D35455 directly invokes the unchanged global shared allocation observer. D35456 directly invokes existing pair observation under DocumentNamespaces. The owner kind distinguishes traversal state from typed Document or FieldOrdered owners. The unchanged global shared_blobs set unions payload identity across kinds. Existing checked addition, fallible metadata growth and Active/Complete/Finish handling remain exact. The existing typed ordered observer at T51958 still observes the normalized Arc and enqueues its actual paragraph, so raw-first overlap skips duplicate payload only and cannot suppress typed descendants.

The raw test at D36320 checks genuine same-Arc aliases, independent equal allocations and nonempty buffer separation before the fixed4/8 assertions, plus empty/rootless0. The namespace test at D36363 checks separate real Vec headers, exact pairs, nonempty String clone separation and fixed38/repeat38/8/16/76/empty0. Its actual separately owned CT_Document control retains mixed-attribute filtering and fixed17/55. Embedded typed attribute bags are not routed through the new dedicated namespace node. The unsupported duplicate enrollment of the same embedded typed namespace container remains excluded by the selected contract and is not presented as a supported domain.

The T52206 test uses the public paragraph parser on the authored PAGE/A hyperlink fixture. Private Field and ordered-result members are only read. The unchanged constructor at T11823 constructs the real paragraph and T11864 copies its real result range into the retained Arc. The test's independent result literal is exactly50 bytes. Actual simple form, PAGE instruction, cached/derived A, exact retained bytes, paragraph/run/hyperlink shape and zero-other-selected-storage premises precede acquisition assertions. No map, owner, source or parser result is fabricated, reassigned or canonicalized to satisfy the expected value.

The existing genuine FieldPart::Ordered root and a borrowed raw view of its exact normalized Arc require50 in both orders at T52258 and T52262. A distinct equal Arc constructed from the independent literal requires100 in both orders at T52270 and T52274. The owned Field and result owner remain live and unmoved during each complete fold. The test does not claim package-to-Field aliasing or a complete Field size of50. All parser/type/pointer/shape/count assertions remain first-failure gates, not executed facts.

Both virtual rosters contain5567 rows. BEFORE matches actual124 INPUTS and POST exactly. PREPARED changes only the document and text length/hash rows, matching the actual full candidate images. All paths, modes and other5565 complete rows remain exact, including the qualified comments components. No live source tree was inspected or changed.

## Remaining boundary

No Cargo, formatter, live overlay, target access, executable discovery or body execution occurred in this review. This result is changed-source assessment only. Root's actual check, strict check, lower LIB compilation, saved executable, exact discovery and all three bodies remain required. No production initializer, complete Native forest, provider, E, Body demand/refusal, Source/Original grant or formal readiness follows. Review pass ends here.
