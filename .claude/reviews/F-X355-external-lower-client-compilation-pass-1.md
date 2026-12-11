# F-X355 external lower client compilation pass 1

## Verdict

Defects: 0. Smells: 0. Nitpicks: 0.

The retained evidence supports the four actual metadata-compilation outcomes claimed by this packet. This assessment is independent of Root's execution. My earlier client source assessment is a separate ended phase and is not substituted for the actual diagnostic checks here.

## Observed compiler results

Packet P denotes `.claude/scratch/F-X355-external-lower-client-compile1-20261123/` throughout this report. Read all four complete command records and results, raw stdout/stderr, exits and plain client sources. Every command selects the fixed Rust1.97.1 toolchain, edition2024, binary crate type with metadata-only emission, JSON diagnostics and deny-warnings. The actual non-test reviewed library metadata and dependency search path are explicit inert argv data. Environment overrides/removals are recorded, while the remaining inherited environment is expressly unenumerated. No link or client runtime is implied by metadata compilation.

The positive ran first and returned exit0 with empty stdout and stderr and zero diagnostics. Its source hash matches the separately reviewed source packet. The three subsequent negatives each returned exit1 with exactly one coded E0505, followed only by the ordinary abort and explanation-note records. This is actual compilation evidence for the selected external visibility, types and borrow relationships, rather than declaration-only inference. See P/positive.command.json:1, P/positive.result.json:1 and P/BATCH-RESULT.json:1.

The conservative-borrow diagnostic identifies the attempted consuming finish at negative_conservative_borrow.rs:13 and the later conservative-slice use at line14. The document diagnostic identifies drop(document) at negative_document_borrow.rs:12, with the document body-content borrow retained through the later session use at line13. The request diagnostic identifies drop(requests) at negative_request_borrow.rs:18 and the returned target reference use at line19. Each coded diagnostic is the intended borrow refusal, with no unresolved import, stale API or unrelated source error. Independently checked all primary/later-use spans and their source byte/text coordinates. See P/negative_conservative_borrow.stderr.jsonl:1, P/negative_document_borrow.stderr.jsonl:1 and P/negative_request_borrow.stderr.jsonl:1.

## Identity and equation checks

Authenticated all thirty-four packet members and four direct pins before and after assessment. Manifest SHA-256: `16a13d65791bffffcf29fd8ae9ea270423628d1c05a900b151528593c6f6a191`. All four copied source hashes and sizes match the directly pinned reviewed source manifest and their actual command records. Case results match raw exit files, diagnostic counts and batch records. Command/result timestamps establish positive-first sequential execution before the post guards.

Independently compared every retained full metadata row5567, compiler-content row220 and selected descriptor6 between the fresh before/after source guards and the explicitly pinned final214 post-body guard. The three complete arrays are exact. These are retained Root guard equations, not a new assessor walk of the actual tree. See P/BEFORE-SOURCE-AUTH.json:1, P/AFTER-SOURCE-AUTH.json:1 and P/EXACT-EQUATIONS.json:1.

The selected non-test subject metadata filename joins the actual final214 CHECK compiler-artifact row with profile.test=false. All twenty-three selected dependency/library artifact names occur in that CHECK stream, and all twenty-three before/after identity rows are exact. Their current content identities come from Root's retained receipts, not an invented historical CHECK-epoch hash. No artifact path was opened, statted, hashed, copied or invoked by this assessor. See P/ARTIFACT-SELECTION.json:1 and P/AFTER-ARTIFACT-AUTH.json:1. The generated positive metadata output is excluded from the review manifest and was handled solely as inert Root receipt data at P/OUTPUT-METADATA-RECEIPT.json:1.

## Limits and disposition

Accept this finite metadata-compilation evidence. All positive assertions remain UNRUN. Negative clients also did not run. No client executable, new saved executable, Cargo rebuild, product test/runtime or canonical integration is established. Metadata compilation does not prove runtime buffer reuse, namespace/output parity, full46/seven inventory, separate core capture, provider completion, allocation/COW/Weak/lifetime/funding, Native/upper/package/Original, B1/B2, SemVer/F321 or formal/final acceptance. The packet states these limits at P/HND.md:7 and P/HND.md:9.

No predecessor PINS or mutable plan snapshots were recursively expanded. No actual tree, target, artifact/executable, compiler, Native/archive, held tree, controller/process/helper record or remote was queried or run. Only ordinary retained source/JSON/stream records were assessed. Only this review report was written. Review END.
