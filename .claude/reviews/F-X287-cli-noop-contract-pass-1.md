# F-X287 CLI no-op contract pass 1

## Verdict and scope

Zero defects, zero smells and zero nitpicks in the affected technical contract and source-only oracle proposal. The proposed clarification closes the observation-stage ambiguity for the exact five-member pending-orphan fixture. It preserves receiver/query retention and the existing CLI success-to-save path. It does not establish a passing CLI carrier or approve a production change.

Root authored the contract clarification. The separate worker authored the oracle proposal. This reviewer authored neither. Review was read-only except for this report. No product, controller, compiler, test, import or native action was executed.

## Authenticated inputs

Packet root is `/private/tmp/rdocx-s961-f287-implementation-1`.

| Input | SHA-256 |
|---|---|
| `cli-noop-stage-contract-1/MANIFEST.json` | `1bfc32574514c18e06927df96a8602c6b4e084ef4fb52984dc197fd0c156545c` |
| `cli-noop-stage-contract-1/PROPOSED_PLAN.md` | `c11f20934124f079553d1e41d20e7f6a1c4b9de4aa0e46f89c087e084b838ca6` |
| `cli-noop-stage-contract-1/BEFORE.md` | `77550231b3cfe48f6b5715cbe0ab819630019c36399d9bd404bf0f6bd7597a02` |
| `cli-noop-oracle-proposal-1/MANIFEST.json` | `8b716804d5fe0f3d641fbaa4575ec236499acd534192c2d1194a4ba8e70ec553` |
| `cli-noop-oracle-proposal-1/PROPOSAL.md` | `249dc9b483e58f1ffcc5748770298799fb9510ca6072a761839bcd75c1b4255b` |
| `cli-noop-oracle-proposal-1/SOURCE_AND_EVIDENCE_PINS.json` | `a2830a1a6551c0d8f32cbba4b8957d2c342bdab908dd60042daa1735513452d9` |

All declared members and all ten source/evidence pins were independently rehashed and matched. BEFORE equals the current canonical approved plan. The proposed plan consists of the complete unchanged BEFORE bytes followed by the clarification. The 45 literal A430 rows and 14 literal G430 rows were independently compared and are byte exact. No original criterion was removed or reticked.

## Contract and caller assessment

The appended clarification at `cli-noop-stage-contract-1/PROPOSED_PLAN.md:603` retains exact members and actual IDs for the named query consumers. Lines 605-607 separately preserve the immediate opened receiver, note markers and source file on a zero-selected resolver, while recognizing the existing successful CLI publication step. This makes the previously compressed consumer row precise rather than creating a blanket metadata exception.

The actual caller supports that distinction. In `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x287-codex/crates/rdocx-cli/src/commands.rs:1822`, the CLI opens the source and invokes a native selector. It publishes after success at `:1848`, including a zero count, and `:2191` uses `to_bytes_for_path`. Native `crates/rdocx/src/revision.rs:742` returns zero before installing its staged candidate at `:764`. Ordinary publication independently prepares and writes a package at `crates/rdocx/src/document.rs:28138` and `:28155`. Missing styles are initialized at `:27473`, then emitted with a reserved bundle at `:29534`. These unchanged pre-F287 mechanisms and their Base equality are recorded in `.claude/reviews/F-X287-cli-noop-classification-pass-1.md`.

The clarification does not authorize changing any of those callables, errors, publication order, receiver state, resource budget or legacy ownership rules. It expressly retains original obligations and failed receipts at `cli-noop-stage-contract-1/PROPOSED_PLAN.md:623` through `:630`.

## Oracle assessment

The independent baseline is sufficiently specified for the affected carrier preparation:

- `cli-noop-oracle-proposal-1/PROPOSAL.md:19` requires opening the same raw source and invoking the exact existing `to_bytes_for_path` callable with the same output target before the CLI invocation. The baseline is written to a distinct owned file. It invokes no revision method and does not substitute a normalized input into the CLI.
- Line 21 guards every original non-metadata part against the baseline, keeps the raw source file unchanged, requires actual JSON zero, and compares complete output/baseline payload inventories and bytes. It also compares content types, root relationships, the exact owner inventory of part relationships and every relationship serialization. Thus an omitted member or relationship owner cannot disappear merely because a value-only comparison passes.
- The required observers exist: `crates/oxml-opc/src/package.rs:69` exposes separate content types, root relationships, part relationships and payload parts. `crates/oxml-opc/src/content_types.rs:152` and `crates/oxml-opc/src/relationship.rs:488` provide their serializers. The proposal uses existing public APIs and declares no new dependency.
- Lines 21-23 explicitly confine typed metadata comparison to this known five-member fixture. It is not an oracle for arbitrary opaque package metadata. The original-payload guard catches a common-mode document/note mutation in the no-action baseline and actual output. Complete baseline equality catches output-only differences. No ignored-member list, actual-output rewrite or stylesheet whitelist is allowed.
- Line 27 keeps later numeric/date/action checks pending until the affected test actually executes. It preserves the two earlier CLI passes and other evidence only by explicit applicability, and still requires the missing no-env invocation and earned lint. There is no aggregate passing claim based on the diagnostic.

This is a serialization baseline, not a second implementation of revision semantics. Its independence comes from omitting every revision call, using the same immutable raw input, and separately requiring all original payload bytes. Second-save idempotence remains corroboration only, as established in the prior classification. The baseline must not be constructed from a first resolver output.

## Required aspects and limits

Correctness: zero actionable findings in the proposed stage model and finite oracle. Contract: zero findings, with all 59 literal rows unchanged and immediate receiver/source retention explicit. Panics: zero findings in this prose-only change. OOXML: zero findings, with all package metadata categories included and arbitrary opaque metadata claims excluded. Tests: zero findings in the proposal, with implementation and execution still pending. Structure: zero findings, with no new API, dependency, module or product abstraction proposed.

The original P4 CLI case remains failed. Neither the classifier's two successful zero-resolution calls nor this review converts it into a pass. The exact carrier implementation, its independent baseline and complete assertions require their own actual result. Later numeric/date checks, the no-env companion and downstream lint remain pending at this review cutoff. Native Word, SDK, installed typing, packaging, performance, full union and feature completion obligations are unchanged. Root retains adoption and execution authority. This report ends the affected contract review and returns the canonical write lease.
