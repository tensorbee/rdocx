# F-X375 premise framing controls, pass 1

## Verdict

1 defect, 0 smells, 0 nitpicks. The unexecuted framing cases are discriminating, but the harness does not fully bind the input bytes it consumes to the granted packet and parser identities. No control execution should be granted for this proposal.

W denotes `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x375-codex`. C denotes `W/.claude/scratch/F-X375-premise-framing-controls1`. Both relevant HANDOVER files were read first. This actual different-author reviewer authored neither the controller parser nor this harness. The complete script, literal cases, sensitivity projection, parser copy, input pins, manifest and grant boundary were read without execution. Only this and the requested controller-pass2 report were written. No import, AST execution, controls, Cargo, runtime, process/target access, Source write, cleanup or commit occurred.

Direct hashes match C manifest `af4f0f64c8c3ea422db3c0cc5273e4bcf983ee242abd3cb32d2fd083af6126f7`, controls.py `85ebff092066037f68f923273c556d1f67c621049d82a90292d47a25c98a25e3` and PARSER-EXACT.py.txt `a24772dfbeeef1d19f5c665eb2946d8f26ca0b9a167539790950a1214d7ec49a`. A read-only extraction of exact controller5 lines142 to164 hashes to that same parser identity. That independently confirms the frozen copies agree now. It does not repair the harness's later consumption boundary.

## Defects

### D1. Authenticate the manifest-to-pins chain and compile the same cached parser bytes that were authenticated

**Severity**: blocking control-authority defect.

**Locations**: `C/controls.py:15`, :18, :19, :23 and :58.

Line14 authenticates the script and packet manifest against the exact grant. Line15 then consumes INPUT-PINS.json directly without checking its cached bytes against the granted manifest's member row. The manifest contains a precise INPUT-PINS hash, but the harness never reads or validates that member. Consequently line16's authority for the old reference can come from an unbound replacement pins file. The explicit controller/parser hashes in the grant at line17 do not bind the old-reference pin or the old-reference bytes later read at line58. The substring checks at :59 and :60 establish only two statements, not the claimed exact historical reference identity.

There is also a hash-versus-consumption gap for the explicit parser/controller identities. Line17 hashes their current file reads, then lines18 and19 reread them into different text objects. Line23 compiles the later parser text without hashing that exact cached text. A change between authentication and consumption can therefore make the executed definition differ from the granted parser, even though the earlier hash checks returned. The same issue applies to the later old-reference read. This is one input authority boundary finding, not a second framing defect or a claim that any file actually drifted.

Read and cache the granted manifest bytes, authenticate the cached INPUT-PINS against its exact manifest member, and authenticate the same cached parser/controller/old-reference bytes that substring comparison, compile and sensitivity subsequently consume. Avoid rereading those paths after their hash acceptance. Preserve this frozen proposal, obtain a separately reviewed successor and retain Root's independent authentication/exact control grant. The current frozen copies comparing equal during review is not a substitute for that execution-time chain.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Framing coverage and scope

The16 literal cases at `C/controls.py:29` contain two positives and14 negatives. Positives require exact synthetic value and line-relative marker/JSON offsets. Negatives discriminate arbitrary/similar/leading-space/truncated prefixes, duplicate marker/key, malformed/incomplete JSON, missing LF, multiple physical lines, trailing junk, empty payload, nonfinite constant and malformed UTF-8. The static parser body admits the exact optional preamble and line-start forms and rejects those negative constructions. No cases were actually run.

The sensitivity at `C/controls.py:57` projects the original controller4 boundary/JSON statements. It requires the old projection to admit line-start and reject the exact-preamble row, then requires the exact new parser to admit that row with the correct marker offset. This is a meaningful proposed discriminator for the old defect. It is explicitly a bounded projection, not an executed old controller, Source5 result or compiled product mutant. The input authority finding must be fixed before its outcome can be adopted.

The planned execution at `C/controls.py:23` is limited to the pure standalone definition with stdlib json. The script does not import or execute the controller module, helper or product. It contains no subprocess, process observer, target or Cargo action. Grant purpose is explicitly pure observation framing controls only. A controls grant cannot authorize premise runtime or Source mutation.

The loop records actual cases and aborts on a mismatched expectation. If all requested work completes, results would contain16 case rows plus the one sensitivity row. That is future expected structure, not an observed17-pass result. Synthetic [60,116,47,62] bytes are not Source5 output or OOXML evidence. Multiple valid observations across distinct physical lines remain the controller's unchanged exactly-one classification check after buffer retention, outside the pure single-line parser coverage.

RESULTS uses ordinary exclusive open at `C/controls.py:77`. The proposal does not claim Q127 first-I/O/durable full-write semantics for this separate harness. Storage failure prevents a successful script exit. Root must separately retain actual wait/exit and authenticate a complete result before adoption. A results payload cannot establish its own persistence or execution. No separate persistence finding is warranted for the stated scope.

## Handback

D1 requires a narrow harness remediation and fresh independent pass before any execution grant. No fixes were made in this review. Controller5's separate static protocol pass is clean, but this harness review is not a control result or runtime authority. Root authentication, an exact controls grant and actual observed outcomes remain separate gates. Source5 observation, premise explanation, integration RED, full Base, product repair and all final feature acceptance obligations remain pending. Review returns control to INT.
