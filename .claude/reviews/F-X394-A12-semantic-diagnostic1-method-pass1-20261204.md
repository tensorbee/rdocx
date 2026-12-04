# F-X394 A12 semantic diagnostic method pass 1

Independent audit of different-author diagnostic preparation2. Read HANDOVER first, complete diagnostic, bindings, grant and method, original public/S2 source and both actual subject failure results. No diagnostic was imported or executed.

## Result

- Defects: 2.
- Smells: 0.
- Nitpicks: 0.

The bounded diagnostic is not ready for execution until these method defects are corrected and independently assessed. Neither finding classifies an original product failure.

## D1. The proposed child loses the original isolated, non-bytecode invocation

`.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/METHOD.json:3` proposes only runtime Python plus DIAGNOSTIC.py. It omits both -I and -B. The actual original SUBJECT/AUDIT/CLOCK argv includes both flags at `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-INSTALLED-SUBJECT-CONTROL-ROOT-FINALIZED2-Q2379-20261204/PHASE-CAPTURE.py:33`, and its launcher separately supplies PYTHONDONTWRITEBYTECODE=1 at `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-INSTALLED-SUBJECT-CONTROL-ROOT-FINALIZED2-Q2379-20261204/PHASE-CAPTURE.py:38`.

This is a concrete invocation difference, not a future missing receipt. The new script checks interpreter prefix/version and the eventual rdocx package path at `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:16`, after standard-library imports have already occurred at line1. Those checks do not restore isolated interpreter behavior. The proposed METHOD does not declare the original no-bytecode environment override either. Dropping that protection can let the standalone import create bytecode in the installed site whose complete inventory must remain unchanged. Original pre/post hashes cannot retroactively make that a faithful invocation.

Recommendation: preserve the original runtime invocation by including -I and -B in this sole diagnostic argv, and declare the same already qualified targeted parent environment/no-bytecode handling in Root's separate launch. Keep fresh Root pre/post installed/source/wheel guards and the separate max1 grant. Do not reuse the original phase authority or add an installer/probe child.

## D2. Structural differences discard comments and processing instructions retained by the original oracle

The diagnostic's `tree` uses insert_comments=True and insert_pis=True at `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:24`, but `xml_diffs` bypasses it and calls default ET.fromstring for both parts at `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:48`. Those default trees omit comment and PI nodes. A changed or removed comment/PI can therefore produce total_differences=0 even though the same content differs under the original body canonical comparison.

The original SUBJECT explicitly retains those nodes at `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-INSTALLED-SUBJECT-CONTROL-ROOT-FINALIZED2-Q2379-20261204/SUBJECT.py:67` and classifies them as stable #comment/#pi tags at `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-INSTALLED-SUBJECT-CONTROL-ROOT-FINALIZED2-Q2379-20261204/SUBJECT.py:63`. This discrepancy matters to the selected unedited open/save and unchanged-neighbor research, because the actual original refusal at canonical comparison line148 is still unclassified. It is not a claim that comments or PIs caused that refusal.

Recommendation: use the original comment/PI-retaining parser for the diagnostic XML/rels difference walk as well, with stable tag labels and the existing privacy-safe text/value summaries. Preserve max200 details, full counted differences and truncation reporting. No additional product parse/call, oracle relaxation or semantic acceptance is needed.

## Authenticated evidence and scope assessment

HANDOVER3840 SHA-256 `0777000cd6a83d09378c8b359a6a3b1212f5d81f2aeed4e4ee8e149fa5c849c1`.

DIAGNOSTIC9147 SHA-256 `0c907cbc5eee63265f78efb5def10a9b56b63dbe6c7279d8a8b942573b7623a3`.

Manifest9 SHA-256 `72941d67335fcc072b9b2c5ff130f8418ecc50098663a80aee10aab60630a222`.

Authenticated all nine manifest members and all 12 original input/evidence pins. Parsed the script AST as text only. Independently applied the complete revision2 forward and inverse patches against the whole preserved preparation1/current scripts, recovering both exactly.

The script's two-input roster comes from the exact pinned original SUBJECTS. Each input hash is checked before use. It recomputes the original direct-p selection and requires the same slots/ordinals at `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:72`. Its fresh control rows make three successive insert calls and three successive append calls, and its separate fresh note row attempts one footnote. The attempt count increments immediately before each primary call and is bounded by14. There is no retry, timing clock, warmup, repaired expectation or original nine-phase runner mutation. See `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:60`, `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:73`, `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:81`, `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:93` and `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:99`.

The added unedited observations retain original raw slot, ordinal, actual find_content_index and raw/facade counts. Mismatch is recorded, not used to adjust the selected subject. Real exceptions and held/fresh/returned/current/reopened observations remain diagnostic facts rather than a stale-owner waiver. See `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:64`, `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:68`, `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:85` and `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:89`.

Text and exception messages are emitted only through hash/length/whitespace summaries, with part names hashed and attribute values summarized. The permitted note identifier is numeric/decimal, while other representations are hashed. No raw document text, attribute value or input path is added to the diagnostic result. Its fixed completion line contains counts only. See `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:20`, `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:37`, `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:45`, `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:94` and `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:102`.

Read both actual original RESULT files. Creative control calls reached three entries before unchanged-body assertion148. Its footnote row has zero entries and assertion143 without the returned ID or paragraph values. Taylor insert and footnote rows fail original owner-slot assertion111 before recording a call, while append reaches three entries and assertion148. These frontiers remain failures. No observed footnote conjunct, product cause, corrected oracle or accepted local branch follows from this preparation.

## Remaining authority and acceptance limits

Root must finish and authenticate the original POST-AUDIT before any separate diagnostic grant. This packet's grant is false, bindings.ready is false, POST-AUDIT pin is NULL and METHOD session/wait/exit/pre/post fields are NULL. Root remains responsible for full unchanged source/profile/wheel/site/input/role custody, its own launch and personal wait, raw child-END/streams and actual postauthentication. The script's local checks are not a replacement for that boundary. See `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:9`, `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/DIAGNOSTIC.py:13` and `.claude/scratch/F-X394-current-readiness-reconciliation1-20261129/A12-SEMANTIC-DIAGNOSTIC1-PREPARATION2-20261204/METHOD.json:13`.

The original canonical body refusal, owner-slot mismatch and footnote conjunction remain unaccepted. No5ms/relative policy, latency, full A12, whole-story/provider, public/synthetic or final gate acceptance is supplied. No file outside this review was written.

END review lease.
