# F409 extracted baseline5 method, affected pass2

Defects: 1. Smells: 0. Nitpicks: 0.

Q2419 and Q2420 are corrected. Q2421 is partially corrected: its missing binding is populated, but its required owner-provenance authentication remains absent for the newly current custody-only retention receipt. This review does not reject that actual custody update, require ordinary BODY qualification for custody, or approve execution.

## Scope and authentication

Read the successor HANDOVER first, then complete FINALIZE.py and POSTAUTH.py, RUN.py, bindings, beforeimages, complete forward/inverse diffs and seals. P below is `.claude/scratch/F-X409-extracted-baseline5-preparation2-Q2419-Q2420-Q2421-20261204`. F and A are its `ROOT-TEMPLATES/FINALIZE.py` and `ROOT-TEMPLATES/POSTAUTH.py`. U is its `RUN.py`.

All54 sealed members and all INPUT-PINS.json references match their full bytes/hashes. All three complete forward and inverse diffs exactly match their actual before/after files. Python source was parsed as text for syntax only. No template/helper was imported or executed. RUN is exactly the reviewed38395-byte baseline, SHA-256 `a139ac03bce9b3c4c8aab9e3373881e18f651a2af760fa54ac29b019e91e4e22`. The complete source manifest, tracked8190, source7/355, config30, HLD5, raw/stage index, worker plan and progress are byte-identical to pass1. Unchanged assessment from the prior pass is reused on that basis. No product-source verdict is added.

## Finding

### D1. Q2421 remains open: current retention acquisition omits actual custody owner authentication

F:56-61 hashes the actual current224 receipt, hashes its224 map entries and records the live pointer plus receipt. It never reads or pins the pointer's owner receipt, compares its actual session/wait/release, or authenticates the custody authorization and final manifest. U:235-237 repeats only live pointer equality, receipt hash and exact map equality. POSTAUTH reuses that same nested guard at A:42-43. Consequently the method can declare current retention authenticated while its actual owner/wait or custody authorization is absent or changed.

This now has a concrete distinct seat. The current pointer's owner is `.claude/scratch/F-X387-Q2418-historical319-custody-preparation1-20261204/ROOT-CUSTODY1/AUTHOR-OWNER-WAIT.json:1`. Its genuine37940/84bdc4 owner is released with outer1 and explicitly custody-only. That directory's `ROOT-AUTH.json:1` records failed BUILD postguard, no CAT/BODY and no qualifying compiler/role projection. Its `ROOT-CURRENT-RETAINED224.json:1` preserves an authorized same-path historical319 BUILD transition and explicitly denies a qualifying compiler/role update. These actual records support custody, not ordinary feedback. Hashing only the map receipt does not authenticate those separate records.

Bind and authenticate the actual custody owner/wait, actual custody authorization and final-manifest membership using their real schemas, then retain those metadata pins at repeated guards. Preserve its no-qualification meaning. Do not demand successful BODY, invent ordinary feedback fields, rehash an unauthorized replacement, or change the genuine current map to address this gap. This continues Q2421 under its actual acquisition-custody requirement. No new tracking identifier is requested.

## Closed affected findings

Q2419 is closed in the reviewed successor. A:55-65 requires all five guarded children, BUILD/CAT success, both complete ordinary BODY groups, no STOP, normal END/finalguard and personally waited outer/body agreement. A:83-89 uses the same complete predicate for a qualifying compiler receipt and completed baseline artifact projection. Complete ordinary BODY101 with outer1 remains failed feedback. Incomplete or STOP execution retains attempt/release and explicit disposition without a qualifying compiler projection.

Q2420 is closed. F:77-95 separates actual upper46140 identity schema from affected-layout20049 coverage-only ROOT-AUTH. It authenticates the real owner/wait, Q2415 supplement, actual ARTIFACT/Cargo row, original BUILD stdout, exact catalogue/body argv and genuine CASES result against final-manifest members. F:102-110 retains current layout original/copy, historical Native original/copy and historical layout copy strictly. The mislabeled historical new-whole scalars are explicitly excluded from authority. No missing20049 identity keys are invented.

The null-binding portion of Q2421 is corrected. F:58 now populates actual retention_acquisition.state_value and receipt before U consumes them. F:59-60 rechecks live pointer and exact map agreement before fresh target acquisition at F:117. Parent ENV/tool/config qualification also precedes that target creation at F:113-115. D1 above retains Q2421 for its still-omitted owner provenance, rather than claiming the null binding recurred.

The method retains one two-libtest BUILD, both positive catalogues before both whole BODY groups, exactly lower4/layout1 and maximum5 children. It creates no old-original transition authority, substitutes no normal executable role, guesses no same-F409 predecessor and advances no compiler or role automatically. Dynamic GLOBAL, six normal roles and current224 must be freshly bound after actual Root custody reconciliation. The source plan remains30358 bytes, and no Q2417 behavior amendment or repaired F409 acceptance is inferred from baseline execution.

END. Only this review file was written. No remediation or execution was performed.
