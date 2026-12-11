# F358 Parsed admission runtime comparison, pass 1

Defects: 1 product defect, already registered as Q399. Evidence defects: 0. Smells: 0. Nitpicks: 0.

Disposition: the actual comparison demonstrates a bounded current Parsed writer-admission regression. Historical P0/P1 and current P0 pass. Current P1 reaches the public writer and refuses. No output-policy choice, outer retirement-lock result, production fix or whole-feature approval follows.

## Authentication and actual execution

Read both runtime HANDOVERs and the prepared source packet and independent source review. In the citations below, historical means `.claude/scratch/F-X358-parsed-pre-core-run-20261121/`, current means `.claude/scratch/F-X358-parsed-current-run-20261121/`, and prep means `.claude/scratch/F-X358-parsed-admission-source-prep-20261121/`.

Authenticated all17 historical and16 current manifest members by actual length and SHA-256. Manifest identities are respectively 25732121585614e37603e25a7ac91b938da30d80b0b8b26e9051c9b8994df338 and 9beb5bbf6a640e1018c0e3610818c221fe77049a71d5b5a8a79d761abf2c1e95. Also authenticated all46 source-preparation members against `prep/MANIFEST.json:2`.

Each actual runtime INPUTS roster has5567 unique paths and exactly matches its reviewed prepared roster, including the six complete retained source snapshots. Across epochs only the six documented lower files differ. The complete P0 and P1 function slices match their selector hashes and lengths in both actual prepared text images, and the shared addition has the recorded identical hash. Historical text is dbef003c7560189bb4c8bda1a0b02b7e4060d0cefd26b52353d9d2cc3b251452. Current text is febd8c420724dcf51eec383d28247d942c6c521ca851a3627804bd9b14e40b00. Evidence: both `INPUTS.json:1`, both `SELECTORS.json:2` and `prep/SELECTORS-AND-COMMON-BODIES.json:2`. A fresh read/hash comparison also found all5567 current installed files equal to the current runtime roster. Historical installation is authenticated through its sealed full-input record and retained snapshots, rather than a new live historical-tree comparison after replacement.

Both raw Cargo JSON streams end with successful build-finished records and contain no compiler-message diagnostics. Each selected lower LIB executable is its actual nonfresh artifact with test profile opt1, debug assertions and overflow checks enabled. The actual artifact object in each compile-result record occurs in that epoch's raw compiler stream. Saved executable hashes match 5ce57ab6d1067a4dd9f47f9bfa09c1572ae9f4b7c633eb67f809a4c7f220c9dd historically and dda494034ae10eb6e25bdf5c89a832c2560626fa10bb70d4337b134befd31d91 currently. Commands use the private manifest and dedicated target from the recorded canonical working directory, not a claimed private execution directory. Evidence: each `compile-command.json:1`, `compile-result.json:1` and `compile.jsonl:1`.

Historical compiler64789 ended5ef913 exit0, cataloguec46ae5 contains both exact selectors once, and bodies3efe0c/26be4f each report one passed test. Current compiler62692 ended9abb3a exit0, catalogue14f797 contains both exact selectors once, P0 body642a0f reports one passed test, and P1 body493136 reports one failed test. These terminal identifiers and exits are retained in each `RESULTS.json:1`. The matching raw nonzero-test summaries are in each `body-1.stdout` and `body-2.stdout`, and exact membership is independently checked in each `discovery.stdout`. No zero-test result is credited.

## D1, Q399: current public Parsed writer loses previously admitted scalar-update case

At `prep/current/prepared/text.rs:26157`, update_nested_field_sources requires its scanned immediate result spans to match the modeled complex/simple child counts. The current child getter follows parsed cached runs at :8051-8074, including the richer nested run traversal. The raw scanner at :26251 instead skips non-marker child subtrees, including Ruby, at :26300. This exposes a modeled-child versus physical span-census correspondence gap at the existing writer boundary, rather than an observed lock refusal.

The identical real P1 constructor is admitted in both epochs, with stored scalar empty, derived scalar empty and structural base A. It verifies unlocked Leaf syntax, an actual nonordered Parsed Complex Middle, natural Ruby and explicit properties. Only public pending.cached_result is changed to B. Historical public source_replacement returns Some728 and completes qualified-output and preservation assertions. Current public source_replacement returns MissingElement("nested cached field spans in owning complex field") and the body exits101. Evidence: `historical/body-2.stdout:9-14`, `current/body-2.stdout:9-19`, and the final uncaught failure at `current/body-2.stderr:26-27`. The actual own-work public entry is `prep/current/prepared/text.rs:8599`.

Impact: an admitted ordinary public cached-result update that completed on the retained pre-core generation now refuses on the current prototype, before qualified output can be returned. This confirms the narrow Q399 admission regression. It does not establish which final scalar/Ruby shape should be selected, nor authorize skipping validation or changing source/work authority. A remedy needs actual container-qualified child/span correspondence while preserving existing admission, work, errors and model atomicity.

## Reached controls and honest limits

P0 returns Some716 and completes retained Ruby property/program/lock assertions in both epochs. Its identical current and historical stdout hashes corroborate the unchanged control result. This is real unchanged Parsed publication evidence, not proof of updated Parsed universality. Evidence: each `body-1.stdout:11` and its final complete/pass records.

Both bodies in both epochs report five deliberately rejected observer variants. The corresponding caught panic diagnostics distinguish foreign roots, wrong property, wrong program, wrong lock and foreign property namespace. They are expected qualification events, not additional product failures. The positive observer runs outside the catch, while the public writer outcome is not caught. Source: `prep/COMMON-ADDITION.rs:201-217` and :251-280.

For current P1, pending-model equality/debug state, derived state, parsed result runs, source Arc identity and held debug state are checked after the writer returns and before the failing unwrap at `prep/COMMON-ADDITION.rs:263-269`. These checks are reached. Current P1 does not reach source/output nonempty checks, checked output reparse, qualified outer-program observation, output-shape logging or its final original/held/paragraph tails at :271-280 and :331-337. No credit is assigned to those unvisited assertions. The case contains no outer action, so no scalar-retirement or outer-lock finding is inferred.

Complete Parsed correspondence and output policy, scoped Source/resource funding, lifecycle/default/geometry/provider qualification, B1-B4 and formal/final gates remain pending. The existing current29 evidence keeps its own epoch. This comparison neither reruns that roster nor reclassifies historical execution as current acceptance.

Only this report was written. No source edit, compiler, test execution, process probe or remote operation occurred. Review ends here.
