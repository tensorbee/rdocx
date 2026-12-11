# F-X387 Q1725 and Q1726 baseline continuation, pass 1

**Scope:** Read-only provenance comparison of two existing LOCAL test failures. This is a distinct continuation after Source36 local causal pass1. No review of the author's execution helper, new runtime, moving worker source or remediation.

**Verdict:** Two existing test-oracle defects, Q1725 and Q1726, confirmed against the ordinary baseline source. Zero newly established production defects, zero new finding IDs, zero smells and zero nitpicks. Neither failure authorizes changing old production behavior to satisfy the test.

## Authenticated epochs and hashes

Ordinary `git show` authenticated these full commit/tree identities:

- Claim Base 50ffcf4fb237ab8f41f3adb6d9367340e859169e, tree 5a8b695abc2c81064926784573263cade6afb136.
- Worker metadata HEAD bef4ff6611bfc0061a78ea66673a30f44b55496e, tree 8c9cf5e29cac6157cfce974b3c4d1b807102ecb4.

Their `crates/rdocx/src/comparison.rs` blobs are byte-identical, 2696003 bytes, SHA256 31c31b7401800e40278c8be80a4a65840cde048f600703f47a2676f0df46ecc4. HEAD is a metadata checkpoint, not the later dirty implementation. Current comparison means the immutable Source36 packet AFTER-comparison.rs, SHA bd1a1ef6784980f186a89505521558d3472811fa5ca11c65598a21d786d2babd. No Source37 working file was read.

Function hashes cover the declaration through its closing brace with final LF:

| Function | Base and metadata HEAD lines, bytes, SHA256 | Source36 lines, bytes, SHA256 |
|---|---|---|
| modeled_paragraph_run_spans | 31527 to 31625, 4650, ab4c1c5a3fc3e51db111cfe4a005f3f28f658944519231feec5ee4e232470094 | 41866 to 41964, same bytes and hash |
| guard_source_body_at | 10035 to 10173, 5255, 6195eac45cd33d284e5ab06c6a6dddeefb4437dc320f48a05b00c56a985796c4 | 16467 to 16839, 16958, bdc921981701981e79bf1ab12fa555f2910354fcc1e362edc69b64b6fc43e953 |
| project_source_body | 10498 to 10583, 3244, fd8b2433d940ec8cfc487d844e28489eb5fced14f50160dd4b496c2c6c721793 | 17174 to 17261, 3304, f6c1f9859745aad45d4f1a1678218ed790f6de98edf9c87e6afe5366173880dd |

Baseline citations below name `crates/rdocx/src/comparison.rs` at either authenticated commit. Source36 citations name the immutable packet explicitly. No baseline files were written to scratch.

## D1, Q1725: PAGE-to-DATE does not establish the claimed old error

`crates/rdocx/src/comparison.rs:31545` at Base50ff and metadataHEADbef4.

`.claude/scratch/F-X387-Q1709-source36-20261130/AFTER-comparison.rs:45582`

The exact span helper is unchanged across baseline and Source36. Its exact raw-source search is conditional. Failure to find that raw text does not itself return Err. The function falls through to physical Field run-count correlation at baseline :31568, checks available runs at :31606, then returns the projected spans at :31624. The corresponding Source36 code is :41907, :41945 and :41963.

Therefore the changed PAGE-to-DATE text in this test is not source-backed evidence of an old helper error that F387 removed. The actual Source36 Ok([76..300]) is consistent with the inherited geometry algorithm. The authored unwrap_err at :45583 blocks the intended malformed-later-property and first-error checks before they can execute.

This establishes an unsupported old-error premise, rather than a demonstrated new production acceptance or reordered validation. No actual pre-F387 test was run, so this report does not invent a historical execution of this literal. Constructor behavior and later semantic checks are not proved equivalent merely by hashing this helper. The narrower conclusive fact is that this helper's fallback and rejection rules are exactly inherited, and the fixture does not establish the asserted mismatch refusal from them.

Retain the literal and current Ok as applicable existing-output characterization. A separate changed-contract review should select a genuinely well-formed shape/ownership failure for the error-priority discriminator, with an actually established old error and later competing error. Preserve the original failed assertion as historical evidence. Do not add instruction rejection to this geometry helper solely to turn this test green, and do not claim its unvisited validation tails have passed.

## D2, Q1726: two source-consumer scans are inherited, not an introduced duplicate pass

`crates/rdocx/src/comparison.rs:10074` at Base50ff and metadataHEADbef4.

`crates/rdocx/src/comparison.rs:10509` at those same commits.

`crates/rdocx/src/comparison.rs:12317` at those same commits.

The baseline guard already captures its initial SourceSnapshots with body at :10074. It then calls project_source_body at :10147. That separate consumer constructs properties_only snapshots at :10509 and calls body at :10513. Its paragraph walk still reaches direct_word_element_spans(xml, "sdt") at :12317, outside the !properties_only block ending at :12316. It recursively visits matched control content at :12365. Thus the property-source projection did not exempt its control discovery in the old source.

The consumers are substantive and separate. The first capture feeds source-faithful guard identities and metadata at :10084 and :10114. The second collects actual paragraph empty-property sources at :10519, removes only corresponding raw extra-property material from its analysis clone at :10533, then builds the postcondition signature. Removing the second body or its control descent could lose required nested property-source discovery and its Result ordering. The baseline does not establish that every empty-input scan is irreducible, but it does establish that this consumer is not a newly introduced duplicate and cannot simply be deleted as remediation for Q1726.

Source36 retains both consumers at :16513 and :17190. The new paragraph_control_spans helper at :19836 contains one control_censuses increment at :19846 and is called unconditionally by the paragraph walk at :20394. It adds Field-owned partition checks around an already existing direct-sdt scan. There was no control_censuses field or paragraph_control_spans function in the baseline blob. Hence the old source establishes two scan sites in the caller closure, not a historical numerical counter receipt.

The actual Source36 reset and count=0 failure at :45921 and :45943 measure both current calls. Actual 2 is not explained by stale TLS or an inferred nonzero iteration, and is not evidence that F387 added a second snapshot pass. The expected 1 omits an inherited consumer. Current evidence therefore classifies Q1726 as a source-accounting oracle defect, not an established newly duplicated production read.

A separate contract-reviewed accounting amendment should derive units from both real consumers and any separately required recursion, preserving actual count 2 at this input and all old reads/errors. It must explain the units before changing expectations, rather than learn a constant from output or hide work by moving the counter. Later nonzero, nested, clone and refusal-prefix assertions remain unvisited. This report neither changes their counts nor approves a generic multiplier.

## Boundaries

The original actual Source36 LOCAL failure receipts remain unchanged. This source comparison supplies no new native pass, resource proof, semantic RED, source authority or provider completion. Q1724, Q1727, Q1728 and Q1709 retain the findings and unknowns of the ended causal pass. No production optimization, new rejection, oracle patch, Rust proposal or execution is authorized here.

Zero smells and zero nitpicks. The review ends at this file.
