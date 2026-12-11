# F352 Q497 Native namespace contract review, pass 1

Independent finite contract assessment. Result: **0 defects, 0 smells, 0 nitpicks**.

I authored adjacent F352 Body preservation, opening-error-order and Q493 capture/census analysis. I did not author Ruby's Q497 proposal or execute Root's Native run. This pass assesses that separate proposal against the frozen source and actual recorded failure. It does not reassess or approve my Q493 proposal.

## Evidence and authentication

Read the complete Q497 HND, CONTRACT and PINS, the complete 933-line Native stderr and stdout, and the relevant frozen helper, caller, current Body writer and namespace merge implementations. Authenticated all ten Q497 input pins and both output pins. CONTRACT SHA-256 is `698cff8b1bd8f3036bbaa2c783f8a047a341b83b5c233f0c24fd1c1e0c8b3a38`. PINS SHA-256 is `73ff1906e0ceea1ef03652d1dd4f4e3fd991871d386490429d23d42e08acbf05`.

Authenticated the Native runtime manifest `dd54e6eef3af43d5e43ea5f3149432f5673288d997cc9f122c2f88be51d34fda` and all 16 listed members by size and hash. The three relevant source images match its INPUTS5567 rows. The pinned sole F352 revision is `a2102f20eaf3b6eab6f6b8cbf14cdc6aeff19bafc3d9a6010f90390cf8a98f72`. These are frozen-evidence checks, not fresh live-source or execution claims.

Source abbreviations below:

- ND: `.claude/scratch/F-X352-q460-q463-shared-owner-source-prep-20261121/prepared/crates/rdocx/src/document.rs`, SHA-256 `6aa4f0649578f2d5fa7a587a276e4efbd303903b95cb430372340642cd1eb6fb`.
- LD: `.claude/scratch/F-X352-q492-opening-error-order-source-revision2-20261121/prepared/crates/rdocx-oxml/src/document.rs`, SHA-256 `0e1af9ace178de46955d6f12630a0c1b5bd48fcf0b1976d7b19ac2255b7d1d07`.
- LT: `.claude/scratch/F-X352-q460-q463-shared-owner-source-prep-20261121/prepared/crates/rdocx-oxml/src/text.rs`, SHA-256 `5d96e6587bfbd606049aadd0b233800b6da8f4c9f77a57e1ff2f4d0e61c45b34`.
- Contract: `.claude/scratch/F-X352-q497-native-namespace-contract-20261121/CONTRACT.md`.
- Trace: `.claude/scratch/F-X352-q460-native-owner-run-20261121/body-01.stderr.log`.

## Assessment

The reached-stage attribution is supported. Trace:900 records successful normalization of the earlier setter. Trace:926 records the later incoming bytes, Trace:927 records its scoped Source, both with R/B present. Trace:928 records the shadowed-k refusal and Trace:929 the held receiver. ND:18084 checks the current installed declaration arrays before normalization and installation. ND:3343 rejects the first Body declaration unconditionally, while ND:3418 has no canonical k entry. The contract correctly separates that actual refusal from its static explanation of required k materialization and avoids claiming a complete output transcript or final incoming declaration order (Contract:9, Contract:13, Contract:15).

The proposed replacement is concrete and narrow. Contract:27 retains the existing private signature. Contract:37 replaces only the unconditional Body-first rejection with declaration-order canonical URI conflict classification, followed by the unchanged root loop. Contract:52 explicitly selects the resulting first-genuine-conflict diagnostic instead of promising old error-string equivalence. This admits retained custom/default and matching canonical Body declarations while preserving the reserved-prefix conflict boundary. No fixture-specific k waiver is proposed.

That distinction has an actual owner basis. LD:14247 retains Body admission, LD:14260 merges the current Body record onto its own wrapper, and LT:1482 explicitly retains Body declarations rather than applying the ordinary owner omission rules. The root has a different policy at LD:14998, so keeping the existing root-default and canonical-root checks is necessary. Contract:49 preserves the scope-aware root-default scan, including conservative unknown/malformed outcomes. Contract:54 preserves actual producer/current-owner checks and requires a concrete counterpath before widening a consumer whose producer does not retain the Body scope.

All four helper consumers are covered with their distinct consequences: the setter before normalization at ND:18084, changed-model flush before serialization at ND:33283, local-edit classification at ND:4721, and unsavable diagnostic computation at ND:43241. Contract:58 through Contract:61 preserve those positions, nested-owner fallibility, typed-unchanged behavior and real cache invalidation. ND:8238 and ND:8253 retain actual package identity and declaration qualification for local-cell facts. The separate Body-declaration optimization refusal at ND:31957 remains explicit in Contract:64 and is not removed or credited as new reuse.

Contract:66 acknowledges the new linear declaration traversal and temporary prefix allocations. It does not treat this semantic classification as a Source grant, resource allowance or free work. Contract:70 and Contract:72 require actual current full/frame/item/standalone preservation, canonical and custom/default controls, later-conflict ordering, direct current-record mutation qualification, held-error state and unchanged original tests. Contract:74 leaves the original S2 section, Continuous, save and reopen requirements outstanding after this reached refusal. These are implementation and runtime obligations, not outcomes earned by this contract review.

## Findings and boundary

- Defects: 0.
- Smells: 0.
- Nitpicks: 0.

The contract is sufficiently concrete for Root to select this bounded Native classifier repair and its controls. No source implementation was reviewed or changed here. No Rust or new execution occurred. Q493 glossary capture/census remains separate and unapproved by this pass. This report grants no SourceReady, funding, provider, formal or final acceptance credit.
