# F405 Source17 selected-save incremental review, pass 1

Result: **2 defects, 0 smells, 0 nitpicks**. This is an affected implementation review, not the full working microscope or provider completion gate.

## Binding and scope

Authenticated all 56 members of `.claude/scratch/F-X405-implementation-checkpoint17-20261201/MANIFEST.json`, SHA-256 `ebb93a991137a481457cfc9f91104c95ecaa58ac09c507f608bdc313ad8415d6`. The current worker matches all 355 source hashes in `SOURCE355.after.json` (`02ea328d07d11a345165bfea9363a43f67c4b622d24443092f1c045954909fb6`), all 30 configuration pins and all five unchanged HLD pins. Progress matches `165e91cae6b86ee382c81e82b6ff23a04bab213840190312a86c0b00da6f2b57`. All eight inverse replay images equal their before images. The operative Root plan is `eeb29f0b61cdd01b00f53ddd2a7d64b395f8464711cac1df8a92561f153a9f13`. The worker's older plan is historical.

Reviewed the complete eight-file selected save delta, its substantive callers, the 1127 occurrence rebind and 75 plus 14 edge rebind, lower status observation and all 13 new controls. These files are lower comments, document, drawing, footnotes, glossary and text, plus Native building_block and document. Other 347 source files remain exact. The prior Q1757 contract pass 4 applies as the adopted design baseline. I authored neither this implementation nor that proposed contract. My earlier 30-row upper regression material is excluded from independent assessment except for byte preservation.

All source citations below identify the frozen packet's `after/` images unless marked `before/`. Their suffixes are the actual worker paths. No compiler or runtime was run during this review. No Source17 CHECK outcome was supplied before this report.

## Defects

### D1. Ordinary staging calls the migrated flush method with four arguments

At `.claude/scratch/F-X405-implementation-checkpoint17-20261201/after/crates/rdocx/src/document.rs:33968`, the ordinary staging arm calls `self.flush_to_package_in(read_receipts, None, None, capture)`. The actual definition at `after/crates/rdocx/src/document.rs:35197` accepts three operands after `self`: template writer, read receipts and capture. The neighboring template arm at line 33966 supplies those three operands correctly.

This is an introduced caller migration blocker, independently visible from the signature. Besides the extra operand, read receipts occupy the template position. The ordinary arm must preserve its absent template writer and actual receipt and capture operands using the declared signature. Resolve this caller closure before qualifying the selected save implementation. This static finding is not a compiler receipt or semantic RED.

### D2. The ordinary foreign-word paragraph path loses its existing Body owner

At `after/crates/rdocx-oxml/src/document.rs:16781`, the `work=None` foreign-word paragraph branch now constructs only `WordOperationWork::model_fields` and invokes `write_xml_core_in` directly with the optional capture. A genuine ordinary caller reaches it with both `work=None` and `capture=None`: `body_item_xml_with_ancestor_declarations` calls that combination at `after/crates/rdocx-oxml/src/document.rs:16665`.

The corresponding old branch at `before/crates/rdocx-oxml/src/document.rs:16691` instead called `paragraph.write_xml_core`. That actual adapter, retained at `after/crates/rdocx-oxml/src/text.rs:23568`, acquires the whole held Paragraph via `acquire_model_capture`, passes `Some(&capture)` through substantive emission, and calls `capture.finish()` before success. The new direct call bypasses that acquisition and finalization on the ordinary None route. A Word field-work owner supplies neither the missing Paragraph Body capacity nor its sticky refusal gate.

This changes a pre-existing independent operation, rather than merely adding same-parent transport. It conflicts with the whole Paragraph adapter rule at `.claude/plans/F-X405-design.md:655` and the ordinary ownership contract at line 667. Using the direct core when an actual inherited capture exists is appropriate. The genuine None route must retain its old independent adapter behavior and old Result precedence. Do not repair it by inventing capture credit from generated output or by acquiring a second owner under Some. This requires ordinary and inherited foreign-word paragraph controls that distinguish owner acquisition and sticky refusal without changing the old namespace/error prefix.

## Other affected assessment

No additional defect was established in the reviewed selected paths. The status method releases its state lock before recording actual observations, distinguishes clear/refused/unavailable, and does not finalize or renew the parent. Its six units describe actual status reads and owned error String storage. The new lower companions generally preserve None facades and send an actual borrowed parent into substantive parsing, emission, namespace replay, recursive controls and related-story work. D2 is the identified exception.

The debug helpers retain actual primary and reference operations and both saved producers in order. Clear comparable results retain the old semantic assertions. Nonclear status does not confer equality or Source authority. An escaping primary old error remains primary, and a reference refusal is returned before otherwise successful acceptance. Fresh proof, kept cache, secondary canonicalization and flush assertions use actual status snapshots rather than treating a helper name as a terminal producer. No additional selected None hole was established from the complete changed blocks and caller rebind.

The original test names, literal and numeric sequences, original upper material and four Q1719 gates are preserved. The three actual Field controls are byte exact. The new lower status control and 12 Native controls are authored evidence only. Their constructor, held-slot, branch, multiplicity, producer and near-limit premises require actual qualification. In particular the declared C2/C6 profiles, C7 actual near-limit caller, C10 negative, C11 retained/proved/related paths and C12 reparse-only/count obligations are not credited as passed. Their declared unfinished coverage is not converted into another incremental code defect.

## Gate disposition

Smells: **0**. Nitpicks: **0**.

Source17 is not ready for implementation acceptance because D1 and D2 remain. Static syntax and inverse checks provide no compilation or behavioral credit. Earlier Field and restoration runtime evidence remains historical for unchanged code only. Full F405 LOCAL, HLD, full working review, scoped verification, remaining provider consumers and final completion remain pending. This review performed no source repair and ends at this report.
