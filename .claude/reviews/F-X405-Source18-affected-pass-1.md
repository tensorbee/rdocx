# F405 Source18 Q1774/Q1775 affected review, pass 1

Result: **0 defects, 0 smells, 0 nitpicks** in this bounded repair. This is not a full working review or a completion gate.

## Authentication and applicability

Authenticated all 37 members of `.claude/scratch/F-X405-implementation-checkpoint18-20261201/MANIFEST.json`, SHA-256 `a95ceba25ab029cd99f7b9f10251854fefcfb6201a6355a516c16e2087007e1b`. All current 355 source hashes and modes, 30 configuration pins and five HLD pins match. The three inverse replay images equal their before images. Current progress matches `aa73933816261be7c777f8ed3f502446a1652b2243b74b6468dd6960d47ff52a`. The operative Root plan remains `eeb29f0b61cdd01b00f53ddd2a7d64b395f8464711cac1df8a92561f153a9f13`. The worker plan is historical.

Reviewed the entire three-file delta and affected substantive definitions, callers, ownership, writer errors and test premises. Source17's assessment of unchanged selected save blocks remains applicable by exact source preservation. This pass independently assesses the Q1774 and Q1775 repairs, including the actual additional lower callers exposed by Source17 CHECK. I authored neither these repairs nor their new control.

The packet's pinned Source17 CHECK manifest, stderr and outer END authenticate. Its two production missing-parent diagnostics and one old Inline test diagnostic are actual compilation failures, not semantic RED. Native compilation was blocked by the lower failures, so its flush diagnosis remains source-proven rather than compiler-proven at that epoch.

Source citations below are relative to the frozen packet's `after/` directory unless otherwise stated. No compiler or runtime was run in this review, and no Source18 compiler result is credited.

## Affected repair assessment

Q1774: At `crates/rdocx-oxml/src/document.rs:8017` and line 8801, both note publication paths obtain `self.body_capture_work()` before the mutable Word output lease. They pass `Some(&capture)` to the actual note writer at lines 8032 and 8811. The handle implementation at line 7012 clones the existing Scoped operation identity. It neither derives Body capacity from template work nor acquires a new root. The handle owns its shared state for the whole emission and coexists with the independent Word output lease. Existing origin validation, registration, drawing preparation and old writer Result order remain in place.

The old independent Inline test now passes explicit None at `crates/rdocx-oxml/src/text.rs:36847`, preserving its ordinary error comparison. At `crates/rdocx/src/document.rs:33968`, the ordinary flush call now supplies absent template writer, actual read receipts and actual capture in the three positions required by the definition at line 35197. These changes close the identified caller migration gaps without inserting independent owners under Some.

Q1775: `crates/rdocx-oxml/src/document.rs:16785` now distinguishes an actual inherited capture from the ordinary absent-work, absent-capture route. Some uses the substantive paragraph core with the same parent. None calls the original `paragraph.write_xml_core` adapter at line 16792. That adapter, retained at `crates/rdocx-oxml/src/text.rs:23568`, acquires the whole held Paragraph, forwards its owner and finishes before success. The previous namespace census, model admission, source-context construction and Word work branch remain ahead of this selection. No new predicate, Source permission or changed old error prefix was introduced.

The new control starts at `crates/rdocx-oxml/src/document.rs:16962`. It asserts the real parsed Paragraph and foreign-word branch before comparing ordinary and inherited bytes. It resets the existing acquisition observation between operations, requires ordinary acquisition/completion, and requires no inherited acquisition. The same clear parent then preserves an actual output writer error on both routes. Repeated actual frame writes, rather than a counter setter, establish sticky inherited refusal. The refused paragraph checks no output and no new owner, followed by a healthy independent None partner.

The producer path is substantive: `body_frame_xml_with_body_work` at line 16630 forwards Some into `write_part`, and paragraph preparation at `crates/rdocx-oxml/src/text.rs:23651` checks that same parent's namespace admission before publication. The control does not infer permission from byte equality or manufacture credit from generated output. Its constructor, depletion bound and full assertion tails are nevertheless uncompiled and unrun. This is a source-backed discriminator, not actual GREEN or restoration evidence.

All old test names, ordering, literal and numeric sequences remain preserved. The three actual Field controls and six status units are unchanged, as are comparison, properties, the original 30-row material and four Q1719 gates. The disclosed function-name census adjustment accounts for the test-local `Write::write`. It does not alter the unrelated existing method or confer Cargo credit.

## Disposition and limits

Defects: **0**. Smells: **0**. Nitpicks: **0**.

The identified Q1774/Q1775 source defects are closed by this affected static assessment. A separately authorized Source18 CHECK and actual directed test execution remain necessary. Q1776's unavailable C10 record setup is unchanged, separately declared debt. No C10 body, profile or pass is credited here. The other Source17 coverage limits, full F405 provider scope, HLD, LOCAL, full working review and scoped/final gates remain pending. This review ends without repairs or execution.
