# F-X405, corrective shared Body provider, all aspects, pass 5

Reviewed the working diff against c4b0a4262, with 15817 insertions and 3336 deletions in 28 product and HLD files. The scope is the original Body account carried by the live template operation.

**Verdict** 1 defect, 0 smells, 0 nitpicks.

## Defects

### D2, note lookup loses the parent before owner closure

Recursive companion discovery supplies its current capture at `crates/rdocx/src/field.rs:14002`. The selected owner closure now uses that account, but the two preceding lookup operations still discard it.

- At `crates/rdocx/src/document.rs:49926` the endnote lookup goes through the ordinary note reader at `crates/rdocx/src/document.rs:50275`. Its parse can independently close retained namespaces while finding the selected ID.
- At `crates/rdocx/src/document.rs:49931` both footnotes and endnotes go through the ordinary story lookup. This calls `spanned_story_sources()` at `crates/rdocx/src/document.rs:41364`, which supplies an absent capture at `crates/rdocx/src/document.rs:41032`. It serializes the actual current main part at `crates/rdocx/src/document.rs:41043` before locating the requested note. A current main part requiring a declaration can spend those bytes outside the render's account.

The successful finite test at `crates/rdocx/src/document.rs:90949` selects a footnote and funds its final owner declaration. It does not distinguish an earlier paid main-part write or an endnote read. Exercise a cold main writer requiring a declaration and a selected endnote whose parsed content requires namespace closure. Verify finite work across lookup and closure, valid retry, and the priority of earlier note lookup errors. Preserve the existing ordinary entry behavior for independent callers.

## Findings closed

- D5. The Source remapper invokes the operation-owned wrapper before testing for empty identity edits at `crates/rdocx/src/field.rs:13569`. The optional header equivalence path now accepts the same capture at `crates/rdocx/src/field.rs:12096`. Its regression at `crates/rdocx/src/field.rs:33100` checks both the declined proof and the retained refusal.
- D6. The additive note, footnote drawing, and comment drawing fallbacks pass the capture at `crates/rdocx/src/document.rs:39935`, `crates/rdocx/src/document.rs:39991`, and `crates/rdocx/src/document.rs:40047`. The substantive note writer uses it at `crates/rdocx/src/document.rs:22347`, and both actual drawing writers and their namespace closers use it at `crates/rdocx/src/document.rs:32735`. The additive-note regression checks the package after refusal at `crates/rdocx/src/document.rs:90977`.
- D2's selected-comment legs now reach the contextual writer at `crates/rdocx/src/comments.rs:1213` and both individual rewritten comment writers at `crates/rdocx/src/field.rs:7776` and `crates/rdocx/src/field.rs:8303`. Pass 3's retry-cache fix at `crates/rdocx/src/document.rs:10027` remains present.

## Evidence and hygiene

The recorded Native qualification passed 83 of 83 cases, including selected-comment output, selected-note closure, additive-note refusal, retry and Source companion custody. The newly added leaf-equivalence and authored-drawing cases were awaiting execution at review time. The scoped all-target Clippy run preceded those test additions. The F-X362-facing held model, scoped operation, inventory, ordinary fallback, and final publication paths were inspected. General Native operations outside a template render are outside this corrective review.

No extra OOXML child-order, panic or structural finding emerged. The prior superseded scripts and generated samples are absent. The export, baseline binary, and qualification logs serve active gates. No hygiene finding. Smells and nitpicks both have zero findings.
