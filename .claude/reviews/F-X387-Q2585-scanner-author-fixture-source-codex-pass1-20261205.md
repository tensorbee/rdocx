# F387 Q2585 scanner author fixture source review

Defects: 0. Smells: 0. Nitpicks: 0.

Independent affected source audit. Read `.claude/scratch/F-X387-Q2585-SCANNER-AUTHOR-FIXTURE1-20261205/HANDOVER.md` first, then whole changed body, unchanged shared helper, exact before/after and inverse, preservation/census/source pins and concrete revision reader. All43 manifest members authenticate. The whole Text prefix/suffix outside the one scanner body are byteexact. SOURCE17/355/TRACKED7109 differ only at Text, CONFIG30/HLD5 are exact, and the copied Source Text equals the afterimage. Production, helper and other38 whole bodies are unchanged. No runtime or moving-worker read.

The exact original body literal is retained as missing_author_body at packet `text.AFTER.rs:75135`. changing that variable name reconstructs the old literal byte-for-byte. Its ordinary/observed document parity, serialized parity and exact original revision bytes are asserted at `:75138-75147`. The direct complete typed constructor still refuses the absent author at `:75147`. This is source-backed: packet Revision `SOURCE/crates/rdocx-oxml/src/revision.rs:635-638` requires the attribute when require_author is true, and `:657-659` retains from_raw's true/None policy. No parser acceptance is widened or typed handback fabricated from opaque XML.

The supported positive adds only the actual required author at `text.AFTER.rs:75148`, then invokes the same substantive helper and expected count at `:75149`. The entire old helper invocation and later invalid-property/error/work suffix are byteexact. In particular the old ordinary versus observed error comparison and genuine reached protection work remain at `:75150-75155`. No old assertion is removed. The shared helper's old single-Run/no-materialized-Field and opaque carrier domains remain unchanged at `:74627-74665`.

This is a genuine positive-domain fixture correction plus explicit original-domain negative, with no production/Source/None/resource policy change. All39 and the selected5 roster remain source bindings, not runtime outcomes. The new/changed body is unrun and must receive actual Root feedback. Static affected-source assessment only. END.
