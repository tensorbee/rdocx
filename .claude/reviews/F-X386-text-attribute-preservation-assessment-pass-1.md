# F-X386 text attribute preservation assessment pass 1

Bounded source and recorded Q839 failure assessment. No execution or source changes performed.

## Established facts and ownership

The recorded failure reaches the exact text-opening assertion after actual one RunPropertyChange, qualified direct rPrChange, prior-absent and no ins/del predicates. Its current-writer XML contains fresh state/MC prefixes and preserved paragraph obligations, but plain w:t without the local declarations or opaque attributes. See worker `.claude/scratch/F-X386-q839-body.stderr:699` and `crates/rdocx/src/comparison.rs:26883`. This establishes a failed current serialization observation. It does not locate the earliest loss or prove that the installed package has lost the source.

The ordinary typed text model stores only text and preserve_space at canonical `crates/rdocx-oxml/src/text.rs:1679`. Parsing w:t fills those fields at `text.rs:10393` and `:10425`, and its ordinary writer emits the text opening plus xml:space only at `text.rs:10857`. Thus source bytes, not CT_Text, must carry these opaque obligations. This is an existing model/writer limitation outside the new F386 state producer.

The existing unknown-text-attribute control previously cited is a real pipeline control, but its fixture embeds the text inside raw VML textbox content at worker `comparison.rs:30980`. Its identity and resolution checks at `:31885` and `:31921` do not establish equivalent ordinary body-run source retention. Likewise source_text_fragment preserving a supplied opening is a helper-level fact, not proof that the complete ordinary pipeline still supplies that opening. My prior carrier assessment overstated what those controls established.

There are distinct relevant byte owners. comparison_input clones and prepares the staged package before obtaining comparison sources at `comparison.rs:3453`. Comparison reads those prepared package bytes at `:1317`. The correlated publisher recovers actual typed child source at `:14333`, accepts consistent modeled content while retaining actual bytes at `:14382`, and publishes through preserve_run_source at `:20692`. The comparison installs tracked_xml separately from its parsed model at `:1457` and `:1464`, then reopens staging at `:1580`.

Ordinary current serialization is another owner. Opening creates a normalized model-writer serialization proof at worker `crates/rdocx/src/document.rs:30377`. MainPartBlocks serializes uncached ordinary body items using body_item_xml at `document.rs:11749`. serialized_main_part may return normalized proof bytes at `:31575`. Conversely the package flush can preserve the existing physical part when its parsed model is unchanged at `:33020` and `:33167`. Therefore a plain current-writer w:t does not by itself prove either preparation or installed-package source loss. These seams predate the F386 marker delta. No new producer defect is established by this record.

## Required finite qualification before selecting a repair

Preserve the current fixture, every child-local/opaque predicate and all existing receipts. Add only observations sufficient to identify the first differing byte owner, for both inputs where applicable:

1. Capture the constructed package main bytes immediately after from_package, and separately the clean current-main writer bytes. Require and report the actual text opening in each independently.
2. Capture the main package bytes returned by comparison_input before comparison publication. Report the opening, namespace use-site meanings and whether preparation preserved or normalized it.
3. After compare, capture the installed main package bytes separately from current-main writer bytes. Capture the actual pending to_bytes output and its reopened package bytes as distinct owners. Do not use one as a substitute for another.
4. If prepared source retains the opening but installed output does not, bind the actual RunSource typed slot and the generated tracked_xml at the existing publisher boundary. This distinguishes source-slot/publication loss from subsequent reopening or serialization. Do not add these deeper observations unless the earlier owner comparison requires them.

Keep hashes and exact openings sufficient to associate each observation with its actual owner and lifecycle point. Record the first missing attribute/declaration without treating earlier unobserved stages as passing. No new API, loader admission, fixture substitution or weakened assertion is justified.

The smallest repair depends on those facts. If installed package and saved/reopened source retain the complete opening while normalized current serialization omits it, repair the observer to read the actual proven current physical output at that lifecycle point and keep an explicit separate current-writer limitation observation. If preparation or publication actually loses it, repair that same ordinary source owner and add a plain body-run retention control there. Do not patch the marker algorithm or broaden CT_Text merely from the current failure.

No product-cause finding is asserted without the missing provenance. Q834/D4 remains open. Corrected fixture execution has established its marker branch, while exact ordinary text-source preservation and all later destination observations remain due.
