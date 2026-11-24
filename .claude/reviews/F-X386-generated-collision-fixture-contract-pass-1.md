# F-X386 generated collision fixture contract pass 1

Bounded source and recorded-byte assessment for Q834 after Q837. No product changes or execution performed.

## Actual qualification failure

The saved current-model XML has no rPrChange. Its foreign mc binding survives on both revision wrappers, while the document root uses the canonical MC URI. The local q:local subtree retains its own declarations. Root placement therefore is not an appropriate preservation predicate. See worker `.claude/scratch/F-X386-q837-observed-main.xml:1` and `.claude/scratch/F-X386-q837-observation.json:12`, `:30`.

The fixture places opaque element siblings after w:t while changing absent properties to a present rPr at worker `crates/rdocx/src/comparison.rs:26858`. These raw children participate in the run signature together with their modeled-child positions at `comparison.rs:23158` and `:23169`. Moving the modeled boundary changes that signature, reaching paired_run_replacement at `comparison.rs:15357` rather than the correlated formatting publisher at `:15345`. This explains the observed insertion and deletion wrappers. The current case supplies no generated-state collision credit. It is not evidence that namespace relocation lost the foreign binding.

## Smallest supported replacement

Retain the two real documents, sentinel, equal text A, original absent properties and edited bold properties. Remove the two opaque direct run children from this fixture only. Put the inherited occupied bindings and their actual uses on the first paragraph, and put the child-local occupied bindings and actual opaque attribute uses on its supported w:t opening. Use the same paragraph and text opening in both inputs. For example, with w bound normally and compat bound to the canonical MC URI:

```xml
<w:p xmlns:rdocxPr="urn:occupied-state" xmlns:mc="urn:occupied-mc"
     xmlns:compat="http://schemas.openxmlformats.org/markup-compatibility/2006"
     rdocxPr:tag="rdocxPr:ink" mc:token="mc:paint"
     compat:Ignorable="rdocxPr mc">
  <w:r>PROPERTIES<w:t xmlns:q="urn:opaque"
       xmlns:rdocxPr="urn:child-state" xmlns:mc="urn:child-mc"
       q:lexical="rdocxPr:ink mc:ink" rdocxPr:tag="child"
       mc:token="mc:child" compat:Ignorable="rdocxPr mc">A</w:t></w:r>
</w:p>
```

PROPERTIES denotes the existing empty string or `<w:rPr><w:b/></w:rPr>`, without adding whitespace text inside w:r. Do not add opaque elements inside w:t.

This is supported by existing source, rather than a new admission rule. The text parser reads the existing w:t text into CT_Text without turning unknown text-root attributes into run siblings at canonical `crates/rdocx-oxml/src/text.rs:10393` and `:10425`. Text signatures depend on decoded text and meaningful edge-space policy at worker `comparison.rs:23191` and `:23201`. Paragraph root-attribute records do not trigger the complex-child path at `:15277`, and paragraph_shell retains its actual opening at `:15460`. With no opaque run siblings and identical A, the equal-signature formatting branch reaches compared_run_xml at `:15345`.

Opaque text attributes remain source-backed obligations. Existing text-root unknown-attribute cases use this supported carrier at `comparison.rs:31774`. The publisher selects the original actual content source at `:20692`, and preserve_run_source retrieves its real typed child bytes at `:14333`. Actual text fragment handling retains the source opening at `:14159`. Thus this proposal does not rely on CT_Text modeling opaque attributes or fabricate a new wrapper.

The marker producer reserves declarations from both actual scoped sources, including descendant declarations, at `comparison.rs:20815`. It then chooses fresh state and MC names against that reservation at `:22463`. The paragraph declarations supply inherited collisions and the text declarations supply distinct child-local collisions, all with actual prefixed attribute and lexical/MC token uses.

## Required observations and limits

First require one actual RunPropertyChange and a qualified direct rPrChange carrying the prior-absent state. Require the ordinary formatting path rather than insertion/deletion wrappers. This establishes producer qualification before inspecting collisions. An ordinary positive remains beside the case as required by the governing plan at `.claude/plans/F-X386-design.md:492`.

At each actual paragraph attribute, text attribute, generated state attribute and generated MC attribute, inspect the effective scope and expanded name. Check the two original foreign URIs and child-local URIs at their use sites, exact opaque attribute values, QName lexical tokens and MC token meanings. Check the new state URI, canonical MC URI, state value and token binding independently. Do not require foreign mc at the document root or a particular relocated declaration position.

Retain the actual pending save/reopen and both literal resolved destinations, their reopen/model observations, sentinel and repeated resolution checks. Exact source text opening and opaque values must survive. Do not replace these with a substring-only or declaration-only positive. The existing comparison publisher and generated prefix selection remain unchanged.

This is a source-supported test-only recommendation, not an executed replacement or a new GREEN result. Construction/admission, actual marker generation, use-site namespace assertions and both destination executions remain due after the separately registered amendment. Preserve the old Q834/Q837 fixtures, diagnostic bytes and failed logs. All D4 obligations remain open until those actual outcomes are observed.

Product defects: 0. Structural smells: 0. Nitpicks: 0. The recorded fixture qualification gap above requires test remediation, without a production or admission change.
