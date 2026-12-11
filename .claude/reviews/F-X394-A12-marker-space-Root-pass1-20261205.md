# F-X394 A12 note-space oracle, Root pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Independent affected assessment of author54 preparation3 after its phase ended. Read the complete subject previously and the exact two-literal diff, and authenticated every successor manifest member. Only the expected footnote paragraph text and its later returned-note check change from note to space plus note. All original calls, subjects, inputs, control and timing logic and strict preservation checks remain.

Native crates/rdocx/src/document.rs:43940 constructs an empty marker Run, then explicitly adds a space Run before the supplied note text. The marker has no textual payload. Thus the expected paragraph text includes that real leading space. The authored successor preserves the independent raw saved-note text check. It introduces no whitespace-normalization exception for existing or unmarked payloads.

SUBJECT.py:143 and its later held-return check now describe that actual construction. No runtime, installed wheel, preservation, held-lifetime or timing result follows. The separate coordinate-domain problem Q2382 remains unready until its mapping contract is selected and implemented. Review phase ENDED with only this report written.
