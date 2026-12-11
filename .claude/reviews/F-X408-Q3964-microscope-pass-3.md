# S96.1 Q3964 F408 page margin implementation microscope pass 3

Verdict: 0 defects, 0 smells, 0 nitpicks.
Manifest: 35f11df0e16436efe3e625152689a86ca23557a276bbd56f2d104c3db77fd001.
Design: 4705fb45c32b579edcffe98859e4aa5a9609e6ca75af5ef2ee9e0c4a0cae4e7e.
Affected: aa48b03825d3321e597e0dcdfa55e7911a7208eeff968608e2f1b457d97e097c.
Forward: 1635b5cf82a79719d2c06db1f3f88380b402f885884fbf9dd844ac652920ddcd.
Document: 4ad536b3f066dcdc4ab5a84a5fb6db6015ad8fc59dd15e8d32c0a75028f02a23.

Pass 2's reached Empty placement defect is closed. The new arm recognizes the exact reserved lexical QName on the actual Empty event. It derives an unambiguous margin family and its ordinal with the same recovery helper as the malformed Start path, sets the same deferred margin placement, and always returns the original invalid DATA error because the outer element contains no payload. The existing per-entry route therefore reports the error before authored margin and title-page output in aligned, cleared and unequal positions. Other Empty families retain the original refusal path. See `document.GREEN.rs:13126`, `document.GREEN.rs:13326` and `document.GREEN.rs:15466` in the PREP3 packet.

An actual original source lookalike is still escaped at ingress into the existing opaque raw family. Its raw payload is emitted once without a second interpretation. The new test runs the same literal Empty marker as both original XML and caller-provided DATA, then checks the exact earlier page-size write prefix and the original DATA error in each vector mode. See `document.GREEN.rs:12449` and `document.GREEN.rs:43340`. The accepted Start, numeric, alias, namespace, earlier stream error, Source and Styles controls are preserved. Styles and HLD04 are unchanged from PREP2.

I verified all sixteen packet members, all three exact Git beforeimages and all eight recorded patch maps. No compiler, test or product command ran in this review. The focused and installed RED/GREEN results still require their separate runs.
