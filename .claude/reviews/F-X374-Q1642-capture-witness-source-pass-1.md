# F-X374, Q1642 temporary capture witness, pass 1

Result: 0 defects, 0 smells, 0 nitpicks. Independent bounded assessment of the temporary numeric witness, not a budget repair, runtime result or full working review.

## Scope and identity

Author/applicator f401 supplied this source. I authored earlier F374 work and resource prose, but not these two diagnostic blocks. Authenticated all20 members of MANIFESTda4ddd747f2990a99dfd0659e3567730e0725b761031aa553c5774d42f1f13cf. Full lower-document afterimage is bd2276834a074357a460adc4e6e3e6dfb92e4746cb6327f3cbdfc4b8c7d285e9. The approved75358ca4 contract remains unchanged and the saved progress acknowledges the bounded temporary grant.

Before/after7333 and355 maps differ only in crates/rdocx-oxml/src/document.rs. Native24 and configuration30 maps are identical. Actual worker355/30 readback matches the after maps. Every upper/lower test body and every other source byte remains unchanged by this delta.

## Defects

0 defects.

## Smells

0 smells.

## Nitpicks

0 nitpicks.

## Two actual failure sites

At packet `OWNED.diff:5-18`, the sideband is inside the existing failed checked_sub arm of RawMcWork::capture. It reports requested bytes, remaining bytes and previously spent bytes before the unchanged refuse(capture_cause) and return false. Its two-bit mode is scoped in bit0 and forwarded in bit1, with no address, identity, XML or payload values. It does not change the failed-account fast path, subtraction, remaining account, spending update, error ownership or later branches.

At `OWNED.diff:20-32`, OriginalCaptureWork::admit retains the existing retained_owner_work(source_bytes, empty additional scope, current_bytes(pool)?) calculation. Only its existing needed-greater-than-allowance arm prints the two already computed numeric operands before the exact original InvalidValue. It neither reparses to obtain them nor changes the checked arithmetic, allowance, account creation or Result. The owning current_bytes error remains before the sideband.

Both blocks require cfg(debug_assertions) and the exact explicit environment value1. Without either gate no diagnostic executes. The debug rather than cfg(test) choice is necessary for a normal lower dependency of the upper rdocx libtest. The request explicitly requires the actual dependency debug_assertions mode, rather than claiming that the lower test configuration executes. No getter, public API, parser, Source operation, authority or resource allowance is added.

## Reversibility and request limits

The two exact TEMPORARY-REMOVAL.json blocks each occur once in the afterimage and zero times in the beforeimage. Removing only those blocks reproduces the complete beforeimage aaf625851bfd0967ade09fbd2b0d7c26594752ffb0940e0e10218a1451a7f754 exactly, with no witness key or output labels remaining. MUST-REMOVE.diff carries the same inverse. Mandatory removal before strict/scoped/prepare/integrate is explicit. Future budget repair must retain its own source changes while removing these exact blocks, without transplanting the whole predecessor file.

REQUEST.json remains executionfalse and requires separate assessment and grant. Its maximum6 children are two tool probes, CHECK, fresh upper LIB, sole exact catalogue and one existing f378 aggregate body. The numeric schema distinguishes admission from later spending. Only that BODY receives RDOCX_S961_F374_CAPTURE_WITNESS=1, with targeted inherited/effective receipts, conflicting ambient values rejected and absence outside the BODY. Existing source/config/tool/artifact gates and first-abnormal stop remain required. No F380 archive or broad replay is selected.

Actual runtime5 and its prior error remain historical. This source alone does not identify which of the two admitted error owners causes GHR, justify a quota correction or establish any new semantic RED/GREEN. Actual compile, artifact, catalogue and observed numeric frontier remain unperformed here. Full LOCAL, clean temporary removal, strict/scoped and final gates remain pending.

Only this review was written. No source/progress/helper change, environment mutation, import, compiler, runtime, formatter or target action occurred.

END
