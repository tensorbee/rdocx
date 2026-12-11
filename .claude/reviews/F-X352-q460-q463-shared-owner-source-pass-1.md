# F-X352 Q460 Q463 shared-owner source pass 1

Defects: 1. Smells: 0. Nitpicks: 0.

## Scope and independence

I did not author this source candidate. I authored the earlier Q463 supporting callable contract, independently assessed by Ruby and selected by Root. That contract is a comparison input here, not independently reapproved by its author. This pass assesses Numbering's actual nine-file candidate, actual new tests and preservation proof against the selected sole plan. No source or runtime execution is certified.

Read HANDOVER first, then complete SOURCE-PROOF, PINS, PROTECTION, changes, directional diffs and all twelve additive test bodies. Sole F352 plan SHA-256 is 830459c63d14faaca05d5a8f4345e8753ec09ad37e49369816d86619397a660a. All49 packet members authenticate, including modes, under manifest SHA-256 ee741bfe1ce019e25adb141e5f55f5f29bf1aad9ec28158675beaa00a74bcfa4. All eleven reference pins match. I independently reconstructed all nine complete after-images from forward diffs and all nine before-images from inverse diffs in memory. Full5567 membership and modes are unchanged, with exactly nine byte replacements and5558 unchanged rows. Template remains f60e2998e39bd6f400487325b54abb243529a8956e098ef0a6f1e0dc6e0402a2. The output path was absent and untracked before review.

## D1. New census decoding moves a Body error ahead of an existing document-root error

Location: .claude/scratch/F-X352-q460-q463-shared-owner-source-prep-20261121/prepared/crates/rdocx-oxml/src/document.rs:8986, :2453 and :14361. Related contract claim: .claude/scratch/F-X352-q460-q463-shared-owner-source-prep-20261121/SOURCE-PROOF.md:23.

The new main_body census calls original_capture_root_attributes with question-mark propagation before ordinary whole-source admission completes. That helper now decodes every nonnamespace Body attribute value at2453-2456. This is earlier than the actual model parser's document-root interpretation at14433-14437. The proof instead claims the new Body interpretation boundary occurs at actual Start/Empty after existing whole-source admission and opening checks.

A finite source-backed counterpath is this input, substituting the actual Word namespace URI for W_NS:

```xml
<w:document xmlns:w="W_NS" root="&rootBad;"><w:body body="&bodyBad;"/></w:document>
```

Both attributes have ordinary unqualified names. The existing qualification and namespace walks enumerate attributes but decode namespace declarations only. Neither document nor body is an original captured run/hyperlink owner. The old code therefore does not decode these ordinary values during the capture census. With this otherwise small source, its old admission reaches the model parser, which decodes root and returns the rootBad entity error before it visits Body. In the candidate, census8983-8988 recognizes the actual main Body and decodes body first, returning the bodyBad entity error from2453-2456. The earlier required document-root error is never reached. This is an error-identity/priority change, not merely the selected addition of errors for previously ignored Body attributes.

Supporting actual source: prepared lower document.rs:2376 defines captured owners as run/hyperlink, :4194 processes namespace attributes in qualification, :9192 completes capture admission before the later weighted input pass, :9386 calls capture admission first, and :9518 inspects namespace declarations in the weighted pass. Prepared lower text.rs:30884 skips nonnamespace values in raw_namespace_declarations. Before lower document.rs:14350 is the existing root-value decode. Candidate model parsing retains that same decode at14433, but the new Body census can preempt it.

Recommendation: retain the exact same-walk demand census and before-record allocation guard for successful Body capture, while ensuring a Body value-decode failure is surfaced only at its selected actual opening boundary after prior required document-root checks. An invalid Body that will not construct a record must not escape its sizing walk as an earlier new error or become a successful unaccounted capture. Alternatively an intentional broader compatibility boundary would need explicit Root selection and real priority controls before source qualification. Do not add a second full scan, writer, input, quota or guessed record. Add a finite simultaneous-bad-root/bad-Body discriminator together with the single-error controls, preserving the original error owner and order. This counterpath was traced from source only, not executed.

## Other assessed boundaries

The explicit public Body field and exhaustive workspace migrations are within the selected source-breaking scope. Current main Start/Empty capture, local declaration retention and the common full/frame/item/standalone wrapper policy use the actual current owner. None-origin and body-like-wrapper initializers remain distinct. Clone observes actual record bytes in the raw column, rich merge clones the real current record per output, and Native frame equality, cache comparison and reversible readback swaps include the field. No equality-based provenance renewal is added.

The substantive Q463 core contains the moved contents/mark/section loop without wrapper emission or metadata interpretation. Both actual outer callers retain their old per-Body admission. Glossary keeps its actual wrapper/source scope, tracked lease/extraction/drop order, later wrapper expansion and whole-range append_slice map/event policy. The removed intermediate17 bytes are actual avoided production, not a refund, universal paid-byte saving or model-byte allowance. Q490's weighted-depth classification is respected. No separate defect identified in these assessed changes.

All nine protected old-suffix authority hashes authenticate. The entire original16239-byte C/S1/S2 characterization is identical, and the reviewed test-tail diffs add only the named bodies and required exhaustive-literal fields. The protected observer and diagnostic sites remain intact. Seven lower, three glossary and two Native new tests address the claimed finite surfaces, but are uncompiled and unrun. They do not currently discriminate D1's simultaneous failures.

## Disposition

Defects: 1. Smells: 0. Nitpicks: 0. Return D1 for normal remediation and a separate fresh source assessment. No Rust, formatter, live source, target, controller, process probe, held tree or shared record was accessed or changed. Only this report was written. No SourceReady, repaired S2, public save/reopen acceptance, namespace/cost runtime, Source/funding, provider, formal, HLD/API/SemVer/F321 or final-gate credit follows. End of pass.
