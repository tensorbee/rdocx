# F-X358 CP11 two-failure contract pass 1

Independent bounded method and merge-owner assessment. Defects: 0. Smells: 0.
Nitpicks: 0. I did not author this proposal or F358 source. My Source109 writer
phase ended separately and its source remains frozen. This review grants no
source, compiler or runtime authority.

## Basis

Read the complete causal HANDOVER,8156 bytes,
beeae99fddf80771c5d52593b055110d9a4e185ce780007ed543885aa1ed47f1.
Authenticated the actual three-member flat manifest,
d958470b97ab317375e8fa841c656cf611fd640c300640cb88b6f71d280b96d5,
and every declared source/textual pin. The packet is
.claude/scratch/F-X358-CP11-two-failures-cause-20261202/.

Authenticated all38 members of frozen checkpoint11 manifest
d766cc6b7a4770c78d9400517ba23b754fbce4c501caf54a328bc02a991cb085.
Source citations below use that checkpoint's SOURCE copies of text.rs,
3275704 bytes,8fd0e2fa14f90276f878b1274cfb95aba6c348d294e312263766a86cc9b03db0,
and content_control.rs,239036 bytes,
afb88eb7b4a572fa76cc68da3dd9cf6258602c36b5dca8bf397b89b598010cac.
The separately pinned unchanged raw_xml.rs and error.rs also match the frozen
SOURCE355 inventory before use. The worker progress pin was checked against the
frozen progress.md, not a moving writer image. The canonical read epoch remains
1866335 bytes,65c1b83c0f7515264f623ecea32a5041676b7ac3a6257dba49221cb6e33a9644.

An initial local authentication assumed every pinned source had a checkpoint
copy, then assumed SOURCE355 was a map. Both stopped during read-only metadata
inspection. The corrected inspection uses the actual355-entry list and verifies
the unchanged extra files by their declared pin and inventory record. No product
operation, evidence rewrite or runtime occurred.

Read the actual BODY stdout and ended owner/END/Root-final textual receipts.
Root6162 was personally waited throughab37c8 with outer1. The actual result is
build0, CAT15 positive and13 whole PASS/2FAIL with zero ignored. The two retained
first frontiers are the accepted unknown reference at text.rs:76590 and missing
destination failure mirror at76674. No executable was read or rehashed here.

## Q2184, genuine late decoder method

The old unknown-reference literal must remain a positive. The substantive
decode_run_text_span at text.rs:16111 first performs strict encoded.decode(),
then deliberately uses the permissive decode_escaped result. The actual Text
caller at17416 through17422 reaches that decoder after read_text. An otherwise
well-encoded unknown reference can therefore retain the literal &missing, as
the actual failed test observed. Hardening that fallback would change old
product policy rather than repair the test.

The proposed second-run0xFF Text is materially different. ASCII field/run
headers and QName/namespace operands remain valid. The old ownership action at
text.rs:20153 selects Consume for each ordinary direct run, and the existing
selector at20300 consumes those complete subtrees without decoding their Text
payloads. The actual capture in oxml-core/src/raw_xml.rs:447 and its Text branch
at535 copy the existing reader event to the run buffer. No new reader or parser
is introduced to manufacture the failure.

The proposed result contains no fldChar, fldSimple or note-name token, so the
existing possible_nested predicate at text.rs:19400 keeps the flat constructor
path. Its first valid run is actually constructed and appended at19508 through
19520 before the second run's strict Text decoder is attempted. The existing
decoder maps its decode error to OxmlError::InvalidValue at16114. That is the
source-defined late error, before final Field capture/admission.

The method correctly retains the old None error as the comparison operand,
requires the existing InvalidValue variant and compares Some's complete error
text against that actual old error. It does not guess a platform message or
replace a semantic result with metadata failure. The wrapper at19074 through
19101 commits values only on actual Ok(Some(Field)), while its old error path
returns reached work and discards uncommitted values. The new negative must keep
the no-successful-rows and positive reached-work assertions. The old accepted
reference becomes an explicit None/Some positive, and the Empty Simple tail is
preserved. All new outcomes remain prospective until the complete body runs.

## Q2185, actual accumulated destination failure

The overflow fixture at text.rs:76667 seeds only the real destination
range_visits counter at MAX and keeps a genuine old Empty-control model. Its
child constructor can remain valid. append_ruby_publications copies the child
failure/invalid bits at23402 before performing the actual work merge at23467.
RubyPublicationWork::merge/add at6762 through6793 can then discover a new
destination overflow without making child.invalid true. The existing child
reset at23468 does not mirror that accumulated destination bit. This is the
missing postcondition identified by the unchanged failed assertion.

Independently enumerated every direct ruby_publication_work.merge in the
checkpoint source set and matched the exact twelve-seat census:

| Owner | Actual merge seats |
|---|---|
| CT_R all-exit handback | text.rs:17937 |
| Simple wrapper and failed flat run | text.rs:19098,19506 |
| Successful bag ownership move | text.rs:23467 |
| Paragraph control/Simple failed or absent child | text.rs:31301,31472,31490 |
| Control facade and modeled-child error handback | content_control.rs:2534,3534 |
| Control raw/revision child error or absence handback | content_control.rs:3833,3872,3953 |

The proposal requires each actual owner to OR its accumulated work.invalid into
its own sticky failed bit immediately after its merge. That detects both a
new destination overflow and an already-invalid destination. Existing incoming
child flags, counter merges, take/reset order, value moves and original Result
priority remain. CT_R's old local-invalid post-OR may read destination.invalid
instead, since merge already includes local.invalid. No child invalidity can be
lost by that substitution.

The twelve sites include early old error and None paths that never reach a
later successful projector finalizer. Covering only the central successful
append would leave those actual handbacks incomplete. Conversely, this does
not authorize setting every internal bag failed or changing RubyWork arithmetic,
budgets, counters, ownership selection or Source rules. Optional None branches
retain their absence of collection and old semantic results.

## Separate normalized merge owner

WordOperationWork::merge_ruby_publication_work at text.rs:7625 has the analogous
single accumulated-owner merge. Mirroring ruby_handback_work.invalid there is a
consistent bounded postcondition, with incoming work.invalid still included by
the existing merge. The observed finalizer at7679 through7684 already refuses
publication when accumulated work.invalid is true. No destination escape from
that normalized channel was demonstrated or is claimed.

The other normalized producers at text.rs:6977 and41035 may add work before the
same genuine finalizer. They are not additional merge-owner repairs. Keeping
them and the finalizer unchanged avoids turning a narrow owner invariant into
an unsupported rewrite of every internal add. The failed bit remains optional
publication metadata and does not replace an earlier parser/writer Result.

## Required controls and limits

Keep all thirteen passed bodies byte-exact and preserve the original Empty
overflow assertion. A real run parser can supply the positive-work child for a
MAX-destination append, checking unchanged model, retained MAX, invalid and
failed, plus the unchanged consumed-child reset. A run with an earlier valid
Text and later invalid-byte Text can exercise CT_R's all-exit error handback
without inventing a row or failure flag. Compare the actual old None error and
keep reached work/no-successful-row assertions.

If the analogous normalized postcondition is adopted, test its actual merge
owner and the existing finalizer refusal separately using a real child work
holder. No error-message guess, work refund, counter reset, fabricated Source
or expected-row injection is selected. Existing independent work-unit and
metadata-copy controls remain unchanged. Applied review and actual bodies still
decide whether the repair meets this contract.

## Defects

0.

## Smells

0.

## Nitpicks

0.

## Limits of this pass

Only this review file was written. No source, plan, progress, scratch packet,
compiler, runtime, controller, target or artifact was changed or executed.
No held tree or stopped task was accessed. Explicit Root adoption is required
before repair. The deferred Simple constructor join remains proposed-only and
outside this fix. Source24/G1, LOCAL/provider, wider source predicates and final
acceptance remain pending. END.
