# F-X407 Q1676 to Q1678 material pass 1

Defects: 0. Smells: 0. Nitpicks: 0.

Independent narrow assessment of Root-authored Source5 test-first material and its separately frozen, unapplied FIXED candidate. I authored the preceding full working review findings, not these corrections. This is not full working confirmation, executed OLD/FIXED qualification or closure of the actual strict failures.

Authenticated all13 members of `.claude/scratch/F-X407-Q1676-Q1678-remediation-source5-20261130/MANIFEST.json`, SHA-256 `ad12bcac308b0821588eb13cd4faba777113fd1a2070c1c8957b9756d4c7d46a`. All7463 current tracked pins match TRACKED-OLD-test. Only comments.rs and document.rs differ from TRACKED-BEFORE. Live comments is5e7e1db3 and documentb6523feb. FIXED commentse43acde3 is distinct and not applied. The governing approved contract remains1b7be900 and the historical source/strict/full-working failures are preserved.

## Applied test-first material

Removing the single new parser test block recovers the entire comments.BEFORE.rs byte for byte. Reversing only the cfg(test,debug_assertions) accessor visibility change recovers document.BEFORE.rs. All shipping parser, publication, observation, fixture and existing test bytes therefore remain exact in the applied OLD image. The accessor becomes crate-visible only in the same test/debug configuration, for a real sibling-module consumer. See packet `comments.TEST-ONLY.diff:3`, `document.TEST-ONLY.diff:3` and `comments.OLD-test.rs:5680`.

The new aggregate calls the existing qualified comment_part_entries directly. Each input has a complete prior comment with id0, followed by a separately authored decoder, attribute-iteration, skipped-body error or complete entry. It compares active and inactive actual Results, checks the declared success/failure distinction, completed records, exact copied-byte/map-entry counts, capacity lower bound, invalid flag and reset. It turns measurement off before any assertion or error comparison. These are genuine private parser controls, not claims of new public malformed-package admission. See `comments.OLD-test.rs:5685` through :5752.

The independent literal derivation is:

| Case | Actually owned strings before return | Copied bytes | Unique attribute-map entries | Completed entries |
|---|---|---|---|---|
| Decoder error | prior id/0, current id/1, current author key before failed entity decode |3+3+6=12 |2 |1 |
| Attribute iteration error | prior id/0, current id/1, then ordinary duplicate-name iterator error |3+3=6 |2 |1 |
| Body-read error | prior id/0, current id/1 and author/A, then mismatched closing element |3+3+7=13 |3 |1 |
| Complete | same successful owned strings with both entries completed |13 |3 |2 |

These values derive from the fixed input names/values and actual key/value acquisition order, not runtime output. The first OLD decoder partner should discriminate the missing key prefix, but actual setup, first assertion and remaining partners remain unvisited until execution. The capacity assertion is a lower bound over real cumulative observations, not an exact allocator result or independent proof of every individual capacity increment. See `comments.OLD-test.rs:5684`, :5690, :5698, :5706, :5714 and :5750.

## Unapplied fixed candidate

The complete FIX diff contains only the three bounded remedies. At `comments.FIXED.rs:3846`, actual owned key length/capacity are measured before fallible value decoding. At :3859 the actual successfully owned value is measured separately. At :3866 the existing insertion executes once, its result is retained, and :3869 counts a new logical slot only when not replacing an existing key. The same duplicate error then executes. Thus prior-completed and current successful attributes are observed before later decode, iteration or skipped-body errors. Temporary overwritten key/value storage still has its creation measurements, while logical cardinality does not pretend an overwrite adds a slot. No BTreeMap capacity, node size or third-party allocator-overhead total is invented.

All observations use the existing checked accumulator and active subsection. Production parser values, checks, Result conversions, read_to_end and completed-entry push remain unchanged. The existing parser epilogue still records consumed bytes and reader/vector capacities before propagating the same Result. No extra parser, getter, Source operation, quota, callback or allocation policy is introduced. Existing inactive callers execute the same algorithm and produce no subsection observation. See `comments.FIX.diff:9` through :48 and `comments.FIXED.rs:3879`.

The Q1677 collapse preserves para membership, optional durable presence and claims lookup in that short-circuit order, with the same error. The Q1678 private transparent alias names exactly the existing pair and is used at the same return boundary. No public abstraction, new generic, wrapper, field or suppression appears. See `comments.FIXED.rs:3282`, :4939 and :5417, and `comments.FIX.diff:49` onward.

## Disposition and limits

No material defect, smell or nitpick identified. Applied Source5 is suitable for the separately granted OLD qualification. The fixed candidate is a source-reviewed proposed correction, not applied or compiled evidence. Genuine OLD must reach the intended parser/count assertion. After guarded application, fresh affected qualification and actual strict lint remain required. The prior3D working report is not converted into full clean working approval by this bounded material pass.

Shipping/original28/Python8 and all unrelated inputs remain preserved. Broader functional evidence retains only its existing source applicability. Full working pass2, F381 shared-reader composition, scoped/prepare/integration and all Word/schema/hash49/resource/installed/CI/SemVer/sprint riders remain pending. No runtime, source, progress or scratch file was changed by this reviewer. Only this review report was written.

END.
