# F408 Q2488 resolved helper microscope pass 4

Defects: 0. Smells: 0. Nitpicks: 0.

Independent affected source review of different-author WIP5 after its source phase ENDED. Read WIP4 and WIP5 HANDOVERs first, Root pass3, actual81797 BUILD JSON and the complete two-file before/forward/inverse delta. Authenticated all47 PROJECT members of WIP5 manifest001351e7693391962c6b54d59cee457452c1ad239b220765126cd2319fa50c23 and all43 immutable WIP4 members. No source, scratch, state, runtime, target or binary changes.

Actual failed BUILD JSON lines220 to225 at .claude/scratch/F-X408-WIP4-normal24-Root-run1-Q2486-20261205/BUILD-1.stdout identifies the six production E0061 calls. It does not establish that cfg(test) callers compiled or that any body executed.

The real helper resolution is closed. Under .claude/scratch/F-X408-WIP5-Q2488-RESOLVED-HELPERS-20261205/SOURCE/crates/rdocx-oxml/src, paragraph_properties.rs:15 to :21 imports Properties word_prefixes_at. Its production calls at :1100, :1391, :1792 and :1879 now have two arguments. run_properties.rs:11 to :17 imports the same helper, and its :1244 and :1643 calls likewise have two arguments. The unchanged Properties definition at properties.rs:543 to :546 takes exactly those two arguments.

The affected test scopes also resolve the Properties import through paragraph_properties.rs:4336 and run_properties.rs:4061. Their five additional calls at PPr5908, PPr5930, PPr5967, RPr4675 and RPr4694 correctly lose only the misplaced trailing None. This closes the same underlying homonym error rather than preserving a known next compile failure. The explicitly qualified Numbering calls at PPr3703 and RPr3614, RPr3652 and RPr4894 remain three-argument byte exact. No change to either helper definition or to import resolution was needed.

The complete actual delta is exactly these eleven argument removals. I compared both whole final files to the corresponding WIP4 beforeimages with only those substitutions. Whole maps change only PPr and RPr among source23 and tracked8249. The other21 sources, config30, HLD5, raw/stage-NUL index, modes and sole plan are exact. All24 selected names and complete body-pin records are byte exact, including the previously reviewed owned-capacity control. The five mechanically corrected test calls preserve their existing assertions and inactive helper semantics. No decoder, observer, Source/Styles role, budget, allocation law or Result ordering changes.

CALLERS.RESOLVED.json now distinguishes311 genuine three-argument Numbering word calls,11 two-argument Properties homonyms in this migration set and10 three-argument Numbering scalar calls. Those counts agree with its actual rows. The earlier322 lexical classification remains historical in the old packet. This is a documentary correction of callee resolution, not lost producer coverage or extra Source allowance.

Q2488 is closed at the actual eleven callers. Unchanged WIP4/pass3 mechanisms remain applicable within this narrow delta, without a new verdict on the entire producer implementation. Actual compile,24-case results, resource/Source/Styles qualification, provider, original public inputs, immutable49 and final acceptance remain pending. Root owns the fresh source binding and any execution. Review phase ENDED.
