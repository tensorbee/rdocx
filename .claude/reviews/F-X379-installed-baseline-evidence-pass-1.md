# F-X379 installed baseline evidence pass 1

Independent bounded recorded-evidence assessment. No test, compiler, installed library or controller was executed. No source or test was changed.

Verdict: 1 invocation-traceability defect, 0 structural smells, 0 nitpicks. The actual recorded semantic failures and preceding assertions are supported. Their exact launch environment needs the honest supplementary record below. This is not fixed GREEN, full LOCAL or product acceptance.

Authenticated all 39 members of worker `.claude/scratch/F-X379-python-baseline1-20261124`, manifest `6f41c49d75cb87550e1850eb994f5626d337ef5cc43219c8bcd1ac3c49b8d3d5`. Isolated environments are explicitly excluded. Source snapshot is `943a47d7a953b5679c44634289491c232bd20d5bcdd127d5770e90c08c8c7a81`, already assessed in the separate bounded fixture review.

## D1, exact pytest invocation and input-directory binding are not retained

Citation: worker `.claude/scratch/F-X379-python-baseline1-20261124/SOURCE.json:4`, `:6`, `BUILD-SOURCE.json:42`, `:49` and `RESULTS.json:27`.

SOURCE names a relative fixture packet and the intended selector. BUILD-SOURCE retains the wheel command and source pins. The test reads F379_NATIVE_FIXTURE_DIR and F379_PYTHON_OUTPUT_DIR, but no member retains the exact executed pytest argv and those environment values for either original collection attempt or corrected run. Thus the source descriptor is not itself a contemporaneous receipt proving which absolute fixture directory each actual child read. The author explicitly confirmed this omission during this audit. Matching output bytes provide useful independent correspondence but do not replace invocation provenance.

Preserve the complete original 39-member seal. Add one separately sealed, explicitly post-hoc supplement derived from the actual retained tool-call history: exact cwd, interpreter/argv, selector, fixture/output environment values, original and corrected launch mapping, actual child outcomes and source/input/output hashes. Identify which facts were recorded during execution and which are reconstructed now. Do not backdate a preflight or claim an absent contemporaneous input guard. If any actual launch fact cannot be recovered, leave that precise limit open. This does not require an automatic rerun or any source/expectation change.

## Wheel, import and outcome assessment

The actual wheel exit is 0. Build log records a completed abi3 Python >=3.9 dev build in 116 seconds. The retained wheel archive hash is `53682c7d1a54807d1b74455291d456ceceaf52040e84f57e32412484cf3d2aaa`. Independently hashing its archived extension as data gives 125863184 bytes and SHA256 `182b8203192e24ac17d1fb7ddb29637409c08334b18bb8be2eea9799c4ea0a19`. Both recorded imports, Python3.9.25 and Python3.12.13, report that exact extension size/hash and wheel-member identity. No extension was loaded during this assessment. Install logs name the same retained wheel. BUILD-SOURCE pins unchanged Base table e34d5354 and Document79e54fec plus the existing binding and lockfile.

Both original attempts exit4 during collection because the existing test module imports absent PIL at line21392. Neither runs the selected test or earns semantic RED. Offline cached Pillow installation is separately retained under Q869. The historical UNRUN text in SOURCE/BUILD-SOURCE describes preparation, while HANDOVER/RESULTS and actual final logs describe the later execution.

Both corrected runs exit1 at the exact final assertion `test_core.py:26347`, with one failed selected node and the two named losses `span/negative=False` and `span/negative=True`. Python3.9 takes6.09 seconds and Python3.12 takes4.95 seconds. Their stdout records both ordinary span successes and all four Native leading/trailing input/output read-resave successes before that assertion. The full traceback shows that the preceding actual-input member equality, empty target/zero runs, Total numId0, stale target on successful publication, independent clone and saved/reopened equality assertions were reached and did not fail. The numbered fixed-refusal/held-handle branch is not executed by this Base run and earns no fixed-state credit.

## Frozen package correspondence and limits

The referenced Native packet pins numbered span input `325747db08becc1e484c9bd4ceabe3dccd447369b113cc965f358033ee395ccf` and ordinary span input `2350dd47d1626e5c47f9120ac5bac791c0dce61deb9fa848bc828be27d7f93d7`. D1 limits direct launch-path attribution to these files until the supplement is supplied.

All eight retained Python outputs independently hash exactly equal to their corresponding Native Base outputs. Each numbered output, both index forms and both interpreters, is `4b4d0d8fefdcce84590e9c84c30b441323a9780f713510279933ddd78ae95124`. Each ordinary output is `dfb8e70a3ad7861695afae8dd99dff9002bcf274e1781cfdca85547be96c8912`. This is byte-level output correspondence, not a new positioned observation.

The omission controls preserve every uncompressed member through actual public read/save/reopen. They exercise no Python omission setter. The dedicated Native positioned reader of Python outputs remains pending in the supplied seal, as explicitly stated in RESULTS. Broader physical-owner/current-edit/context cases, product repair, final refusal behavior, mutants, scoped verification, full microscope and all final sprint riders remain due. End of evidence assessment.
