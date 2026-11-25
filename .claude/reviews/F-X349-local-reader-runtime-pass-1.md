# F-X349 local reader runtime pass 1

Ended independent evidence and bounded applicability review. Defects: 0. Smells: 0. Nitpicks: 0.

## Evidence authenticated

Read the runtime and source HANDOVER records first. Authenticated all 73 ordinary runtime members under `F-X349-local-reader-run1-20261125`, manifest SHA-256 `e6aec47c8c264766dc10f76510c7134c5bb7f113ab4f216b86547e2cdebb10d4`, and all 18 ordinary source members under `F-X349-local-reader-source-20261125`, manifest `cd4bd3c8c49d44acd9bec435c4ede4972dce199b723d6c5c83909cf7bbcf3e61`. Paths are relative to the active F349 worker's `.claude/scratch/`.

Joined all 16 request/result records to their raw streams. Scoped `rdocx --all-targets` CHECK and the fresh existing regression build exited 0. Each of seven exact catalogues selected one test before its body, and all seven bodies exited 0 with one passing test. All requests and the pre/post receipts bind the same seven source pins. The regression compiler record occurs in the raw compiler stream, reports `fresh: false`, and names the executable used by every catalogue and body. Its descriptor records 238099184 bytes and SHA-256 `fcd6584a737dec505e51e828b713dac0d474d020adc8c954b2ec5daee0b4c5ad`. This is descriptor evidence. No executable or target artifact was opened, queried or executed by this reviewer.

Both recorded pulldown compiler records occur in that same compiler stream. The actual library package is registry `pulldown-cmark` 0.13.6. The locked package checksum is `3db2be46835f013dd3f4fa7f5f7402c537787b54ebb6fe2b94bbdd7e2669bb7b`. The recorded dependency and the test's actual `Parser::new_ext` calls establish the in-repository production reader, rather than the historical modeled cmark substitution.

## Finite qualification

Reconstructed the complete regression file from the authenticated retained before authority and the two literal edits, verified fixed SHA-256 `58e3b0e7588c275da7e1bd623fdd6a9a8ae48ab50bfa455ab53393380d073bd0`, then inverted both edits to recover the whole before file exactly. The composition change removes only the 24-row skip and adds the 4642 count assertion. Existing character, mark, code and written-form expectations remain exact. The seven-character guard and four existing named emphasis, physical-gap and accepted-Field controls are unchanged.

The composition body reaches its actual 4642 count, parsed character/mark/code comparison and written-form tail. The separate guard passes. The new 36-row body covers ordinary, Simple and Complex forms, code and plain output, literal and positional tabs, and counts 0, 1 and 3. It checks exact raw Markdown, actual pulldown decoded text, tab counts and exact positions before whitespace filtering. It separately checks Native Field cache and segment text, preserves the ordinary Run distinction and requires unchanged serialized input after reading. See frozen `regression-forward.diff:47` and `tab-test.rs.txt:84`. Membership follows the finite loops and assertions in passing bodies. The receipt does not print individual case traces.

The four other passing bodies are `fx203_markdown_reuses_emphasis_across_equal_runs`, `fx203_markdown_keeps_edge_whitespace_outside_owned_emphasis`, `fx203_markdown_simple_field_keeps_accepted_revisions_and_owner_boundaries` and `f370_physical_plain_gaps_stay_undecorated_in_current_native_markdown`.

The source change is confined to the existing regression carrier and two HLD paragraphs. The five product pins remain those of the qualified Q917/Q918 epoch. The HLD additions state current hyperlink/revision position ownership and content-dependent Field link wrapping. Historical pre/post receipts establish this run's source identity. They do not assert that subsequent test-only authoring leaves every current worker file unchanged.

## Limits and disposition

This packet qualifies the seven named local tests and their finite assertions. It does not execute or qualify independently packaged cmark, native applications, the whole workspace, hash baselines, final integrated reader union, full implementation microscope, LOCAL completion or provider acceptance. Existing F395/F396 and other declared story obligations remain open. No second reader, per-case trace, current Native replay or final sprint acceptance is inferred. No new finding or additional confirmation campaign is required by this bounded review.
