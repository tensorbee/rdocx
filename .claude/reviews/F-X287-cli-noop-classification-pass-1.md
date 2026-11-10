# F-X287 CLI no-op classification pass 1

## Scope and conclusion

Read-only classification of the actual P4 CLI failure. No compiler, product import, controller, renderer or native application was executed by this reviewer. Only this report was written.

The observed difference is explained by the pre-existing ordinary serialization path. It is not evidence of an F287 revision-selection or note-custody regression. One carrier premise is incorrect: its raw input has no styles part, while its successful CLI output necessarily passes through ordinary serialization, which installs default styles and their package metadata. Zero product defects are established by this bounded investigation. This does not make the failed carrier pass or discharge the literal preservation criterion.

## Confirmed carrier premise

C1. The no-op assertion compares different serialization stages. The carrier first checks successful JSON `resolved == 0`, then compares output `OpcPackage.parts` directly with the raw input parts at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x287-codex/crates/rdocx-cli/tests/integration.rs:9893` and `:9898`. The latter fails because the output contains `/word/styles.xml`. Main and footnotes bytes are equal in the retained assertion arrays. The assertion stops the subsequent numeric/date sequence, so that remainder has no passing result.

The approved plan still requires exact input member retention and stable IDs for read/list/no-op at `.claude/plans/F-X287-design.md:173`. Its CLI row also retains the existing native-method and save-after-success contract at `:172`. This classification explains the mismatch. It does not authorize deleting the assertion, ignoring arbitrary package members, or treating the literal raw-package condition as satisfied.

## Source proof

All source paths below are rooted at `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x287-codex`.

- `crates/rdocx-cli/src/commands.rs:1822` opens the input and calls the selected native revision method. `:1848` publishes after any successful count, including zero. JSON is emitted after publication at `:1851`. `:2191` publishes `Document::to_bytes_for_path` output through the existing staged file publisher.
- `crates/rdocx/src/revision.rs:572` creates a staged candidate. The actual zero-resolution branch returns `Ok(0)` at `:742`, before custody settlement and the candidate commit at `:764`. Candidate preparation is not installed into the original document by that branch.
- `crates/rdocx/src/document.rs:27437` resolves the styles relationship. An absent styles source produces `CT_Styles::new_default()` at `:27473`.
- The ordinary save path stages current output at `crates/rdocx/src/document.rs:28138`, writes its package at `:28161`, and is used by same-class `to_bytes_for_path` at `:28171`. Preparation calls `flush_to_package` at `:28418`.
- `crates/rdocx/src/document.rs:29534` reserves the styles bundle independently of whether a revision was selected. It serializes missing styles at `:29551` and installs that part at `:29557`. `:30326` adds the content-type override and `:30330` installs a missing relationship. These are the three observed changed ZIP members.

The complete `document.rs` and CLI `commands.rs` bytes match immutable worker Base `2dc117a76f24720125e759b9647a9c86ff240a0f`, independently checked through Git objects. Their SHA-256 values are respectively `b08fbfb2e3768adf9c1cf8e4a6e5e2911fc5a7226724f5cc9a9a3bf5ed7e3be8` and `5de001e8fb18a6c2e3c6263bd463bb6ff7738496041fad8ad04de9be47a70bd2`. Thus this serializer behavior predates this feature delta. This is source proof of the baseline mechanism, not a newly executed old-artifact comparison.

## Actual retained observations

P4 evidence root is `/private/tmp/rdocx-s961-f287-implementation-1/public-successor-preparation-4/public-green-2`.

- `CLI_MEMBERSHIP.json` records CLI exit 101, two passing cases and the failing `fx287_cli_numeric_noop_and_date_preserve_immediate_input`. Its artifact/source guards are true. SHA-256 is `c6565b5225b3e3615047aee678af37f73786e53474e65045e65b5cb1e0de0e60`.
- `CLI_ARTIFACTS.json` binds the actual Dev CLI to SHA-256 `3c45b7dece4a828e687b7e0ddb276708ad0a0c9dcef3ef3a38d081bb20578adc`. Receipt SHA-256 is `69c01564aa4bdf687042c3d6befe4e75c92d034f895bfe1751e820dd3e9e81ee`.
- The retained `cli-tests.stdout` assertion arrays independently decode to the same main and footnotes bytes, with styles present only on the output side. Log SHA-256 is `444a3f05a1064a45ed5b9568ed5f1282b1e35d459b18276f142f3551abcd4d4c`. Stderr is empty. No-env and later lint were not reached.

Root separately executed the same-artifact diagnostic at `/private/tmp/rdocx-s961-f287-implementation-1/cli-noop-classification-1`. `OBSERVATION.json:2` explicitly denies gate credit. Its SHA-256 is `5ce00fd5464d85ea6482325a6f327a1b90a2f74433327033ea626eb983cc52d2`. Both recorded child exits are zero at `:30` and `:61`, with `resolved: 0` at `:40` and `:71`, and source/binary guards true. This reviewer independently read the three ZIPs with stdlib ZIP access and checked every member without normalization.

| Artifact | SHA-256 | Actual member result |
|---|---|---|
| Original `pending-orphan.docx` | `419a0c9d18b121f7f018c292cf46615e576fd0b5f6b6cedc2bb513495c40444d` | Five members |
| Diagnostic `noop-1.docx` | `8e4d8b0a601cd6eae351593d1a7a27a27172af263774d2951f1450519aab51d4` | Six members |
| Diagnostic `noop-2.docx` | `8e4d8b0a601cd6eae351593d1a7a27a27172af263774d2951f1450519aab51d4` | Entire ZIP and member map equal to first output |

First publication adds only `word/styles.xml`, removes nothing, and changes only `[Content_Types].xml` and `word/_rels/document.xml.rels` among existing members. The latter changes comprise ordinary serialization plus a styles override and relationship `rId0`. The existing `noteRel` relationship remains. Main XML is exactly 368 bytes with SHA-256 `f0e18f9a31180db6934e3c292702539154142e6c66f66d4fb57832a373cb1e4d`. Footnotes XML is exactly 346 bytes with SHA-256 `7b5822b631f9e51adb11e676f4d79f35eb8afe3317e41e70b898feae89b5cbb8`. Both remain byte exact through both diagnostic publications. These observations corroborate the source mechanism. They do not execute the failed carrier's remaining actions or establish a new passing case.

## Minimum honest oracle recommendation

Keep the original failure and frozen input. Establish an independent no-action ordinary-publication baseline from that exact raw input using the existing open and same-class serialization APIs, without calling any revision method. Compare the zero-resolution CLI output against that complete package baseline, including content types and relationships. Retain separate exact checks that original main/footnotes bytes, revision IDs and marker payloads survive, and that the source file is unchanged. Admit only the independently established default-styles bundle and associated ordinary serialization differences. Do not postprocess actual output or ignore arbitrary metadata.

Second-save idempotence is corroboration, not a sufficient oracle by itself. An erroneous first action could also become idempotent. `OpcPackage.parts` alone does not cover the two changed control members, so the complete-package comparison must include them through an existing observer. No new dependency or API is implied.

Root must reconcile the stage distinction explicitly against plan line 173 before claiming this local gate. If literal raw ZIP-member retention is intended across the CLI's existing save boundary, the current output fails that condition and needs a separately authorized implementation response. This report grants no preservation waiver or automatic contract amendment.

## Pins and remaining debt

Reviewed revision source SHA-256 is `747f97e7817be5fc8e77e2c8d3d7f6159abc47231bdf5e031b43ea132ef54fac`. Reviewed CLI carrier SHA-256 is `cd71a830142fe871aaf49d149df1eafa87cc10b9c4ab625e0725007bcd8e452f`. Approved plan SHA-256 is `77550231b3cfe48f6b5715cbe0ab819630019c36399d9bd404bf0f6bd7597a02`.

The actual third CLI case remains failed. Its later numeric/date checks, no-env companion and downstream lint remain unexecuted in P4. No full/native/SDK/typing/packaging/final-union acceptance, provider completion or changed carry disposition is claimed. Zero additional product findings are established in this bounded classification. All earlier failed attempts remain valid evidence.
