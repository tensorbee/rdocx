use std::fs;
use std::io::Read;
use std::path::{Path, PathBuf};
use std::process::{Command, Output, Stdio};
use std::sync::atomic::{AtomicUsize, Ordering};

use oxml_opc::OpcPackage;
use oxml_opc::relationship::rel_types;
use rdocx::{Document, RenderOptions, RevisionStyle, RevisionView, WordPackageClass};
use serde_json::{Value, json};

static TEMP_COUNTER: AtomicUsize = AtomicUsize::new(0);

struct TempWorkspace {
    path: PathBuf,
}

impl TempWorkspace {
    fn new(label: &str) -> Self {
        let id = TEMP_COUNTER.fetch_add(1, Ordering::Relaxed);
        let path =
            std::env::temp_dir().join(format!("rdocx-cli-{label}-{}-{id}", std::process::id()));
        fs::create_dir(&path).expect("create temporary workspace");
        Self { path }
    }
}

impl Drop for TempWorkspace {
    fn drop(&mut self) {
        let _ = fs::remove_dir_all(&self.path);
    }
}

fn cli(args: &[&str]) -> Output {
    Command::new(env!("CARGO_BIN_EXE_rdocx"))
        .args(args)
        .output()
        .expect("run rdocx CLI")
}

/// Runs the CLI while its reader takes a short prefix of standard output and
/// then closes it, as `| head -1` does.
fn cli_with_closed_stdout(args: &[&str]) -> Output {
    let mut child = Command::new(env!("CARGO_BIN_EXE_rdocx"))
        .args(args)
        .stdout(Stdio::piped())
        .stderr(Stdio::piped())
        .spawn()
        .expect("spawn rdocx CLI");
    let mut stdout = child.stdout.take().expect("piped stdout");
    stdout
        .read_exact(&mut [0; 64])
        .expect("read an output prefix");
    drop(stdout);
    child.wait_with_output().expect("wait for rdocx CLI")
}

fn assert_success(output: &Output, command: &str) {
    assert!(
        output.status.success(),
        "{command} failed with {}: {}",
        output.status,
        String::from_utf8_lossy(&output.stderr)
    );
    assert!(
        output.stderr.is_empty(),
        "{command} wrote stderr: {}",
        String::from_utf8_lossy(&output.stderr)
    );
}

/// Asserts success and that stderr carries only font-substitution facts.
fn assert_success_with_font_diagnostics(output: &Output, command: &str) -> String {
    assert!(
        output.status.success(),
        "{command} failed with {}: {}",
        output.status,
        String::from_utf8_lossy(&output.stderr)
    );
    let stderr = String::from_utf8_lossy(&output.stderr).into_owned();
    for line in stderr.lines() {
        assert!(
            line.starts_with("Font '")
                && line.contains("' substituted: selected '")
                && line.ends_with(" tier"),
            "{command} wrote an unexpected diagnostic: {line}"
        );
    }
    stderr
}

/// Asserts that `args` refuses to replace an existing `output` and leaves it
/// byte-identical, and that the same command with `--force` replaces it.
fn assert_existing_output_needs_force(args: &[&str], output: &Path) {
    fs::write(output, b"keep me").unwrap();
    let refused = cli(args);
    assert_eq!(refused.status.code(), Some(1), "{args:?} was not refused");
    assert_eq!(
        String::from_utf8_lossy(&refused.stderr),
        format!(
            "Error: output already exists: {} (pass --force to replace it)\n",
            output.display()
        )
    );
    assert_eq!(fs::read(output).unwrap(), b"keep me");

    let forced = [args, &["--force"]].concat();
    let diagnostics = assert_success_with_font_diagnostics(&cli(&forced), &forced.join(" "));
    assert!(
        diagnostics.is_empty()
            || diagnostics
                == "Font 'Calibri' substituted: selected 'Carlito' from the bundled tier\n",
        "{diagnostics}"
    );
    assert_ne!(fs::read(output).unwrap(), b"keep me");
    assert!(
        fs::read_dir(output.parent().unwrap())
            .unwrap()
            .all(|entry| {
                !entry
                    .unwrap()
                    .file_name()
                    .to_string_lossy()
                    .ends_with(".tmp")
            })
    );
}

/// Asserts that `args`, whose output is `input` under some spelling, leaves
/// the input byte-identical with and without `--force`.
fn assert_input_is_never_replaced(args: &[&str], input: &Path, output: &str) {
    let before = fs::read(input).unwrap();
    for force in [&[][..], &["--force"]] {
        let refused = cli(&[args, force].concat());
        assert_eq!(refused.status.code(), Some(1), "{args:?} {force:?}");
        assert_eq!(
            String::from_utf8_lossy(&refused.stderr),
            format!("Error: output is the input file: {output}\n")
        );
        assert_eq!(fs::read(input).unwrap(), before, "{args:?} {force:?}");
    }
}

fn fixture_document(paragraphs: &[&str]) -> Document {
    let mut document = Document::new();
    document.set_title("CLI fixture");
    document.set_author("rdocx tests");
    document.set_subject("command integration");
    document.set_keywords("cli,test");
    for text in paragraphs {
        document.add_paragraph(text);
    }
    document
}

fn write_document(path: &Path, paragraphs: &[&str]) {
    fixture_document(paragraphs)
        .save(path)
        .expect("write DOCX fixture");
}

fn write_revision_fixture(path: &Path) {
    let mut document = fixture_document(&[]);
    let mut paragraph = document.add_paragraph("");
    paragraph.add_run("Alpha");
    paragraph.add_run("Bravo");
    paragraph.add_run("Charlie");
    drop(paragraph);
    document.save(path).unwrap();

    let revisions = [
        ("Alpha", 10, "Alice", "2026-01-01T00:00:00Z"),
        ("Bravo", 20, "Bob", "2026-01-02T00:00:00Z"),
        ("Charlie", 30, "Alice", "2026-01-03T00:00:00Z"),
    ];
    for (text, id, author, timestamp) in revisions {
        rewrite_run(path, text, |run| {
            format!(
                "<w:ins w:id=\"{id}\" w:author=\"{author}\" w:date=\"{timestamp}\">{run}</w:ins>"
            )
        });
    }
    assert_eq!(Document::open(path).unwrap().revisions().len(), 3);
}

/// Replace the main-story run whose text is exactly `text` with `rewrite(run)`.
fn rewrite_run(path: &Path, text: &str, rewrite: impl FnOnce(&str) -> String) {
    let mut package = OpcPackage::open(path).unwrap();
    let part = package.main_document_part().unwrap();
    let mut xml = String::from_utf8(package.get_part(&part).unwrap().to_vec()).unwrap();
    let marker = format!(">{text}</w:t>");
    let text_position = xml.find(&marker).expect("fixture text is present");
    let run_start = xml[..text_position]
        .rfind("<w:r")
        .expect("fixture run starts before text");
    let run_end = text_position
        + xml[text_position..]
            .find("</w:r>")
            .expect("fixture run ends after text")
        + "</w:r>".len();
    let replacement = rewrite(&xml[run_start..run_end]);
    xml.replace_range(run_start..run_end, &replacement);
    package.set_part(&part, xml.into_bytes());
    package.save(path).unwrap();
}

/// Write the skills acceptance suite's every-story document: NEEDLE once in
/// the body, a body table cell, a VML text box, the default header, the
/// default footer and a table cell in it, the first-page footer, a footnote,
/// and an endnote.
fn write_every_story_fixture(path: &Path) {
    let mut document = fixture_document(&["Body NEEDLE one."]);
    {
        let mut table = document.add_table(1, 2);
        table.cell(0, 1).unwrap().set_text("Cell NEEDLE");
    }
    let footnote = document.add_footnote("Footnote NEEDLE.");
    document
        .add_paragraph("Footnote here")
        .add_footnote_ref(footnote);
    document.set_header("Header NEEDLE");
    document.set_footer("Footer NEEDLE");
    document.set_first_page_footer("First footer NEEDLE");
    document.save(path).unwrap();

    rewrite_run(path, "Footnote here", |run| {
        format!(
            r#"{run}<w:r><w:endnoteReference w:id="1"/></w:r><w:r><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:100pt;height:50pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>Text box NEEDLE</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>"#
        )
    });
    let mut package = OpcPackage::open(path).unwrap();
    let footer = package
        .parts
        .iter()
        .find(|(name, xml)| {
            name.starts_with("/word/footer")
                && String::from_utf8_lossy(xml).contains(">Footer NEEDLE<")
        })
        .map(|(name, _)| name.clone())
        .expect("fixture has a default footer");
    let footer_xml = String::from_utf8(package.get_part(&footer).unwrap().to_vec())
        .unwrap()
        .replacen(
            "</w:ftr>",
            r#"<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4320"/></w:tblGrid><w:tr><w:tc><w:tcPr/><w:p><w:r><w:t>Footer cell NEEDLE</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p/></w:ftr>"#,
            1,
        );
    package.set_part(&footer, footer_xml.into_bytes());
    package.set_part(
        "/word/endnotes.xml",
        br#"<w:endnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote><w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote><w:endnote w:id="1"><w:p><w:r><w:endnoteRef/></w:r><w:r><w:t xml:space="preserve"> Endnote NEEDLE.</w:t></w:r></w:p></w:endnote></w:endnotes>"#
            .to_vec(),
    );
    package.content_types.add_override(
        "/word/endnotes.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml",
    );
    package
        .get_or_create_part_rels("/word/document.xml")
        .add(rel_types::ENDNOTES, "endnotes.xml");
    package.save(path).unwrap();
}

fn package_part_text(path: &Path, part: &str) -> String {
    let package = OpcPackage::open(path).unwrap();
    String::from_utf8(package.get_part(part).expect("part is present").to_vec()).unwrap()
}

fn header_part_name(path: &Path) -> String {
    let package = OpcPackage::open(path).unwrap();
    let mut headers = package
        .parts
        .keys()
        .filter(|name| name.starts_with("/word/header"))
        .cloned()
        .collect::<Vec<_>>();
    assert_eq!(headers.len(), 1, "fixture has one header part");
    headers.remove(0)
}

/// Concatenate the text of every `w:delText` element, like the acceptance
/// suite's `<w:delText[^>]*>([^<]*)</w:delText>` search.
fn deleted_text(xml: &str) -> String {
    let mut deleted = String::new();
    let mut rest = xml;
    while let Some(start) = rest.find("<w:delText") {
        rest = &rest[start..];
        let tag_end = rest.find('>').expect("delText start tag ends");
        if rest[..tag_end].ends_with('/') {
            rest = &rest[tag_end..];
            continue;
        }
        let content_end = rest.find("</w:delText>").expect("delText element ends");
        deleted.push_str(&rest[tag_end + 1..content_end]);
        rest = &rest[content_end..];
    }
    deleted
}

fn path_text(path: &Path) -> &str {
    path.to_str().expect("temporary path is UTF-8")
}

fn png_dimensions(bytes: &[u8]) -> (u32, u32) {
    assert!(bytes.starts_with(b"\x89PNG\r\n\x1a\n"));
    assert_eq!(&bytes[12..16], b"IHDR");
    (
        u32::from_be_bytes(bytes[16..20].try_into().unwrap()),
        u32::from_be_bytes(bytes[20..24].try_into().unwrap()),
    )
}

#[test]
fn inspect_json_uses_the_shared_schema() {
    let temp = TempWorkspace::new("inspect");
    let input = temp.path.join("structure.docx");
    let mut document = fixture_document(&["First", "Second"]);
    {
        let mut table = document.add_table(1, 2);
        table.cell(0, 0).unwrap().set_text("Left");
        table.cell(0, 1).unwrap().set_text("Right");
    }
    document.save(&input).unwrap();

    let output = cli(&["inspect", path_text(&input), "--json"]);
    assert_success(&output, "inspect");
    let value: serde_json::Value = serde_json::from_slice(&output.stdout).unwrap();

    assert_eq!(
        value,
        json!({
            "schema": 1,
            "file": path_text(&input),
            "paragraphs": 2,
            "tables": 1,
            "content_elements": 3,
            "metadata": {
                "title": "CLI fixture",
                "author": "rdocx tests",
                "subject": "command integration",
                "keywords": "cli,test",
            },
            "styles_used": [],
            "word_count": 4,
            "character_count": 20,
            "page_count": 1,
            "count_scope": "accepted-main-body",
            "character_include_spaces": true,
            "page_count_source": "deterministic-layout",
            "diagnostics": ["Font 'Calibri' substituted: selected 'Carlito' from the bundled tier"],
            "pictures": [],
        })
    );
}

#[test]
fn text_prints_body_and_table_content_in_document_order() {
    let temp = TempWorkspace::new("text");
    let input = temp.path.join("content.docx");
    let mut document = fixture_document(&["Body first"]);
    {
        let mut table = document.add_table(1, 2);
        table.cell(0, 0).unwrap().set_text("Left cell");
        table.cell(0, 1).unwrap().set_text("Right cell");
    }
    document.add_paragraph("Body second");
    document.save(&input).unwrap();

    let output = cli(&["text", path_text(&input)]);
    assert_success(&output, "text");
    assert_eq!(
        String::from_utf8(output.stdout).unwrap(),
        "Body first\nLeft cell\tRight cell\t\nBody second\n"
    );
}

/// Give the integer after the first `marker` in `part` a decimal part.
fn add_decimal_part(package: &mut OpcPackage, part: &str, marker: &str, decimals: &str) {
    let mut xml = String::from_utf8(package.get_part(part).unwrap().to_vec()).unwrap();
    let start = xml.find(marker).expect("marker is present") + marker.len();
    let end = start + xml[start..].find('"').expect("attribute value ends");
    xml.insert_str(end, decimals);
    package.set_part(part, xml.into_bytes());
}

/// #246: Google Docs writes integer measurements with a decimal part, and
/// every command refused such a file, read-only ones included.
#[test]
fn text_and_validate_read_decimal_measurements_and_name_a_refused_one() {
    let temp = TempWorkspace::new("decimal-measurements");
    let input = temp.path.join("decimal.docx");
    let refused = temp.path.join("refused.docx");
    let mut document = fixture_document(&["Body first"]);
    {
        let mut table = document.add_table(1, 2);
        table.cell(0, 0).unwrap().set_text("Left cell");
        table.cell(0, 1).unwrap().set_text("Right cell");
    }
    document.save(&input).unwrap();

    let mut package = OpcPackage::open(&input).unwrap();
    let body = package.main_document_part().unwrap();
    add_decimal_part(&mut package, &body, r#"<w:gridCol w:w=""#, ".0000000000005");
    add_decimal_part(&mut package, &body, r#"<w:pgSz w:w=""#, ".0");
    add_decimal_part(&mut package, &body, r#"w:top=""#, ".0");
    add_decimal_part(&mut package, "/word/styles.xml", r#"<w:sz w:val=""#, ".0");
    add_decimal_part(&mut package, "/word/styles.xml", r#"w:after=""#, ".0");
    package.save(&input).unwrap();

    let output = cli(&["text", path_text(&input)]);
    assert_success(&output, "text");
    assert_eq!(
        String::from_utf8(output.stdout).unwrap(),
        "Body first\nLeft cell\tRight cell\t\n"
    );
    let output = cli(&["validate", path_text(&input)]);
    assert_success(&output, "validate");
    assert_eq!(
        String::from_utf8(output.stdout).unwrap(),
        format!("OK — no issues found in {}\n", input.display())
    );

    add_decimal_part(&mut package, &body, r#"<w:pgSz w:w=""#, "e4");
    package.save(&refused).unwrap();
    for command in ["text", "validate"] {
        let output = cli(&[command, path_text(&refused)]);
        assert_eq!(output.status.code(), Some(1), "{command}");
        let stderr = String::from_utf8(output.stderr).unwrap();
        assert!(
            stderr.contains(r#"w:pgSz/@w:w "12240.0e4" is not an integer measurement"#),
            "{command}: {stderr}"
        );
    }
}

#[test]
fn printing_commands_end_cleanly_when_the_reader_closes_stdout() {
    let temp = TempWorkspace::new("closed-stdout");
    let input = temp.path.join("long.docx");
    // Several hundred kilobytes outgrow a default pipe buffer, so the CLI
    // is still writing when its reader goes away.
    let lines = (0..20_000)
        .map(|index| format!("Line {index}, lorem ipsum dolor sit amet."))
        .collect::<Vec<_>>();
    write_document(
        &input,
        &lines.iter().map(String::as_str).collect::<Vec<_>>(),
    );

    let empty = temp.path.join("empty.docx");
    write_document(&empty, &[]);

    for args in [
        vec!["text", path_text(&input)],
        vec!["text", path_text(&input), "--json"],
        vec!["diff", path_text(&empty), path_text(&input)],
    ] {
        let output = cli_with_closed_stdout(&args);
        assert_success(&output, &args.join(" "));
    }
    // The verdict of `diff --exit-code` survives the closed pipe.
    let output =
        cli_with_closed_stdout(&["diff", "--exit-code", path_text(&empty), path_text(&input)]);
    assert_eq!(output.status.code(), Some(1));
    assert!(output.stderr.is_empty());
}

#[test]
fn validate_keeps_its_verdict_when_the_reader_closes_stdout() {
    let temp = TempWorkspace::new("validate-closed-stdout");
    let valid = temp.path.join("valid.docx");
    let corrupt = temp.path.join("corrupt.docx");
    write_document(&valid, &["Valid content"]);
    // Thousands of undeclared parts make a report that outgrows a default pipe
    // buffer, so the CLI is still writing when its reader goes away.
    let mut package = OpcPackage::open(&valid).unwrap();
    for index in 0..3_000 {
        package.set_part(&format!("/word/undeclared{index}.dat"), Vec::new());
    }
    package.save(&corrupt).unwrap();

    let output = cli_with_closed_stdout(&["validate", path_text(&corrupt)]);
    assert_eq!(output.status.code(), Some(1));
    assert!(
        output.stderr.is_empty(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
}

#[cfg(target_os = "linux")]
#[test]
fn a_failing_stdout_other_than_a_closed_pipe_is_an_error() {
    let temp = TempWorkspace::new("full-stdout");
    let input = temp.path.join("short.docx");
    write_document(&input, &["No space left"]);
    let full = fs::OpenOptions::new()
        .write(true)
        .open("/dev/full")
        .expect("open /dev/full");

    let output = Command::new(env!("CARGO_BIN_EXE_rdocx"))
        .args(["text", path_text(&input)])
        .stdout(full)
        .output()
        .expect("run rdocx CLI");
    assert_eq!(output.status.code(), Some(1));
    let stderr = String::from_utf8(output.stderr).unwrap();
    assert!(stderr.starts_with("Error: "), "{stderr}");
    assert!(!stderr.contains("panicked"), "{stderr}");
}

#[test]
fn text_prints_paragraphs_wrapped_by_a_body_content_control() {
    let temp = TempWorkspace::new("text-content-control");
    let input = temp.path.join("control.docx");
    write_document(&input, &["Body text"]);

    let mut package =
        OpcPackage::from_reader(std::io::Cursor::new(fs::read(&input).unwrap())).unwrap();
    let xml = std::str::from_utf8(package.get_part("/word/document.xml").unwrap())
        .unwrap()
        .replacen(
            "<w:body>",
            r#"<w:body><w:sdt><w:sdtPr><w:tag w:val="goog_rdk_1"/></w:sdtPr><w:sdtContent><w:p><w:r><w:t>Wrapped paragraph</w:t></w:r></w:p></w:sdtContent></w:sdt>"#,
            1,
        );
    package.set_part("/word/document.xml", xml.into_bytes());
    let mut file = fs::File::create(&input).unwrap();
    package.write_to(&mut file).unwrap();

    let output = cli(&["text", path_text(&input)]);
    assert_success(&output, "text");
    assert_eq!(
        String::from_utf8(output.stdout).unwrap(),
        "Wrapped paragraph\nBody text\n"
    );
}

#[test]
fn plain_text_prints_the_accepted_view_of_tracked_changes() {
    let temp = TempWorkspace::new("text-tracked");
    let input = temp.path.join("tracked.docx");
    let mut document = fixture_document(&[]);
    {
        let mut paragraph = document.add_paragraph("");
        paragraph.add_run("Tracked: ");
        paragraph.add_run("ins NEEDLE");
        paragraph.add_run("gone");
    }
    {
        let mut table = document.add_table(1, 1);
        table.cell(0, 0).unwrap().set_text("cell NEEDLE");
    }
    document.save(&input).unwrap();
    rewrite_run(&input, "ins NEEDLE", |run| {
        format!(r#"<w:ins w:id="1" w:author="Ada" w:date="2026-09-29T08:00:00Z">{run}</w:ins>"#)
    });
    rewrite_run(&input, "gone", |run| {
        let run = run
            .replace("<w:t", "<w:delText")
            .replace("</w:t>", "</w:delText>");
        format!(r#"<w:del w:id="2" w:author="Ada" w:date="2026-09-29T08:00:00Z">{run}</w:del>"#)
    });
    rewrite_run(&input, "cell NEEDLE", |run| {
        format!(r#"<w:ins w:id="3" w:author="Ada" w:date="2026-09-29T08:00:00Z">{run}</w:ins>"#)
    });
    assert_eq!(Document::open(&input).unwrap().revisions().len(), 3);

    let plain = cli(&["text", path_text(&input)]);
    assert_success(&plain, "plain text");
    assert_eq!(
        String::from_utf8(plain.stdout).unwrap(),
        "Tracked: ins NEEDLE\ncell NEEDLE\t\n"
    );

    let structured = cli(&["text", path_text(&input), "--json"]);
    assert_success(&structured, "structured text");
    let value: serde_json::Value = serde_json::from_slice(&structured.stdout).unwrap();
    let texts = value["paragraphs"]
        .as_array()
        .unwrap()
        .iter()
        .map(|paragraph| paragraph["text"].as_str().unwrap())
        .collect::<Vec<_>>();
    assert_eq!(texts, ["Tracked: ins NEEDLE", "cell NEEDLE"]);
}

#[test]
fn text_views_read_every_story_after_the_body() {
    let temp = TempWorkspace::new("text-every-story");
    let input = temp.path.join("every-story.docx");
    write_every_story_fixture(&input);

    // The body keeps its exact form, and each other story follows under one
    // line naming its kind and part. A footer lists its own paragraphs, the
    // last one empty, before the cell of its table.
    let plain = cli(&["text", path_text(&input)]);
    assert_success(&plain, "plain text");
    assert_eq!(
        String::from_utf8(plain.stdout).unwrap(),
        "Body NEEDLE one.\n\tCell NEEDLE\t\nFootnote here\n\
         --- text_box (/word/document.xml) ---\nText box NEEDLE\n\
         --- header (/word/header1.xml) ---\nHeader NEEDLE\n\
         --- footer (/word/footer1.xml) ---\nFooter NEEDLE\n\nFooter cell NEEDLE\n\
         --- footer (/word/footerFirst1.xml) ---\nFirst footer NEEDLE\n\
         --- footnote (/word/footnotes.xml) ---\n Footnote NEEDLE.\n\
         --- endnote (/word/endnotes.xml) ---\n Endnote NEEDLE.\n"
    );

    let structured = cli(&["text", path_text(&input), "--json"]);
    assert_success(&structured, "structured text");
    let value: Value = serde_json::from_slice(&structured.stdout).unwrap();
    assert_eq!(value["scope"], "all-supported-stories");
    assert_eq!(
        value["paragraphs"]
            .as_array()
            .unwrap()
            .iter()
            .map(|paragraph| paragraph["text"].as_str().unwrap())
            .collect::<Vec<_>>(),
        ["Body NEEDLE one.", "", "Cell NEEDLE", "Footnote here"]
    );
    let story = |kind: &str, part_name: &str, items: Value| json!({ "kind": kind, "part_name": part_name, "owner_index": 0, "items": items });
    let paragraph = |index: usize, text: &str| json!({ "index_path": [index], "kind": "paragraph", "text": text });
    assert_eq!(
        value["stories"],
        json!([
            story(
                "text_box",
                "/word/document.xml",
                json!([paragraph(0, "Text box NEEDLE")])
            ),
            story(
                "header",
                "/word/header1.xml",
                json!([paragraph(0, "Header NEEDLE")])
            ),
            story(
                "footer",
                "/word/footer1.xml",
                json!([paragraph(0, "Footer NEEDLE"), paragraph(2, "")])
            ),
            story(
                "table_cell",
                "/word/footer1.xml",
                json!([paragraph(1, "Footer cell NEEDLE")])
            ),
            story(
                "footer",
                "/word/footerFirst1.xml",
                json!([paragraph(0, "First footer NEEDLE")])
            ),
            story(
                "footnote",
                "/word/footnotes.xml",
                json!([paragraph(0, " Footnote NEEDLE.")])
            ),
            story(
                "endnote",
                "/word/endnotes.xml",
                json!([paragraph(0, " Endnote NEEDLE.")])
            ),
        ])
    );

    let markdown = temp.path.join("every-story.md");
    let output = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "md",
        "-o",
        path_text(&markdown),
    ]);
    assert_success(&output, "convert markdown");
    assert_eq!(
        fs::read_to_string(&markdown).unwrap(),
        "Body NEEDLE one.\n\n|  | Cell NEEDLE |\n| --- | --- |\n\nFootnote here\n\n---\n\n\
         **text_box** (/word/document.xml)\n\nText box NEEDLE\n\n\
         **header** (/word/header1.xml)\n\nHeader NEEDLE\n\n\
         **footer** (/word/footer1.xml)\n\nFooter NEEDLE\n\nFooter cell NEEDLE\n\n\
         **footer** (/word/footerFirst1.xml)\n\nFirst footer NEEDLE\n\n\
         **footnote** (/word/footnotes.xml)\n\nFootnote NEEDLE.\n\n\
         **endnote** (/word/endnotes.xml)\n\nEndnote NEEDLE.\n\n"
    );

    let html = temp.path.join("every-story.html");
    let output = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "html",
        "-o",
        path_text(&html),
    ]);
    assert_success(&output, "convert HTML");
    let html = fs::read_to_string(&html).unwrap();
    assert!(
        html.ends_with(
            "<p>Footnote here</p>\n\n<hr>\n\
             <section>\n<p><strong>text_box</strong> (/word/document.xml)</p>\n<p>Text box NEEDLE</p>\n</section>\n\
             <section>\n<p><strong>header</strong> (/word/header1.xml)</p>\n<p>Header NEEDLE</p>\n</section>\n\
             <section>\n<p><strong>footer</strong> (/word/footer1.xml)</p>\n<p>Footer NEEDLE</p>\n<p>Footer cell NEEDLE</p>\n</section>\n\
             <section>\n<p><strong>footer</strong> (/word/footerFirst1.xml)</p>\n<p>First footer NEEDLE</p>\n</section>\n\
             <section>\n<p><strong>footnote</strong> (/word/footnotes.xml)</p>\n<p>Footnote NEEDLE.</p>\n</section>\n\
             <section>\n<p><strong>endnote</strong> (/word/endnotes.xml)</p>\n<p>Endnote NEEDLE.</p>\n</section>\n\
             </body>\n</html>"
        ),
        "{html}"
    );
}

#[test]
fn text_views_read_comments_but_conversions_leave_them_out() {
    let temp = TempWorkspace::new("text-comment-story");
    let input = temp.path.join("source.docx");
    let commented = temp.path.join("commented.docx");
    let mut document = fixture_document(&["Reviewed text"]);
    document.set_header("Head <b> & co");
    // An empty first-page header has no text to print.
    document.set_first_page_header("");
    document.save(&input).unwrap();
    let output = cli(&[
        "comment",
        "add",
        path_text(&input),
        "--start-paragraph",
        "0",
        "--start-run",
        "0",
        "--end-paragraph",
        "0",
        "--end-run",
        "1",
        "--author",
        "Reviewer",
        "--text",
        "Check this",
        "-o",
        path_text(&commented),
    ]);
    assert_success(&output, "comment add");

    let structured = cli(&["text", path_text(&commented), "--json"]);
    assert_success(&structured, "structured text");
    let value: Value = serde_json::from_slice(&structured.stdout).unwrap();
    assert_eq!(
        value["stories"]
            .as_array()
            .unwrap()
            .iter()
            .map(|story| (story["kind"].as_str().unwrap(), story["items"].clone()))
            .collect::<Vec<_>>(),
        [
            (
                "header",
                json!([{"index_path": [0], "kind": "paragraph", "text": "Head <b> & co"}])
            ),
            (
                "header",
                json!([{"index_path": [0], "kind": "paragraph", "text": ""}])
            ),
            (
                "comment",
                json!([{"index_path": [0], "kind": "paragraph", "text": "Check this"}])
            ),
        ]
    );

    let plain = cli(&["text", path_text(&commented)]);
    assert_success(&plain, "plain text");
    assert_eq!(
        String::from_utf8(plain.stdout).unwrap(),
        "Reviewed text\n--- header (/word/header1.xml) ---\nHead <b> & co\n\
         --- comment (/word/comments.xml) ---\nCheck this\n"
    );

    // A comment is a review annotation, not document content, so a converted
    // document keeps the header and leaves the comment out.
    let markdown = temp.path.join("commented.md");
    let html = temp.path.join("commented.html");
    for (format, path) in [("md", &markdown), ("html", &html)] {
        let output = cli(&[
            "convert",
            path_text(&commented),
            "--to",
            format,
            "-o",
            path_text(path),
        ]);
        assert_success(&output, "convert");
    }
    assert_eq!(
        fs::read_to_string(&markdown).unwrap(),
        "Reviewed text\n\n---\n\n**header** (/word/header1.xml)\n\nHead \\<b> & co\n\n"
    );
    let html = fs::read_to_string(&html).unwrap();
    assert!(
        html.contains(
            "<section>\n<p><strong>header</strong> (/word/header1.xml)</p>\n\
             <p>Head &lt;b&gt; &amp; co</p>\n</section>\n</body>"
        ),
        "{html}"
    );
    assert!(!html.contains("Check this"), "{html}");
}

/// F-X324: story text and part names in converted Markdown are escaped as the
/// body writer escapes its own text, so a header cannot inject Markdown or raw
/// HTML. Plain text and HTML conversion keep the raw text.
#[test]
fn markdown_conversion_escapes_story_text_and_part_names_as_the_body_does() {
    const LINES: [&str; 15] = [
        "*bold*",
        "[link](x)",
        "<img src=x onerror=alert(1)>",
        "# heading",
        "- item",
        "`code`",
        "1. one",
        "> quote",
        "~~strike~~",
        "_under_",
        r"back\slash",
        "![img](x)",
        "+ plus",
        "===",
        "Plain text, with commas. And (parens) & ampersand 100% fine!",
    ];
    let temp = TempWorkspace::new("markdown-story-escaping");
    let input = temp.path.join("stories.docx");
    let mut document = fixture_document(&LINES);
    document.set_header("HEADER-SEED");
    document.set_footer("FOOTER-SEED");
    document.save(&input).unwrap();
    let mut story = String::new();
    for line in LINES {
        let text = line
            .replace('&', "&amp;")
            .replace('<', "&lt;")
            .replace('>', "&gt;");
        story.push_str(&format!(
            r#"<w:p><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>"#
        ));
    }
    story.push_str(r#"<w:p><w:r><w:t>safe</w:t></w:r><w:r><w:br/></w:r><w:r><w:t xml:space="preserve"># second line</w:t></w:r></w:p>"#);
    // Story text is trimmed before it is escaped, so four leading spaces
    // cannot hide a block marker from the escaper. The body writer keeps
    // such a line as indented code, so the paragraph is in the stories only.
    story.push_str(
        r#"<w:p><w:r><w:t xml:space="preserve">    # four space heading</w:t></w:r></w:p>"#,
    );
    let header = header_part_name(&input);
    let renamed = "/word/h*e*a_d_~~er~~+(x).xml";
    let mut package = OpcPackage::open(&input).unwrap();
    for (seed, part) in [
        ("HEADER-SEED", header.clone()),
        ("FOOTER-SEED", "/word/footer1.xml".to_owned()),
    ] {
        let xml = String::from_utf8(package.get_part(&part).unwrap().to_vec()).unwrap();
        let at = xml.find(seed).unwrap();
        let start = xml[..at].rfind("<w:p>").unwrap();
        let end = at + xml[at..].find("</w:p>").unwrap() + "</w:p>".len();
        let mut edited = xml.clone();
        edited.replace_range(start..end, &story);
        package.set_part(&part, edited.into_bytes());
    }
    let header_xml = package.get_part(&header).unwrap().to_vec();
    package.remove_part(&header).unwrap();
    package.set_part(renamed, header_xml);
    package.content_types.add_override(
        renamed,
        "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
    );
    let relationships = package.get_or_create_part_rels("/word/document.xml");
    for relationship in &mut relationships.items {
        if relationship.target == header.trim_start_matches("/word/") {
            relationship.target = renamed.trim_start_matches("/word/").to_owned();
        }
    }
    package.save(&input).unwrap();

    let markdown_path = temp.path.join("stories.md");
    let html_path = temp.path.join("stories.html");
    for (format, path) in [("md", &markdown_path), ("html", &html_path)] {
        let output = cli(&[
            "convert",
            path_text(&input),
            "--to",
            format,
            "-o",
            path_text(path),
        ]);
        assert_success(&output, "convert");
    }
    let markdown = fs::read_to_string(&markdown_path).unwrap();
    let escaped = [
        r"\*bold\*",
        r"\[link\](x)",
        r"\<img src=x onerror=alert(1)>",
        r"\# heading",
        r"\- item",
        r"\`code\`",
        r"1\. one",
        r"\> quote",
        r"\~\~strike\~\~",
        r"\_under\_",
        r"back\\slash",
        r"!\[img\](x)",
        r"\+ plus",
        r"\===",
        "Plain text, with commas. And (parens) & ampersand 100% fine!",
        "safe\n\\# second line",
        r"\# four space heading",
    ];
    let body = escaped[..LINES.len()].join("\n\n");
    let story = escaped.join("\n\n");
    // The body writer's own output is the reference, and each story part
    // repeats it line for line.
    assert_eq!(
        markdown,
        format!(
            "{body}\n\n---\n\n\
             **header** (/word/h\\*e\\*a\\_d\\_\\~\\~er\\~\\~+(x).xml)\n\n{story}\n\n\
             **footer** (/word/footer1.xml)\n\n{story}\n\n"
        )
    );

    // HTML escapes for HTML only, and the plain text view keeps the raw text.
    let html = fs::read_to_string(&html_path).unwrap();
    assert!(
        html.contains(
            "<p><strong>header</strong> (/word/h*e*a_d_~~er~~+(x).xml)</p>\n<p>*bold*</p>\n<p>[link](x)</p>\n\
             <p>&lt;img src=x onerror=alert(1)&gt;</p>\n<p># heading</p>"
        ),
        "{html}"
    );
    let plain = cli(&["text", path_text(&input)]);
    assert_success(&plain, "plain text");
    assert!(
        String::from_utf8(plain.stdout)
            .unwrap()
            .contains("---\n*bold*\n[link](x)\n<img src=x onerror=alert(1)>\n# heading\n- item\n"),
        "plain text keeps the raw story text"
    );
}

/// F-X330: story text and part names take the body writer's escaping through
/// `escape_markdown_text`, so a header cannot start a block or a table after
/// a carriage return, or code after a blank line, and a part name holding a
/// reference is shown as written.
#[test]
fn markdown_story_line_endings_and_delimiter_rows_keep_document_text() {
    let temp = TempWorkspace::new("markdown-story-line-endings");
    let input = temp.path.join("stories.docx");
    let mut document = fixture_document(&["Body"]);
    document.set_header("HEADER-SEED");
    document.save(&input).unwrap();
    let header = header_part_name(&input);
    let mut package = OpcPackage::open(&input).unwrap();
    let xml = String::from_utf8(package.get_part(&header).unwrap().to_vec()).unwrap();
    assert_eq!(xml.matches(">HEADER-SEED<").count(), 1);
    let xml = xml.replace(
        "<w:t>HEADER-SEED</w:t></w:r>",
        r#"<w:t xml:space="preserve">safe&#13;# heading&#13;- item</w:t></w:r></w:p><w:p><w:r><w:t xml:space="preserve">c|d&#13;&#10;:-|-:</w:t></w:r></w:p><w:p><w:r><w:t xml:space="preserve">A | B</w:t></w:r></w:p><w:p><w:r><w:t>a</w:t></w:r><w:r><w:br/></w:r><w:r><w:br/></w:r><w:r><w:t xml:space="preserve">    code</w:t></w:r>"#,
    );
    package.remove_part(&header).unwrap();
    let renamed = "/word/h&lt;b&gt;.xml";
    package.set_part(renamed, xml.into_bytes());
    package.content_types.add_override(
        renamed,
        "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml",
    );
    let relationships = package.get_or_create_part_rels("/word/document.xml");
    for relationship in &mut relationships.items {
        if relationship.target == header.trim_start_matches("/word/") {
            relationship.target = renamed.trim_start_matches("/word/").to_owned();
        }
    }
    package.save(&input).unwrap();

    let markdown_path = temp.path.join("stories.md");
    let output = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "md",
        "-o",
        path_text(&markdown_path),
    ]);
    assert_success(&output, "convert");
    assert_eq!(
        fs::read_to_string(&markdown_path).unwrap(),
        "Body\n\n---\n\n**header** (/word/h\\&lt;b\\&gt;.xml)\n\n\
         safe\r\\# heading\r\\- item\n\nc|d\r\n\\:-|-:\n\nA | B\n\na\n\n&#32;   code\n\n"
    );
}

#[test]
fn text_views_never_read_the_fallback_copy_of_a_word_text_box() {
    let temp = TempWorkspace::new("text-word-text-box");
    let input = temp.path.join("text-box.docx");
    write_document(&input, &["Anchor paragraph"]);
    // Word writes a text box twice, DrawingML in mc:Choice and a VML copy in
    // mc:Fallback. The copy holds other text here so that reading it shows.
    rewrite_run(&input, "Anchor paragraph", |run| {
        format!(
            r#"{run}<w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="wps"><w:drawing><wp:anchor xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1"><wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="1270000" cy="635000"/><wp:effectExtent l="0" t="0" r="0" b="0"/><wp:wrapNone/><wp:docPr id="10" name="Text Box 10"/><wp:cNvGraphicFramePr/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1270000" cy="635000"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr><wps:txbx><w:txbxContent><w:p><w:r><w:t>Box NEEDLE</w:t></w:r></w:p></w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml" style="width:100pt;height:50pt"><v:textbox><w:txbxContent><w:p><w:r><w:t>Fallback NEEDLE</w:t></w:r></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>"#
        )
    });

    let markdown = temp.path.join("text-box.md");
    let output = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "md",
        "-o",
        path_text(&markdown),
    ]);
    assert_success(&output, "convert markdown");
    let mut views = vec![fs::read_to_string(&markdown).unwrap()];
    for args in [&["text"][..], &["text", "--json"][..]] {
        let output = cli(&[args, &[path_text(&input)]].concat());
        assert_success(&output, "text");
        views.push(String::from_utf8(output.stdout).unwrap());
    }
    for view in views {
        assert!(!view.contains("Fallback NEEDLE"), "{view}");
        assert!(view.matches("Box NEEDLE").count() <= 1, "{view}");
    }
}

/// #339: a tab or a line break run between "left" and "right" reads as a tab
/// or a line feed in the body, the header, and the footer of both text views.
#[test]
fn text_views_keep_run_tabs_and_breaks_in_every_story() {
    let temp = TempWorkspace::new("text-tabs");
    for (index, (between, expected)) in [
        ("<w:r><w:tab/></w:r>", "left\tright"),
        ("<w:r><w:br/></w:r>", "left\nright"),
        ("<w:r><w:cr/></w:r>", "left\nright"),
    ]
    .into_iter()
    .enumerate()
    {
        let input = temp.path.join(format!("runs-{index}.docx"));
        let mut document = fixture_document(&["left"]);
        document.set_header("left");
        document.set_footer("left");
        document.save(&input).unwrap();
        let mut package = OpcPackage::open(&input).unwrap();
        let parts = package
            .parts
            .keys()
            .filter(|name| {
                name.as_str() == "/word/document.xml"
                    || name.starts_with("/word/header")
                    || name.starts_with("/word/footer")
            })
            .cloned()
            .collect::<Vec<_>>();
        assert_eq!(parts.len(), 3, "{parts:?}");
        for part in parts {
            let xml = String::from_utf8(package.get_part(&part).unwrap().to_vec()).unwrap();
            assert_eq!(xml.matches(">left</w:t></w:r>").count(), 1, "{part}");
            let xml = xml.replace(
                ">left</w:t></w:r>",
                &format!(">left</w:t></w:r>{between}<w:r><w:t>right</w:t></w:r>"),
            );
            package.set_part(&part, xml.into_bytes());
        }
        package.save(&input).unwrap();

        let plain = cli(&["text", path_text(&input)]);
        assert_success(&plain, "plain text");
        assert_eq!(
            String::from_utf8(plain.stdout).unwrap(),
            format!(
                "{expected}\n--- header (/word/header1.xml) ---\n{expected}\n\
                 --- footer (/word/footer1.xml) ---\n{expected}\n"
            ),
            "{between}"
        );

        let structured = cli(&["text", path_text(&input), "--json"]);
        assert_success(&structured, "structured text");
        let value: Value = serde_json::from_slice(&structured.stdout).unwrap();
        assert_eq!(value["paragraphs"][0]["text"], expected, "{between}");
        let stories = value["stories"].as_array().unwrap();
        assert_eq!(
            stories
                .iter()
                .map(|story| story["kind"].as_str().unwrap())
                .collect::<Vec<_>>(),
            ["header", "footer"]
        );
        for story in stories {
            assert_eq!(
                story["items"],
                json!([{ "index_path": [0], "kind": "paragraph", "text": expected }]),
                "{story}"
            );
        }
    }
}

#[test]
fn text_views_keep_the_body_when_a_story_part_cannot_be_read() {
    let temp = TempWorkspace::new("text-unreadable-story");
    let valid = temp.path.join("valid.docx");
    let mut document = fixture_document(&["Body text"]);
    document.set_header("Head");
    document.save(&valid).unwrap();
    let header = header_part_name(&valid);

    // Half of the header part, and a header relationship to a missing part.
    let truncated = temp.path.join("truncated.docx");
    let mut package = OpcPackage::open(&valid).unwrap();
    let xml = package.get_part(&header).unwrap().to_vec();
    package.set_part(&header, xml[..xml.len() / 2].to_vec());
    package.save(&truncated).unwrap();
    let missing = temp.path.join("missing.docx");
    let mut package = OpcPackage::open(&valid).unwrap();
    package.remove_part(&header).unwrap();
    package.save(&missing).unwrap();

    for (input, reason) in [
        (
            &truncated,
            format!("part {header} is not well-formed XML: "),
        ),
        (&missing, format!("missing part {header}")),
    ] {
        let warned = |output: &Output| {
            assert_eq!(output.status.code(), Some(0), "{reason}");
            let stderr = String::from_utf8(output.stderr.clone()).unwrap();
            assert_eq!(stderr.lines().count(), 1, "{stderr}");
            assert!(
                stderr.starts_with("Warning: other stories left out: ") && stderr.contains(&reason),
                "{stderr}"
            );
            String::from_utf8(output.stdout.clone()).unwrap()
        };

        assert_eq!(warned(&cli(&["text", path_text(input)])), "Body text\n");

        let value: Value =
            serde_json::from_str(&warned(&cli(&["text", path_text(input), "--json"]))).unwrap();
        assert_eq!(value["scope"], "main");
        assert_eq!(value["stories"], json!([]));
        assert_eq!(value["paragraphs"][0]["text"], "Body text");

        for format in ["md", "html"] {
            let output_path = input.with_extension(format);
            warned(&cli(&[
                "convert",
                path_text(input),
                "--to",
                format,
                "-o",
                path_text(&output_path),
            ]));
            let converted = fs::read_to_string(&output_path).unwrap();
            assert!(converted.contains("Body text"), "{converted}");
            assert!(!converted.contains("Head"), "{converted}");
        }
    }
}

#[test]
fn convert_writes_valid_formats_and_uses_the_shared_default_output() {
    let temp = TempWorkspace::new("convert");
    let input = temp.path.join("source.docx");
    write_document(&input, &["Converted content"]);

    let markdown = input.with_extension("md");
    let output = cli(&["convert", path_text(&input), "--to", "md"]);
    assert_success(&output, "convert markdown");
    assert_eq!(
        String::from_utf8(output.stdout).unwrap(),
        format!("Written to {}\n", markdown.display())
    );
    assert_eq!(
        fs::read_to_string(&markdown).unwrap(),
        "Converted content\n\n"
    );

    let html = temp.path.join("converted.html");
    let output = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "html",
        "--output",
        path_text(&html),
    ]);
    assert_success(&output, "convert HTML");
    assert_eq!(
        String::from_utf8(output.stdout).unwrap(),
        format!("Written to {}\n", html.display())
    );
    let html_text = fs::read_to_string(html).unwrap();
    assert!(html_text.starts_with("<!DOCTYPE html>\n<html>"));
    assert!(html_text.contains("<p>Converted content</p>"));

    let pdf = temp.path.join("converted.pdf");
    let output = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "pdf",
        "--output",
        path_text(&pdf),
    ]);
    assert_eq!(
        assert_success_with_font_diagnostics(&output, "convert PDF"),
        "Font 'Calibri' substituted: selected 'Carlito' from the bundled tier\n"
    );
    assert_eq!(
        String::from_utf8(output.stdout).unwrap(),
        format!("Written to {}\n", pdf.display())
    );
    let pdf_bytes = fs::read(pdf).unwrap();
    assert!(pdf_bytes.starts_with(b"%PDF-"));
    assert!(pdf_bytes.ends_with(b"%%EOF"));

    let png = temp.path.join("converted.png");
    let output = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "png",
        "--dpi",
        "24",
        "--output",
        path_text(&png),
    ]);
    assert_eq!(
        assert_success_with_font_diagnostics(&output, "convert PNG"),
        "Font 'Calibri' substituted: selected 'Carlito' from the bundled tier\n"
    );
    assert_eq!(
        String::from_utf8(output.stdout).unwrap(),
        format!("Written to {}\n", png.display())
    );
    let dimensions = png_dimensions(&fs::read(png).unwrap());
    assert!(dimensions.0 > 0 && dimensions.1 > 0);
}

#[test]
fn convert_replaces_an_existing_output_only_with_force_and_never_its_input() {
    let temp = TempWorkspace::new("convert-output-policy");
    let input = temp.path.join("source.docx");
    write_document(&input, &["Output policy"]);
    let source = path_text(&input);
    let spelled = temp.path.join("pages/../source.docx");
    fs::create_dir(temp.path.join("pages")).unwrap();

    let default_pdf = temp.path.join("source.pdf");
    assert_existing_output_needs_force(&["convert", source, "--to", "pdf"], &default_pdf);
    for to in ["pdf", "md", "html", "png", "tiff"] {
        let output = temp.path.join(format!("converted.{to}"));
        assert_existing_output_needs_force(
            &[
                "convert",
                source,
                "--to",
                to,
                "--dpi",
                "24",
                "-o",
                path_text(&output),
            ],
            &output,
        );
        for spelling in [source, path_text(&spelled)] {
            assert_input_is_never_replaced(
                &["convert", source, "--to", to, "--dpi", "24", "-o", spelling],
                &input,
                spelling,
            );
        }
    }
    #[cfg(unix)]
    {
        let refused = cli(&[
            "convert",
            source,
            "--to",
            "md",
            "-o",
            "/dev/null",
            "--force",
        ]);
        assert_eq!(refused.status.code(), Some(1));
        assert_eq!(
            String::from_utf8_lossy(&refused.stderr),
            "Error: output is not a regular file: /dev/null\n"
        );
    }
}

#[test]
fn render_replaces_existing_pages_only_with_force_and_never_its_input() {
    let temp = TempWorkspace::new("render-output-policy");
    let input = temp.path.join("source.docx");
    let pages = temp.path.join("pages");
    write_document(&input, &["Output policy"]);
    fs::create_dir(&pages).unwrap();
    let render = [
        "render",
        path_text(&input),
        "-o",
        path_text(&pages),
        "--dpi",
        "24",
    ];

    assert_existing_output_needs_force(&render, &pages.join("source_page1.png"));
    assert_existing_output_needs_force(
        &[render.as_slice(), &["--format", "tiff"]].concat(),
        &pages.join("source.tiff"),
    );

    // A document named like its own TIFF output, rendered into its folder.
    let named = temp.path.join("named.tiff");
    fs::copy(&input, &named).unwrap();
    assert_input_is_never_replaced(
        &[
            "render",
            path_text(&named),
            "-o",
            path_text(&temp.path),
            "--format",
            "tiff",
            "--dpi",
            "24",
        ],
        &named,
        path_text(&named),
    );
}

#[test]
fn diff_reports_changed_paragraphs_without_using_exit_status_as_a_verdict() {
    let temp = TempWorkspace::new("diff");
    let before = temp.path.join("before.docx");
    let after = temp.path.join("after.docx");
    write_document(&before, &["Same", "Old text"]);
    write_document(&after, &["Same", "New text"]);

    let output = cli(&["diff", path_text(&before), path_text(&after)]);
    assert_success(&output, "diff");
    // One replaced paragraph is one changed paragraph, not two.
    assert_eq!(
        String::from_utf8(output.stdout).unwrap(),
        format!(
            "--- {} (2 paragraphs, 0 tables)\n+++ {} (2 paragraphs, 0 tables)\n\n- [2] Old text\n+ [2] New text\n\n1 paragraph(s) changed, 0 added, 0 removed.\n",
            before.display(),
            after.display()
        )
    );
}

/// Runs `rdocx diff` on two files and returns its standard output after the
/// two header lines and the blank line that follows them.
fn diff_body(before: &Path, after: &Path) -> String {
    let output = cli(&["diff", path_text(before), path_text(after)]);
    assert_success(&output, "diff");
    let stdout = String::from_utf8(output.stdout).unwrap();
    stdout.splitn(4, '\n').nth(3).unwrap().to_owned()
}

#[test]
fn diff_counts_added_and_removed_paragraphs_and_reports_identical_files() {
    let temp = TempWorkspace::new("diff-added-removed");
    let before = temp.path.join("before.docx");
    let after = temp.path.join("after.docx");
    let copy = temp.path.join("copy.docx");
    write_document(&before, &["Same", "Gone", "Kept"]);
    write_document(&after, &["Same", "Kept", "New"]);
    write_document(&copy, &["Same", "Gone", "Kept"]);

    assert_eq!(
        diff_body(&before, &after),
        "- [2] Gone\n+ [3] New\n\n0 paragraph(s) changed, 1 added, 1 removed.\n"
    );
    assert_eq!(
        diff_body(&before, &copy),
        "(no differences in paragraph text)\n"
    );
}

/// Two edits far apart in a long story, as in a document with a changed
/// first and last paragraph, stay cheap and are both reported.
#[test]
fn diff_reports_two_far_apart_edits_in_a_long_story() {
    let temp = TempWorkspace::new("diff-long");
    let before = temp.path.join("before.docx");
    let after = temp.path.join("after.docx");
    let paragraphs = (0..5_001)
        .map(|index| format!("Paragraph {index}"))
        .collect::<Vec<_>>();
    let mut edited = paragraphs.clone();
    edited[0] = "First edited".to_owned();
    edited[5_000] = "Last edited".to_owned();
    for (path, texts) in [(&before, &paragraphs), (&after, &edited)] {
        write_document(path, &texts.iter().map(String::as_str).collect::<Vec<_>>());
    }

    assert_eq!(
        diff_body(&before, &after),
        "- [1] Paragraph 0\n+ [1] First edited\n- [5001] Paragraph 5000\n+ [5001] Last edited\n\n2 paragraph(s) changed, 0 added, 0 removed.\n"
    );
}

#[test]
fn diff_locates_changed_table_cells_like_text_json() {
    let temp = TempWorkspace::new("diff-table");
    let before = temp.path.join("before.docx");
    let after = temp.path.join("after.docx");
    for (path, word) in [(&before, "alpha"), (&after, "beta")] {
        let mut document = fixture_document(&["Body"]);
        {
            let mut table = document.add_table(1, 2);
            table.cell(0, 0).unwrap().set_text("Row label");
            table
                .cell(0, 1)
                .unwrap()
                .set_text(&format!("The cell says {word}."));
            let mut outer = table.cell(0, 0).unwrap();
            let mut nested = outer.add_table(1, 1);
            nested
                .cell(0, 0)
                .unwrap()
                .set_text(&format!("Nested {word}"));
        }
        document.save(path).unwrap();
    }

    let json = cli(&["text", path_text(&before), "--json"]);
    assert_success(&json, "text --json");
    let json: Value = serde_json::from_slice(&json.stdout).unwrap();
    let nested_path = json["paragraphs"]
        .as_array()
        .unwrap()
        .iter()
        .find(|paragraph| paragraph["text"] == "Nested alpha")
        .map(|paragraph| paragraph["path"].clone())
        .unwrap();
    assert_eq!(
        nested_path,
        json!([
            {"kind": "row", "index": 0},
            {"kind": "cell", "index": 0},
            {"kind": "table", "index": 1},
            {"kind": "row", "index": 0},
            {"kind": "cell", "index": 0},
            {"kind": "paragraph", "index": 0},
        ])
    );
    assert_eq!(
        diff_body(&before, &after),
        "- [table 1, row 1, cell 1, table 2, row 1, cell 1, paragraph 1] Nested alpha\n\
         + [table 1, row 1, cell 1, table 2, row 1, cell 1, paragraph 1] Nested beta\n\
         - [table 1, row 1, cell 2, paragraph 1] The cell says alpha.\n\
         + [table 1, row 1, cell 2, paragraph 1] The cell says beta.\n\
         \n2 paragraph(s) changed, 0 added, 0 removed.\n"
    );
}

#[test]
fn diff_compares_headers_footers_notes_and_comments() {
    let temp = TempWorkspace::new("diff-stories");
    let before = temp.path.join("before.docx");
    let after = temp.path.join("after.docx");
    for (path, word) in [(&before, "alpha"), (&after, "beta")] {
        let mut document = fixture_document(&["Body text."]);
        document.set_header(&format!("Header {word}"));
        document.set_footer("Footer unchanged");
        document.add_footnote(&format!("Footnote {word}"));
        document
            .add_comment(
                rdocx::RunRange {
                    start: rdocx::RunPosition {
                        body_index: 0,
                        run_index: 0,
                    },
                    end: rdocx::RunPosition {
                        body_index: 0,
                        run_index: 1,
                    },
                },
                "Reviewer",
                None,
                &format!("Comment {word}"),
            )
            .unwrap();
        document.save(path).unwrap();
    }

    assert_eq!(
        diff_body(&before, &after),
        "- [header default, section 1, paragraph 1] Header alpha\n\
         + [header default, section 1, paragraph 1] Header beta\n\
         - [footnote 1, paragraph 1]  Footnote alpha\n\
         + [footnote 1, paragraph 1]  Footnote beta\n\
         - [comment 1, paragraph 1] Comment alpha\n\
         + [comment 1, paragraph 1] Comment beta\n\
         \n3 paragraph(s) changed, 0 added, 0 removed.\n"
    );

    let output = cli(&["diff", path_text(&before), path_text(&after), "--json"]);
    assert_success(&output, "diff --json");
    let record: Value = serde_json::from_slice(&output.stdout).unwrap();
    assert_eq!(record["schema"], 1);
    assert_eq!(record["scope"], "all-supported-stories");
    assert_eq!(
        (&record["changed"], &record["added"], &record["removed"]),
        (&json!(3), &json!(0), &json!(0))
    );
    assert_eq!(record["not_compared"], json!([]));
    assert_eq!(
        record["differences"][0],
        json!({
            "change": "changed",
            "story": "header",
            "location_a": "header default, section 1, paragraph 1",
            "text_a": "Header alpha",
            "location_b": "header default, section 1, paragraph 1",
            "text_b": "Header beta",
        })
    );
}

/// A text box is read once, not again from its `mc:Fallback` copy, and the
/// text of an inline content control is read once, with its paragraph.
#[test]
fn diff_compares_text_boxes_and_content_controls_once() {
    let temp = TempWorkspace::new("diff-text-box");
    let before = temp.path.join("before.docx");
    let after = temp.path.join("after.docx");
    let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    for (path, text) in [(&before, "alpha"), (&after, "beta")] {
        let mut document = fixture_document(&["seed"]);
        document.set_header("seed");
        document.save(path).unwrap();
        let header = header_part_name(path);
        let copy = format!(
            r#"<w:txbxContent><w:p><w:r><w:t>Box {text}</w:t></w:r></w:p></w:txbxContent>"#
        );
        let text_box = format!(
            r#"<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><a:graphic><a:graphicData><wps:wsp><wps:txbx>{copy}</wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox>{copy}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>"#
        );
        let mut package =
            OpcPackage::from_reader(std::io::Cursor::new(fs::read(path).unwrap())).unwrap();
        // Keep the section properties, which reference the header.
        let original = package_part_text(path, "/word/document.xml");
        let section = &original[original.find("<w:sectPr").unwrap()
            ..original.find("</w:sectPr>").unwrap() + "</w:sectPr>".len()];
        let document_xml = format!(
            r#"<w:document xmlns:w="{word}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"><w:body><w:p><w:r><w:t>Anchor</w:t></w:r>{text_box}</w:p>{section}</w:body></w:document>"#
        );
        package.set_part("/word/document.xml", document_xml.into_bytes());
        package.set_part(
            &header,
            format!(
                r#"<w:hdr xmlns:w="{word}"><w:sdt><w:sdtContent><w:p><w:r><w:t>Block {text}</w:t></w:r></w:p></w:sdtContent></w:sdt><w:p><w:r><w:t xml:space="preserve">Inline </w:t></w:r><w:sdt><w:sdtContent><w:r><w:t>{text}</w:t></w:r></w:sdtContent></w:sdt></w:p></w:hdr>"#
            )
            .into_bytes(),
        );
        package
            .write_to(&mut fs::File::create(path).unwrap())
            .unwrap();
    }

    assert_eq!(
        diff_body(&before, &after),
        "- [text box 1, paragraph 1] Box alpha\n\
         + [text box 1, paragraph 1] Box beta\n\
         - [header default, section 1, content control 1] Block alpha\n\
         + [header default, section 1, content control 1] Block beta\n\
         - [header default, section 1, paragraph 1] Inline alpha\n\
         + [header default, section 1, paragraph 1] Inline beta\n\
         \n3 paragraph(s) changed, 0 added, 0 removed.\n"
    );
}

#[test]
fn diff_exit_code_reports_a_difference_and_an_error_apart() {
    let temp = TempWorkspace::new("diff-exit-code");
    let before = temp.path.join("before.docx");
    let after = temp.path.join("after.docx");
    write_document(&before, &["Same", "Old text"]);
    write_document(&after, &["Same", "New text"]);
    let missing = temp.path.join("missing.docx");

    let differ = cli(&["diff", "--exit-code", path_text(&before), path_text(&after)]);
    assert_eq!(differ.status.code(), Some(1));
    assert!(String::from_utf8_lossy(&differ.stdout).contains("+ [2] New text"));
    assert!(differ.stderr.is_empty());

    let same = cli(&[
        "diff",
        "--exit-code",
        path_text(&before),
        path_text(&before),
    ]);
    assert_success(&same, "diff --exit-code");

    let json = cli(&[
        "diff",
        "--exit-code",
        "--json",
        path_text(&before),
        path_text(&after),
    ]);
    assert_eq!(json.status.code(), Some(1));
    let record: Value = serde_json::from_slice(&json.stdout).unwrap();
    assert_eq!(record["changed"], 1);

    let error = cli(&[
        "diff",
        "--exit-code",
        path_text(&before),
        path_text(&missing),
    ]);
    assert_eq!(error.status.code(), Some(2));
    assert!(error.stdout.is_empty());
    let error = cli(&["diff", path_text(&before), path_text(&missing)]);
    assert_eq!(error.status.code(), Some(1));
}

#[test]
fn diff_issue_227_locates_changed_body_cell_once() {
    let temp = TempWorkspace::new("diff-issue-227");
    let before = temp.path.join("before.docx");
    let after = temp.path.join("after.docx");
    for (path, text) in [(&before, "Old cell"), (&after, "New cell")] {
        let mut document = fixture_document(&["Body unchanged"]);
        document.add_table(1, 1).cell(0, 0).unwrap().set_text(text);
        document.save(path).unwrap();
    }
    let output = cli(&["diff", path_text(&before), path_text(&after)]);
    assert_success(&output, "diff");
    let stdout = String::from_utf8(output.stdout).unwrap();
    assert!(stdout.contains("[table 1, row 1, cell 1, paragraph 1] Old cell"));
    assert!(stdout.contains("[table 1, row 1, cell 1, paragraph 1] New cell"));
    assert!(stdout.contains("1 paragraph(s) changed, 0 added, 0 removed."));
}

#[test]
fn diff_reports_both_unreadable_stories_as_incomplete() {
    let temp = TempWorkspace::new("diff-unreadable-stories");
    let valid = temp.path.join("valid.docx");
    let mut document = fixture_document(&["Body unchanged"]);
    document.set_header("Header text");
    document.save(&valid).unwrap();
    let header = header_part_name(&valid);
    let mut package = OpcPackage::open(&valid).unwrap();
    let xml = package.get_part(&header).unwrap().to_vec();
    package.set_part(&header, xml[..xml.len() / 2].to_vec());
    let before = temp.path.join("before.docx");
    let after = temp.path.join("after.docx");
    package.save(&before).unwrap();
    package.save(&after).unwrap();

    let output = cli(&[
        "diff",
        "--exit-code",
        "--json",
        path_text(&before),
        path_text(&after),
    ]);
    assert_eq!(output.status.code(), Some(2));
    let record: Value = serde_json::from_slice(&output.stdout).unwrap();
    assert_eq!(record["differences"], json!([]));
    let not_compared = record["not_compared"].as_array().unwrap();
    assert_eq!(not_compared.len(), 2);
    assert!(
        not_compared[0]
            .as_str()
            .unwrap()
            .contains(&before.display().to_string())
    );
    assert!(
        not_compared[1]
            .as_str()
            .unwrap()
            .contains(&after.display().to_string())
    );
    assert!(
        not_compared
            .iter()
            .all(|entry| entry.as_str().unwrap().contains("story XML scan failed"))
    );
    assert!(output.stderr.is_empty());

    let text = cli(&["diff", path_text(&before), path_text(&after)]);
    let stdout = String::from_utf8(text.stdout).unwrap();
    assert_eq!(stdout.matches("(not compared:").count(), 2);
    assert!(!stdout.contains("(no differences in paragraph text)"));
}

#[test]
fn replace_writes_a_reopenable_document_and_reports_the_exact_count() {
    let temp = TempWorkspace::new("replace");
    let input = temp.path.join("template.docx");
    let replaced = temp.path.join("replaced.docx");
    write_document(&input, &["Hello {{name}}, {{name}} again"]);

    let output = cli(&[
        "replace",
        path_text(&input),
        "--placeholder",
        "{{name}}",
        "--value",
        "Reader",
        "--output",
        path_text(&replaced),
    ]);
    assert_success(&output, "replace");
    assert_eq!(
        String::from_utf8(output.stdout).unwrap(),
        format!(
            "Replaced 2 occurrence(s) of \"{{{{name}}}}\" -> \"Reader\"\nWritten to {}\n",
            replaced.display()
        )
    );

    let reopened = Document::open(&replaced).unwrap();
    assert_eq!(
        reopened.paragraph(0).unwrap().text(),
        "Hello Reader, Reader again"
    );
    assert_eq!(
        Document::open(input).unwrap().paragraph(0).unwrap().text(),
        "Hello {{name}}, {{name}} again"
    );
}

#[test]
fn replace_output_extension_selects_the_package_class() {
    let temp = TempWorkspace::new("replace-class");
    let input = temp.path.join("template.dotx");
    let replaced = temp.path.join("report.docx");
    write_document(&input, &["Hello {{name}}"]);
    assert_eq!(
        Document::open(&input).unwrap().package_class().unwrap(),
        WordPackageClass::Template
    );

    let output = cli(&[
        "replace",
        path_text(&input),
        "--placeholder",
        "{{name}}",
        "--value",
        "Reader",
        "--output",
        path_text(&replaced),
    ]);
    assert_success(&output, "replace");
    assert_eq!(
        Document::open(&replaced).unwrap().package_class().unwrap(),
        WordPackageClass::Document
    );
}

#[test]
fn replace_refuses_a_macro_free_output_for_a_vba_input() {
    let temp = TempWorkspace::new("replace-vba");
    let input = temp.path.join("macros.docm");
    let replaced = temp.path.join("report.docx");
    let mut package = OpcPackage::from_reader(std::io::Cursor::new(
        fixture_document(&["Hello {{name}}"]).to_bytes().unwrap(),
    ))
    .unwrap();
    package
        .get_or_create_part_rels("/word/document.xml")
        .add(rel_types::VBA_PROJECT, "vbaProject.bin");
    package.set_part("/word/vbaProject.bin", b"vba-project".to_vec());
    package.content_types.add_override(
        "/word/vbaProject.bin",
        "application/vnd.ms-office.vbaProject",
    );
    package.content_types.add_override(
        "/word/document.xml",
        "application/vnd.ms-word.document.macroEnabled.main+xml",
    );
    package.save(&input).unwrap();

    let output = cli(&[
        "replace",
        path_text(&input),
        "--placeholder",
        "{{name}}",
        "--value",
        "Reader",
        "--output",
        path_text(&replaced),
    ]);
    assert_eq!(output.status.code(), Some(1));
    assert!(String::from_utf8_lossy(&output.stderr).contains("VBA project"));
    let entries: Vec<_> = fs::read_dir(&temp.path)
        .unwrap()
        .map(|entry| entry.unwrap().file_name())
        .collect();
    assert_eq!(entries, [input.file_name().unwrap()]);
}

#[test]
fn cli_replace_reports_namespace_preflight_errors_without_panicking() {
    let temp = TempWorkspace::new("replace-namespace-error");
    let input = temp.path.join("used-default.docx");
    let output_path = temp.path.join("must-not-exist.docx");
    write_document(&input, &["before"]);

    let mut package =
        OpcPackage::from_reader(std::io::Cursor::new(fs::read(&input).unwrap())).unwrap();
    let xml = std::str::from_utf8(package.get_part("/word/document.xml").unwrap())
        .unwrap()
        .replacen("<w:document", r#"<w:document xmlns="urn:used-default""#, 1)
        .replacen("<w:body>", "<w:body><producer/>", 1);
    package.set_part("/word/document.xml", xml.into_bytes());
    let mut file = fs::File::create(&input).unwrap();
    package.write_to(&mut file).unwrap();

    let output = cli(&[
        "replace",
        path_text(&input),
        "--placeholder",
        "before",
        "--value",
        "after",
        "--output",
        path_text(&output_path),
    ]);
    assert_eq!(output.status.code(), Some(1));
    assert!(output.stdout.is_empty());
    let stderr = String::from_utf8(output.stderr).unwrap();
    assert!(stderr.contains("shadowed `default` namespace"), "{stderr}");
    assert!(!stderr.contains("panicked"), "{stderr}");
    assert!(!output_path.exists());
}

/// Word writes a text box twice, as DrawingML in `mc:Choice` and as VML in
/// `mc:Fallback`. `rdocx replace --expect 1` failed on it with `found 2`.
#[test]
fn replace_with_expect_counts_a_word_text_box_once() {
    let temp = TempWorkspace::new("replace-word-text-box");
    let input = temp.path.join("text-box.docx");
    let replaced = temp.path.join("replaced.docx");
    write_document(&input, &["seed"]);

    let copy = r#"<w:txbxContent><w:p><w:r><w:t>Box NEEDLE</w:t></w:r></w:p></w:txbxContent>"#;
    let text_box = format!(
        r#"<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wp:anchor><a:graphic><a:graphicData><wps:wsp><wps:txbx>{copy}</wps:txbx></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></mc:Choice><mc:Fallback><w:pict><v:shape><v:textbox>{copy}</v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent></w:r>"#
    );
    let mut package =
        OpcPackage::from_reader(std::io::Cursor::new(fs::read(&input).unwrap())).unwrap();
    package.set_part(
        "/word/document.xml",
        format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"><w:body><w:p><w:r><w:t>Anchor paragraph</w:t></w:r>{text_box}</w:p></w:body></w:document>"#
        )
        .into_bytes(),
    );
    package
        .write_to(&mut fs::File::create(&input).unwrap())
        .unwrap();

    let output = cli(&[
        "replace",
        path_text(&input),
        "--placeholder",
        "NEEDLE",
        "--value",
        "X",
        "--expect",
        "1",
        "--output",
        path_text(&replaced),
    ]);
    assert_success(&output, "replace");

    let package = OpcPackage::open(&replaced).unwrap();
    let saved =
        String::from_utf8(package.get_part("/word/document.xml").unwrap().to_vec()).unwrap();
    assert!(!saved.contains("NEEDLE"), "{saved}");
    assert_eq!(saved.matches(">Box X<").count(), 2, "{saved}");
}

/// `rdocx replace --expect 1` found none of the text that Google Docs and
/// Word keep in content controls: a run wrapped inside its paragraph, a
/// paragraph wrapped at body level, a control in a table cell, nested
/// controls, a control in a text box, and the table and controls of a
/// header or footer.
#[test]
fn replace_with_expect_counts_the_text_of_content_controls_everywhere() {
    let temp = TempWorkspace::new("replace-content-controls");
    let input = temp.path.join("controls.docx");
    write_document(&input, &["seed"]);

    let control = |tag: &str, content: &str| {
        format!(
            r#"<w:sdt><w:sdtPr><w:tag w:val="{tag}"/></w:sdtPr><w:sdtContent>{content}</w:sdtContent></w:sdt>"#
        )
    };
    let run = |text: &str| format!("<w:r><w:t>{text}</w:t></w:r>");
    let paragraph = |content: &str| format!("<w:p>{content}</w:p>");
    let table = |cell: &str| {
        format!(
            r#"<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>{cell}</w:tc></w:tr></w:tbl>"#
        )
    };
    let text_box = format!(
        r#"<w:r><w:pict><v:shape style="width:216pt;height:72pt"><v:textbox><w:txbxContent>{}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>"#,
        control("box", &paragraph(&run("{{box}}")))
    );
    let body = [
        paragraph(&[run("Body "), control("goog_rdk_0", &run("{{inline}}"))].concat()),
        control("goog_rdk_1", &paragraph(&run("{{block}}"))),
        table(&control("cell", &paragraph(&run("{{cell}}")))),
        control("outer", &paragraph(&control("inner", &run("{{nested}}")))),
        paragraph(&[run("Host"), text_box].concat()),
    ]
    .concat();
    let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let header = format!(
        r#"<w:hdr xmlns:w="{word}">{}{}</w:hdr>"#,
        table(&paragraph(&run("{{header_table}}"))),
        control("header", &paragraph(&run("{{header_control}}")))
    );
    let footer = format!(
        r#"<w:ftr xmlns:w="{word}">{}{}</w:ftr>"#,
        control("page", &paragraph(&run("{{footer_control}}"))),
        paragraph(&run("Confidential"))
    );

    let mut package =
        OpcPackage::from_reader(std::io::Cursor::new(fs::read(&input).unwrap())).unwrap();
    let mut references = String::new();
    for (kind, xml, rel_type) in [
        ("header", header, rel_types::HEADER),
        ("footer", footer, rel_types::FOOTER),
    ] {
        let part = format!("/word/{kind}1.xml");
        package.set_part(&part, xml.into_bytes());
        package.content_types.add_override(
            &part,
            &format!("application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}+xml"),
        );
        let id = package
            .get_or_create_part_rels("/word/document.xml")
            .add(rel_type, &format!("{kind}1.xml"));
        references.push_str(&format!(
            r#"<w:{kind}Reference w:type="default" r:id="{id}"/>"#
        ));
    }
    package.set_part(
        "/word/document.xml",
        format!(
            r#"<w:document xmlns:w="{word}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml"><w:body>{body}<w:sectPr>{references}</w:sectPr></w:body></w:document>"#
        )
        .into_bytes(),
    );
    package
        .write_to(&mut fs::File::create(&input).unwrap())
        .unwrap();

    for name in [
        "inline",
        "block",
        "cell",
        "nested",
        "box",
        "header_table",
        "header_control",
        "footer_control",
    ] {
        let tag = format!("{{{{{name}}}}}");
        let replaced = temp.path.join(format!("{name}.docx"));
        let output = cli(&[
            "replace",
            path_text(&input),
            "--placeholder",
            &tag,
            "--value",
            "done",
            "--expect",
            "1",
            "--output",
            path_text(&replaced),
        ]);
        assert_success(&output, name);

        let package = OpcPackage::open(&replaced).unwrap();
        let saved = ["document", "header1", "footer1"]
            .map(|part| {
                let xml = package.get_part(&format!("/word/{part}.xml")).unwrap();
                String::from_utf8(xml.to_vec()).unwrap()
            })
            .concat();
        assert!(!saved.contains(&tag), "{name}: {saved}");
        assert_eq!(saved.matches(">done<").count(), 1, "{name}: {saved}");
    }
}

/// `rdocx replace --expect` counts what a reader sees in a footnote, an
/// endnote and a tracked insertion, and neither the separators of the notes
/// parts nor deleted text.
#[test]
fn replace_with_expect_counts_notes_and_tracked_insertions() {
    let temp = TempWorkspace::new("replace-notes");
    let input = temp.path.join("notes.docx");
    let replaced = temp.path.join("replaced.docx");
    write_document(&input, &["seed"]);

    let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let notes = |kind: &str| {
        format!(
            r#"<w:{kind}s xmlns:w="{word}"><w:{kind} w:type="separator" w:id="-1"><w:p><w:r><w:t>NEEDLE</w:t></w:r></w:p></w:{kind}><w:{kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:{kind}><w:{kind} w:id="1"><w:p><w:r><w:{kind}Ref/></w:r><w:r><w:t xml:space="preserve"> Note NEEDLE.</w:t></w:r></w:p></w:{kind}></w:{kind}s>"#
        )
    };
    let mut package =
        OpcPackage::from_reader(std::io::Cursor::new(fs::read(&input).unwrap())).unwrap();
    for (kind, rel_type) in [
        ("footnote", rel_types::FOOTNOTES),
        ("endnote", rel_types::ENDNOTES),
    ] {
        let part = format!("/word/{kind}s.xml");
        package.set_part(&part, notes(kind).into_bytes());
        package.content_types.add_override(
            &part,
            &format!("application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}s+xml"),
        );
        package
            .get_or_create_part_rels("/word/document.xml")
            .add(rel_type, &format!("{kind}s.xml"));
    }
    package.set_part(
        "/word/document.xml",
        format!(
            r#"<w:document xmlns:w="{word}"><w:body><w:p><w:r><w:t xml:space="preserve">Tracked: </w:t></w:r><w:ins w:id="901" w:author="Editor" w:date="2026-01-01T00:00:00Z"><w:r><w:t>ins NEEDLE</w:t></w:r></w:ins><w:del w:id="902" w:author="Editor" w:date="2026-01-01T00:00:00Z"><w:r><w:delText xml:space="preserve">del NEEDLE</w:delText></w:r></w:del><w:r><w:footnoteReference w:id="1"/></w:r><w:r><w:endnoteReference w:id="1"/></w:r></w:p><w:sectPr/></w:body></w:document>"#
        )
        .into_bytes(),
    );
    package
        .write_to(&mut fs::File::create(&input).unwrap())
        .unwrap();

    let replace = |expect: &str| {
        cli(&[
            "replace",
            path_text(&input),
            "--placeholder",
            "NEEDLE",
            "--value",
            "X",
            "--expect",
            expect,
            "--output",
            path_text(&replaced),
        ])
    };
    let output = replace("4");
    assert!(!output.status.success());
    assert!(
        String::from_utf8_lossy(&output.stderr).contains("found 3"),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );

    let output = replace("3");
    assert_success(&output, "replace --expect 3");
    let package = OpcPackage::open(&replaced).unwrap();
    let part = |name: &str| String::from_utf8(package.get_part(name).unwrap().to_vec()).unwrap();
    let body = part("/word/document.xml");
    assert!(body.contains(">ins X</w:t></w:r></w:ins>"), "{body}");
    assert!(body.contains(">del NEEDLE</w:delText>"), "{body}");
    for kind in ["footnote", "endnote"] {
        let xml = part(&format!("/word/{kind}s.xml"));
        assert_eq!(xml, notes(kind).replace("Note NEEDLE", "Note X"), "{kind}");
    }
}

/// `rdocx text --json` shows the text inside a simple field, a smart tag and
/// an inline custom XML element, and `rdocx replace --expect` counts it.
#[test]
fn text_and_replace_read_simple_fields_smart_tags_and_custom_xml() {
    let temp = TempWorkspace::new("wrapped-text");
    let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    for (name, start, end) in [
        (
            "field",
            r#"<w:fldSimple w:instr=" DOCPROPERTY Title ">"#,
            "</w:fldSimple>",
        ),
        (
            "smart-tag",
            r#"<w:smartTag w:element="place">"#,
            "</w:smartTag>",
        ),
        (
            "custom-xml",
            r#"<w:customXml w:element="item">"#,
            "</w:customXml>",
        ),
    ] {
        let input = temp.path.join(format!("{name}.docx"));
        let replaced = temp.path.join(format!("{name}-replaced.docx"));
        write_document(&input, &["seed"]);
        let mut package =
            OpcPackage::from_reader(std::io::Cursor::new(fs::read(&input).unwrap())).unwrap();
        package.set_part(
            "/word/document.xml",
            format!(
                r#"<w:document xmlns:w="{word}"><w:body><w:p><w:r><w:t xml:space="preserve">before </w:t></w:r>{start}<w:r><w:t>MID</w:t></w:r>{end}<w:r><w:t xml:space="preserve"> after</w:t></w:r></w:p><w:sectPr/></w:body></w:document>"#
            )
            .into_bytes(),
        );
        package
            .write_to(&mut fs::File::create(&input).unwrap())
            .unwrap();

        let output = cli(&["text", path_text(&input), "--json"]);
        assert_success(&output, "text --json");
        let value: serde_json::Value = serde_json::from_slice(&output.stdout).unwrap();
        assert_eq!(value["paragraphs"][0]["text"], "before MID after", "{name}");

        let output = cli(&[
            "replace",
            path_text(&input),
            "--placeholder",
            "MID",
            "--value",
            "X",
            "--expect",
            "1",
            "--output",
            path_text(&replaced),
        ]);
        assert_success(&output, "replace --expect 1");
        let package = OpcPackage::open(&replaced).unwrap();
        let body =
            String::from_utf8(package.get_part("/word/document.xml").unwrap().to_vec()).unwrap();
        assert!(
            body.contains(&format!("{start}<w:r><w:t>X</w:t></w:r>{end}")),
            "{body}"
        );
    }
}

#[test]
fn picture_paragraphs_do_not_trigger_empty_paragraph_warnings() {
    let temp = TempWorkspace::new("validate-picture-content");
    let input = temp.path.join("three-pictures.docx");
    let mut document = Document::new();
    let png = [
        0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x02, 0x00, 0x00, 0x00, 0x90,
        0x77, 0x53, 0xde, 0x00, 0x00, 0x00, 0x0c, 0x49, 0x44, 0x41, 0x54, 0x08, 0xd7, 0x63, 0xf8,
        0xcf, 0xc0, 0x00, 0x00, 0x00, 0x02, 0x00, 0x01, 0xe2, 0x21, 0xbc, 0x33, 0x00, 0x00, 0x00,
        0x00, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82,
    ];
    for index in 0..3 {
        document.add_picture(
            &png,
            &format!("picture{index}.png"),
            rdocx::Length::inches(1.0),
            rdocx::Length::inches(1.0),
        );
    }
    document.save(&input).unwrap();
    let before = fs::read(&input).unwrap();
    let output = cli(&["validate", path_text(&input)]);
    assert_success(&output, "validate picture paragraphs");
    let report = String::from_utf8(output.stdout).unwrap();
    assert!(!report.contains("empty paragraph"), "{report}");
    assert!(report.contains("Missing document title"), "{report}");
    assert!(report.contains("Missing document author"), "{report}");
    assert_eq!(fs::read(&input).unwrap(), before);

    // An undefined style advisory must warn (exit 0) without reintroducing the picture advisory.
    document
        .paragraph_mut(0)
        .unwrap()
        .set_style("MissingPictureStyle");
    document.save(&input).unwrap();
    let before = fs::read(&input).unwrap();
    let output = cli(&["validate", path_text(&input)]);
    assert_success(&output, "validate picture paragraph with undefined style");
    let report = String::from_utf8(output.stdout).unwrap();
    assert!(report.contains("MissingPictureStyle"), "{report}");
    assert!(report.contains("is not defined"), "{report}");
    assert!(!report.contains("empty paragraph"), "{report}");
    assert_eq!(fs::read(&input).unwrap(), before);
}

#[test]
fn visible_nontext_content_and_empty_controls_keep_distinct_validation_warnings() {
    let temp = TempWorkspace::new("validate-visible-content");
    let cases = [
        ("drawing", "<w:r><w:drawing/></w:r>", false),
        ("pict", "<w:r><w:pict/></w:r>", false),
        ("object", "<w:r><w:object/></w:r>", false),
        (
            "symbol",
            r#"<w:r><w:sym w:font="Symbol" w:char="F041"/></w:r>"#,
            false,
        ),
        ("tab", "<w:r><w:tab/></w:r>", false),
        ("break", "<w:r><w:br/></w:r>", false),
        ("return", "<w:r><w:cr/></w:r>", false),
        (
            "footnote",
            r#"<w:r><w:footnoteReference w:id="1"/></w:r>"#,
            false,
        ),
        (
            "endnote",
            r#"<w:r><w:endnoteReference w:id="1"/></w:r>"#,
            false,
        ),
        (
            "empty-simple-field",
            r#"<w:fldSimple w:instr="DATE"/>"#,
            true,
        ),
        (
            "loose-complex-begin",
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
            true,
        ),
        (
            "math",
            r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#,
            false,
        ),
        (
            "control-drawing",
            "<w:sdt><w:sdtPr/><w:sdtContent><w:r><w:drawing/></w:r></w:sdtContent></w:sdt>",
            false,
        ),
        (
            "alias",
            r#"<q:r xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><q:drawing/></q:r>"#,
            false,
        ),
        (
            "compatibility",
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="w"><w:r><w:drawing/></w:r></mc:Choice><mc:Fallback><w:r><w:pict/></w:r></mc:Fallback></mc:AlternateContent>"#,
            false,
        ),
        (
            "compatibility-empty",
            r#"<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice Requires="w"/><mc:Fallback/></mc:AlternateContent>"#,
            true,
        ),
        (
            "inserted-drawing",
            "<w:ins w:id=\"9\" w:author=\"Fixture\"><w:r><w:drawing/></w:r></w:ins>",
            false,
        ),
        (
            "moved-away-drawing",
            "<w:moveFrom w:id=\"9\" w:author=\"Fixture\"><w:r><w:drawing/></w:r></w:moveFrom>",
            true,
        ),
        (
            "run-property",
            "<w:r><w:rPr><w:drawing/></w:rPr></w:r>",
            true,
        ),
        ("empty", "", true),
        ("whitespace", "<w:r><w:t>  </w:t></w:r>", true),
        (
            "bookmark",
            r#"<w:bookmarkStart w:id="1" w:name="here"/><w:bookmarkEnd w:id="1"/>"#,
            true,
        ),
        ("property", "<w:pPr><w:tabs><w:tab/></w:tabs></w:pPr>", true),
        (
            "rendered-hint",
            "<w:r><w:lastRenderedPageBreak/></w:r>",
            true,
        ),
        (
            "deleted",
            "<w:del w:id=\"9\" w:author=\"Fixture\"><w:r><w:delText>deleted</w:delText><w:drawing/></w:r></w:del>",
            true,
        ),
        (
            "empty-control",
            "<w:sdt><w:sdtPr/><w:sdtContent/></w:sdt>",
            true,
        ),
        (
            "control-property",
            "<w:sdt><w:sdtPr><w:drawing/></w:sdtPr><w:sdtContent/></w:sdt>",
            true,
        ),
        ("foreign", r#"<x:drawing xmlns:x="urn:producer"/>"#, true),
        (
            "foreign-wrapper",
            r#"<x:wrapper xmlns:x="urn:producer"><w:drawing/></x:wrapper>"#,
            true,
        ),
    ];
    for (label, fragment, empty) in cases {
        let input = temp.path.join(format!("{label}.docx"));
        write_document(&input, &["CONTENT"]);
        rewrite_run(&input, "CONTENT", |_| fragment.to_owned());
        if let Some((kind, relationship_type)) = match label {
            "footnote" => Some(("footnote", rel_types::FOOTNOTES)),
            "endnote" => Some(("endnote", rel_types::ENDNOTES)),
            _ => None,
        } {
            let mut package = OpcPackage::open(&input).unwrap();
            let part = format!("/word/{kind}s.xml");
            package.set_part(
                &part,
                format!(
                    r#"<w:{kind}s xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:{kind} w:id="1"><w:p><w:r><w:t>Note</w:t></w:r></w:p></w:{kind}></w:{kind}s>"#,
                )
                .into_bytes(),
            );
            package.content_types.add_override(
                &part,
                &format!(
                    "application/vnd.openxmlformats-officedocument.wordprocessingml.{kind}s+xml"
                ),
            );
            package
                .get_or_create_part_rels("/word/document.xml")
                .add(relationship_type, &format!("{kind}s.xml"));
            package.save(&input).unwrap();
        }
        let before = fs::read(&input).unwrap();
        let output = cli(&["validate", path_text(&input)]);
        assert_success(&output, label);
        let report = String::from_utf8(output.stdout).unwrap();
        assert_eq!(
            report.contains("1 empty paragraph(s) found"),
            empty,
            "{label}: {report}"
        );
        assert_eq!(fs::read(&input).unwrap(), before, "{label}");
    }
}

#[test]
fn validation_qualified_display_content_and_field_controls_preserve_source() {
    let temp = TempWorkspace::new("validate-field-display");
    let cases = [
        (
            "simple-cr",
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:cr/></w:r></w:fldSimple>"#,
            true,
        ),
        (
            "complex-cr",
            r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:cr/><w:fldChar w:fldCharType="end"/></w:r>"#,
            true,
        ),
        (
            "simple-no-break-hyphen",
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:noBreakHyphen/></w:r></w:fldSimple>"#,
            true,
        ),
        (
            "complex-no-break-hyphen",
            r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:noBreakHyphen/><w:fldChar w:fldCharType="end"/></w:r>"#,
            true,
        ),
        (
            "simple-positional-tab",
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:ptab w:alignment="left" w:relativeTo="margin" w:leader="none"/></w:r></w:fldSimple>"#,
            true,
        ),
        (
            "complex-positional-tab",
            r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:ptab w:alignment="left" w:relativeTo="margin" w:leader="none"/><w:fldChar w:fldCharType="end"/></w:r>"#,
            true,
        ),
        (
            "simple-soft-hyphen",
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:softHyphen/></w:r></w:fldSimple>"#,
            false,
        ),
        (
            "complex-soft-hyphen",
            r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:softHyphen/><w:fldChar w:fldCharType="end"/></w:r>"#,
            false,
        ),
        (
            "simple-leaf-deleted-only",
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:delText>gone</w:delText></w:r></w:fldSimple>"#,
            false,
        ),
        (
            "simple-outer-deleted-only",
            r#"<w:fldSimple w:instr="UNKNOWN"><w:fldSimple w:instr="PAGE"><w:r><w:delText>gone</w:delText></w:r></w:fldSimple></w:fldSimple>"#,
            false,
        ),
        (
            "complex-outer-deleted-only",
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>UNKNOWN</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:fldSimple w:instr="PAGE"><w:r><w:delText>gone</w:delText></w:r></w:fldSimple><w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            false,
        ),
        (
            "simple-leaf-deleted-accepted",
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:delText>gone</w:delText></w:r><w:r><w:t>accepted</w:t></w:r></w:fldSimple>"#,
            true,
        ),
        (
            "simple-outer-deleted-accepted",
            r#"<w:fldSimple w:instr="UNKNOWN"><w:fldSimple w:instr="PAGE"><w:r><w:delText>gone</w:delText></w:r><w:r><w:t>accepted</w:t></w:r></w:fldSimple></w:fldSimple>"#,
            true,
        ),
        (
            "complex-outer-deleted-accepted",
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>UNKNOWN</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:fldSimple w:instr="PAGE"><w:r><w:delText>gone</w:delText></w:r><w:r><w:t>accepted</w:t></w:r></w:fldSimple><w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            true,
        ),
        (
            "alias-pict",
            r#"<q:r xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><q:pict/></q:r>"#,
            true,
        ),
        (
            "default-object",
            r#"<r xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><object/></r>"#,
            true,
        ),
        (
            "foreign-pict",
            r#"<w:r><x:pict xmlns:x="urn:producer"/></w:r>"#,
            false,
        ),
        (
            "rebound-object",
            r#"<w:r><w:object xmlns:w="urn:producer"/></w:r>"#,
            false,
        ),
        ("soft-hyphen", "<w:r><w:softHyphen/></w:r>", false),
        (
            "producer-hint",
            "<w:r><w:lastRenderedPageBreak/></w:r>",
            false,
        ),
        (
            "deleted-text",
            "<w:r><w:delText>deleted</w:delText></w:r>",
            false,
        ),
        (
            "deleted-drawing",
            "<w:del w:id=\"9\" w:author=\"Fixture\"><w:r><w:drawing/></w:r></w:del>",
            false,
        ),
        (
            "moved-away",
            "<w:moveFrom w:id=\"9\" w:author=\"Fixture\"><w:r><w:drawing/></w:r></w:moveFrom>",
            false,
        ),
        (
            "inserted-drawing",
            "<w:ins w:id=\"9\" w:author=\"Fixture\"><w:r><w:drawing/></w:r></w:ins>",
            true,
        ),
        (
            "equation",
            r#"<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x</m:t></m:r></m:oMath>"#,
            true,
        ),
        (
            "loose-begin",
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r>"#,
            false,
        ),
        (
            "loose-separate",
            r#"<w:r><w:fldChar w:fldCharType="separate"/></w:r>"#,
            false,
        ),
        (
            "loose-end",
            r#"<w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            false,
        ),
        (
            "instruction",
            "<w:r><w:instrText>PAGE</w:instrText></w:r>",
            false,
        ),
        (
            "deleted-instruction",
            "<w:r><w:delInstrText>PAGE</w:delInstrText></w:r>",
            false,
        ),
        ("simple-empty", r#"<w:fldSimple w:instr="PAGE"/>"#, false),
        (
            "simple-text",
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:t>4</w:t></w:r></w:fldSimple>"#,
            true,
        ),
        (
            "simple-whitespace",
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:t xml:space="preserve"> </w:t></w:r></w:fldSimple>"#,
            false,
        ),
        (
            "simple-tab",
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:tab/></w:r></w:fldSimple>"#,
            true,
        ),
        (
            "complex-text",
            r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:t>4</w:t><w:fldChar w:fldCharType="end"/></w:r>"#,
            true,
        ),
        (
            "complex-break",
            r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:br/><w:fldChar w:fldCharType="end"/></w:r>"#,
            true,
        ),
        (
            "complex-whitespace",
            r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:t xml:space="preserve"> </w:t><w:fldChar w:fldCharType="end"/></w:r>"#,
            false,
        ),
        (
            "incomplete-complex",
            r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText></w:r>"#,
            false,
        ),
        (
            "simple-symbol",
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:sym w:font="Symbol" w:char="F041"/></w:r></w:fldSimple>"#,
            true,
        ),
        (
            "simple-drawing",
            r#"<w:fldSimple w:instr="PAGE"><w:r><w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Actual"/><a:graphic><a:graphicData uri="urn:producer"/></a:graphic></wp:inline></w:drawing></w:r></w:fldSimple>"#,
            true,
        ),
        (
            "complex-symbol",
            r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:sym w:font="Symbol" w:char="F041"/><w:fldChar w:fldCharType="end"/></w:r>"#,
            true,
        ),
        (
            "complex-drawing",
            r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:drawing xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><wp:inline><wp:extent cx="914400" cy="914400"/><wp:docPr id="1" name="Actual"/><a:graphic><a:graphicData uri="urn:producer"/></a:graphic></wp:inline></w:drawing><w:fldChar w:fldCharType="end"/></w:r>"#,
            true,
        ),
        (
            "spanning-complex",
            r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>NUMPAGES</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>4</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#,
            true,
        ),
        (
            "nested-complex",
            r#"<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>IF</w:instrText><w:fldChar w:fldCharType="separate"/><w:fldChar w:fldCharType="begin"/><w:instrText>PAGE</w:instrText><w:fldChar w:fldCharType="separate"/><w:t>4</w:t><w:fldChar w:fldCharType="end"/><w:fldChar w:fldCharType="end"/></w:r>"#,
            true,
        ),
        (
            "unmatched-delimiters",
            r#"<w:r><w:fldChar w:fldCharType="separate"/><w:fldChar w:fldCharType="end"/></w:r>"#,
            false,
        ),
        (
            "default-loose-marker",
            r#"<r xmlns="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><fldChar fldCharType="begin"/></r>"#,
            false,
        ),
        (
            "alias-loose-marker",
            r#"<q:r xmlns:q="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><q:fldChar q:fldCharType="begin"/></q:r>"#,
            false,
        ),
        (
            "foreign-marker",
            r#"<w:r><x:fldChar xmlns:x="urn:producer" x:fldCharType="begin"/></w:r>"#,
            false,
        ),
        (
            "inserted-loose-marker",
            r#"<w:ins w:id="9" w:author="Fixture"><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:ins>"#,
            false,
        ),
        (
            "deleted-loose-marker",
            r#"<w:del w:id="9" w:author="Fixture"><w:r><w:fldChar w:fldCharType="begin"/></w:r></w:del>"#,
            false,
        ),
        (
            "duplicate-inline-slot",
            "<w:sdt><w:sdtContent><w:r/></w:sdtContent><w:sdtContent><w:r><w:drawing/></w:r></w:sdtContent></w:sdt>",
            false,
        ),
        (
            "invalid-opaque-control",
            r#"<w:sdt><w:sdtPr><w:id w:val="invalid"/></w:sdtPr><w:sdtContent><w:r><w:drawing/></w:r></w:sdtContent></w:sdt>"#,
            false,
        ),
        (
            "admitted-inline-control",
            "<w:sdt><w:sdtPr/><w:sdtContent><w:r><w:drawing/></w:r></w:sdtContent></w:sdt>",
            true,
        ),
    ];
    let mut failures = Vec::new();
    for (label, fragment, visible) in cases {
        let input = temp.path.join(format!("{label}.docx"));
        let mut document = Document::new();
        document.add_paragraph("CONTENT");
        document.save(&input).unwrap();
        rewrite_run(&input, "CONTENT", |_| fragment.to_owned());
        let before = fs::read(&input).unwrap();
        let output = cli(&["validate", path_text(&input)]);
        assert_success(&output, label);
        let report = String::from_utf8(output.stdout).unwrap();
        assert_eq!(fs::read(&input).unwrap(), before, "{label}");
        assert!(
            report.contains("Missing document title"),
            "{label}: {report}"
        );
        assert!(
            report.contains("Missing document author"),
            "{label}: {report}"
        );
        if report.contains("1 empty paragraph(s) found") == visible {
            failures.push(format!("{label}: visible={visible}, report={report}"));
        }
    }
    assert!(failures.is_empty(), "{}", failures.join("\n"));
}

#[test]
fn fx248_validate_reporter_identified_block_control() {
    let temp = TempWorkspace::new("validate-identified-control");
    let input = temp.path.join("identified.docx");
    write_document(&input, &["Before"]);
    let mut package = OpcPackage::open(&input).unwrap();
    let part = package.main_document_part().unwrap();
    let xml = String::from_utf8(package.get_part(&part).unwrap().to_vec()).unwrap();
    let producer = "http://schemas.microsoft.com/office/word/2010/wordml";
    let xml = xml.replace(
        "<w:document ",
        &format!("<w:document xmlns:producer=\"{producer}\" "),
    );
    let control = concat!(
        "<w:sdt><w:sdtPr><w:id w:val=\"1\"/></w:sdtPr><w:sdtContent>",
        "<w:p producer:paraId=\"388B6825\" producer:textId=\"00AABBCC\">",
        "<w:r><w:t>Inside</w:t></w:r></w:p></w:sdtContent></w:sdt>",
    );
    package.set_part(
        &part,
        xml.replace("<w:sectPr", &format!("{control}<w:sectPr"))
            .into_bytes(),
    );
    package.save(&input).unwrap();
    let before = fs::read(&input).unwrap();
    assert_success(
        &cli(&["validate", path_text(&input)]),
        "validate identified block control",
    );
    assert_eq!(fs::read(&input).unwrap(), before);
    let output = temp.path.join("reopened.docx");
    Document::open(&input).unwrap().save(&output).unwrap();
    assert_success(
        &cli(&["validate", path_text(&output)]),
        "validate saved identified block control",
    );
    let package = OpcPackage::open(&output).unwrap();
    let xml = std::str::from_utf8(package.get_part(&part).unwrap()).unwrap();
    assert!(xml.contains("producer:paraId=\"388B6825\""), "{xml}");
    assert!(xml.contains("producer:textId=\"00AABBCC\""), "{xml}");
}

#[test]
fn validation_preserves_recursive_block_control_and_table_paragraph_scope() {
    let temp = TempWorkspace::new("validate-control-scope");
    let input = temp.path.join("controls.docx");
    write_document(&input, &["Body text"]);
    let mut package = OpcPackage::open(&input).unwrap();
    let part = package.main_document_part().unwrap();
    let xml = String::from_utf8(package.get_part(&part).unwrap().to_vec()).unwrap();
    let controls = concat!(
        "<w:sdt><w:sdtPr/><w:sdtContent>",
        "<w:p><w:r><w:drawing/></w:r></w:p>",
        "<w:sdt><w:sdtPr/><w:sdtContent><w:p/></w:sdtContent></w:sdt>",
        "<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr/><w:p/>",
        "<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr/><w:p/></w:tc></w:tr></w:tbl>",
        "<w:sdt><w:sdtContent><w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr/><w:p><w:r><w:drawing/></w:r></w:p></w:tc></w:tr></w:tbl></w:sdtContent></w:sdt>",
        "</w:tc><w:sdt><w:sdtContent><w:tc><w:tcPr/><w:p/></w:tc></w:sdtContent></w:sdt></w:tr>",
        "<w:sdt><w:sdtContent><w:tr><w:tc><w:tcPr/><w:p><w:r><w:drawing/></w:r></w:p></w:tc></w:tr></w:sdtContent></w:sdt></w:tbl>",
        "</w:sdtContent></w:sdt>",
        "<w:tbl><w:tblPr/><w:tblGrid/><w:tr><w:tc><w:tcPr/><w:p/></w:tc></w:tr></w:tbl>",
    );
    assert_eq!(xml.matches("<w:sectPr").count(), 1);
    package.set_part(
        &part,
        xml.replacen("<w:sectPr", &format!("{controls}<w:sectPr"), 1)
            .into_bytes(),
    );
    package.save(&input).unwrap();
    assert_eq!(Document::open(&input).unwrap().paragraph_count(), 7);
    let before = fs::read(&input).unwrap();
    let output = cli(&["validate", path_text(&input)]);
    assert_success(&output, "validate nested block controls");
    let report = String::from_utf8(output.stdout).unwrap();
    assert!(report.contains("3 empty paragraph(s) found"), "{report}");
    assert!(!report.contains("4 empty paragraph"), "{report}");
    assert_eq!(fs::read(&input).unwrap(), before);
}

#[test]
fn validation_ignores_opaque_content_control_slots() {
    let temp = TempWorkspace::new("validate-opaque-control-slots");
    let cases = [
        (
            "duplicate-block",
            "<w:sdt><w:sdtContent><w:p/></w:sdtContent><w:sdtContent><w:p/></w:sdtContent></w:sdt>",
            1,
            1,
        ),
        (
            "expanded-empty-first",
            "<w:sdt><w:sdtContent></w:sdtContent><w:sdtContent><w:p/></w:sdtContent></w:sdt>",
            0,
            0,
        ),
        (
            "self-closing-first",
            "<w:sdt><w:sdtContent/><w:sdtContent><w:p><w:r><w:drawing/></w:r></w:p></w:sdtContent></w:sdt>",
            1,
            0,
        ),
        (
            "opaque-block",
            "<w:sdt><w:sdtPr><w:id w:val=\"invalid\"/></w:sdtPr><w:sdtContent><w:p><w:r><w:drawing/></w:r></w:p></w:sdtContent></w:sdt>",
            0,
            0,
        ),
        (
            "duplicate-inline",
            "<w:p><w:sdt><w:sdtContent><w:r/></w:sdtContent><w:sdtContent><w:r><w:drawing/></w:r></w:sdtContent></w:sdt></w:p>",
            1,
            1,
        ),
        (
            "opaque-inline",
            "<w:p><w:sdt><w:sdtPr><w:id w:val=\"invalid\"/></w:sdtPr><w:sdtContent><w:r><w:drawing/></w:r></w:sdtContent></w:sdt></w:p>",
            1,
            1,
        ),
        (
            "inline-self-closing-first",
            "<w:p><w:sdt><w:sdtContent/><w:sdtContent><w:r><w:drawing/></w:r></w:sdtContent></w:sdt></w:p>",
            1,
            0,
        ),
        (
            "alias-duplicate",
            "<q:sdt xmlns:q=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><q:sdtContent><q:p/></q:sdtContent><q:sdtContent><q:p/></q:sdtContent></q:sdt>",
            1,
            1,
        ),
        (
            "nested-opaque",
            "<w:sdt><w:sdtContent><w:sdt><w:sdtPr><w:id w:val=\"invalid\"/></w:sdtPr><w:sdtContent><w:p/></w:sdtContent></w:sdt></w:sdtContent></w:sdt>",
            0,
            0,
        ),
    ];
    for (name, control, paragraphs, empty) in cases {
        let input = temp.path.join(format!("{name}.docx"));
        let mut document = Document::new();
        document.add_paragraph("Body text");
        document.save(&input).unwrap();
        let mut package = OpcPackage::open(&input).unwrap();
        let part = package.main_document_part().unwrap();
        let xml = String::from_utf8(package.get_part(&part).unwrap().to_vec()).unwrap();
        assert_eq!(xml.matches("<w:sectPr").count(), 1);
        package.set_part(
            &part,
            xml.replacen("<w:sectPr", &format!("{control}<w:sectPr"), 1)
                .into_bytes(),
        );
        package.save(&input).unwrap();
        assert_eq!(
            Document::open(&input).unwrap().paragraph_count(),
            1 + paragraphs,
            "{name}"
        );
        let before = fs::read(&input).unwrap();
        let output = cli(&["validate", path_text(&input)]);
        assert_success(&output, name);
        let report = String::from_utf8(output.stdout).unwrap();
        if empty == 0 {
            assert!(!report.contains("empty paragraph"), "{name}: {report}");
        } else {
            assert!(
                report.contains(&format!("{empty} empty paragraph(s) found")),
                "{name}: {report}"
            );
        }
        assert!(
            report.contains("Missing document title"),
            "{name}: {report}"
        );
        assert!(
            report.contains("Missing document author"),
            "{name}: {report}"
        );
        assert_eq!(fs::read(&input).unwrap(), before, "{name}");
    }
}

#[test]
fn validate_exit_status_is_a_verdict() {
    let temp = TempWorkspace::new("validate");
    let valid = temp.path.join("valid.docx");
    let corrupt = temp.path.join("corrupt.docx");
    write_document(&valid, &["Valid content"]);

    let output = cli(&["validate", path_text(&valid)]);
    assert_success(&output, "validate valid document");
    assert_eq!(
        String::from_utf8(output.stdout).unwrap(),
        format!("OK — no issues found in {}\n", valid.display())
    );

    let mut package = OpcPackage::open(&valid).unwrap();
    let document_part = package.main_document_part().unwrap();
    let relationship_id = package
        .get_or_create_part_rels(&document_part)
        .add(rel_types::IMAGE, "media/missing.png");
    package.save(&corrupt).unwrap();

    let output = cli(&["validate", path_text(&corrupt)]);
    assert_eq!(output.status.code(), Some(1));
    assert!(output.stderr.is_empty());
    assert_eq!(
        String::from_utf8(output.stdout).unwrap(),
        format!(
            "1 error(s) in {}:\n  1. relationship {relationship_id} points at missing part /word/media/missing.png\n",
            corrupt.display()
        )
    );
}

/// #160: rdocx 0.14 rewrote an empty comments root without its `w14`
/// declaration while `mc:Ignorable` still listed `w14`, and validate passed
/// the part.
#[test]
fn validate_reports_an_undeclared_ignorable_prefix() {
    let temp = TempWorkspace::new("validate-compatibility");
    let valid = temp.path.join("valid.docx");
    let broken = temp.path.join("broken.docx");
    write_document(&valid, &["Valid content"]);

    let mut package = OpcPackage::open(&valid).unwrap();
    package.set_part(
        "/word/comments.xml",
        br#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" mc:Ignorable="w14 w15"></w:comments>"#.to_vec(),
    );
    package.content_types.add_override(
        "/word/comments.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml",
    );
    let document_part = package.main_document_part().unwrap();
    package
        .get_or_create_part_rels(&document_part)
        .add(rel_types::COMMENTS, "comments.xml");
    package.save(&broken).unwrap();

    let output = cli(&["validate", path_text(&broken)]);
    assert_eq!(output.status.code(), Some(1));
    assert!(output.stderr.is_empty());
    assert_eq!(
        String::from_utf8(output.stdout).unwrap(),
        format!(
            "1 error(s) in {}:\n  1. part /word/comments.xml lists undeclared prefix `w14` in mc:Ignorable\n",
            broken.display()
        )
    );
}

#[test]
fn validate_rejects_malformed_related_parts_and_undefined_style_ids() {
    let temp = TempWorkspace::new("validate-parts");
    let every_story = temp.path.join("every-story.docx");
    write_every_story_fixture(&every_story);
    let output = cli(&["validate", path_text(&every_story)]);
    assert_success(&output, "validate every story");

    let valid = temp.path.join("valid.docx");
    let mut document = fixture_document(&[]);
    document.add_paragraph("Styled").set_style("Heading1");
    document.set_header("Head");
    document.save(&valid).unwrap();
    let output = cli(&["validate", path_text(&valid)]);
    assert_success(&output, "validate defined styles");

    // Half of a header part, as the skills suite cuts it, and the whole
    // settings part but its closing root tag. Where the half cut lands
    // decides which syntax error the reader reports.
    let header = header_part_name(&valid);
    for (part, cut, detail) in [
        (header.as_str(), "half", ""),
        (
            "/word/settings.xml",
            "end tag",
            "expected exactly one complete root element",
        ),
    ] {
        let broken = temp.path.join("broken.docx");
        let mut package = OpcPackage::open(&valid).unwrap();
        let xml = package.get_part(part).unwrap().to_vec();
        let kept = if cut == "half" {
            xml.len() / 2
        } else {
            String::from_utf8_lossy(&xml)
                .rfind("</w:settings>")
                .unwrap()
        };
        package.set_part(part, xml[..kept].to_vec());
        package.save(&broken).unwrap();

        let output = cli(&["validate", path_text(&broken)]);
        assert_eq!(output.status.code(), Some(1), "{part}");
        assert!(output.stderr.is_empty(), "{part}");
        let stdout = String::from_utf8(output.stdout).unwrap();
        assert!(
            stdout.contains(&format!(
                "  1. part {part} is not well-formed XML: {detail}"
            )),
            "{stdout}"
        );
        fs::remove_file(broken).unwrap();
    }

    let broken = temp.path.join("cdata-before-root.docx");
    let mut package = OpcPackage::open(&valid).unwrap();
    let mut xml = b"<![CDATA[outside]]>".to_vec();
    xml.extend_from_slice(package.get_part(&header).unwrap());
    package.set_part(&header, xml);
    package.save(&broken).unwrap();
    let output = cli(&["validate", path_text(&broken)]);
    assert_eq!(output.status.code(), Some(1));
    assert!(String::from_utf8_lossy(&output.stdout).contains(&format!(
        "part {header} is not well-formed XML: text outside root element"
    )));

    // Undefined paragraph, table, and character style ids in the body and a
    // header. The one inside a tracked property change records the formatting
    // before the change, Word does not read the one inside mc:Fallback, and an
    // empty id names no style, so these three are not reported.
    let dangling = temp.path.join("dangling.docx");
    let mut document = fixture_document(&[]);
    document.add_paragraph("Styled").set_style("NoSuchStyle");
    document.add_paragraph("Unstyled").set_style("");
    document.add_table(1, 1).set_style("NoSuchTableStyle");
    document.set_header("Head");
    document.save(&dangling).unwrap();
    let mut package = OpcPackage::open(&dangling).unwrap();
    let body = String::from_utf8(package.get_part("/word/document.xml").unwrap().to_vec())
        .unwrap()
        .replacen(
            r#"<w:pStyle w:val="NoSuchStyle"/>"#,
            r#"<w:pStyle w:val="NoSuchStyle"/><w:pPrChange w:id="9" w:author="Ada"><w:pPr><w:pStyle w:val="RemovedStyle"/></w:pPr></w:pPrChange>"#,
            1,
        );
    // The new run ends with the closing tag of the run holding "Unstyled".
    let body = body.replacen(
        ">Unstyled</w:t>",
        r#">Unstyled</w:t></w:r><w:r><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" Requires="wps"/><mc:Fallback><w:pict><v:shape xmlns:v="urn:schemas-microsoft-com:vml"><v:textbox><w:txbxContent><w:p><w:pPr><w:pStyle w:val="FallbackOnlyStyle"/></w:pPr></w:p></w:txbxContent></v:textbox></v:shape></w:pict></mc:Fallback></mc:AlternateContent>"#,
        1,
    );
    assert!(body.contains("RemovedStyle"));
    assert!(body.contains("FallbackOnlyStyle"));
    assert!(body.contains(r#"<w:pStyle w:val=""/>"#), "{body}");
    package.set_part("/word/document.xml", body.into_bytes());
    let header_xml = String::from_utf8(package.get_part(&header).unwrap().to_vec())
        .unwrap()
        .replacen(
            "<w:r>",
            r#"<w:r><w:rPr><w:rStyle w:val="NoSuchRunStyle"/></w:rPr>"#,
            1,
        );
    assert!(header_xml.contains("NoSuchRunStyle"));
    package.set_part(&header, header_xml.into_bytes());
    package.save(&dangling).unwrap();

    let output = cli(&["validate", path_text(&dangling)]);
    assert_eq!(output.status.code(), Some(0));
    assert!(output.stderr.is_empty());
    let stdout = String::from_utf8(output.stdout).unwrap();
    assert!(
        stdout.contains(&format!(
            "  1. paragraph style \"NoSuchStyle\" used in /word/document.xml is not defined\n\
             \x20 2. table style \"NoSuchTableStyle\" used in /word/document.xml is not defined\n\
             \x20 3. character style \"NoSuchRunStyle\" used in {header} is not defined\n"
        )),
        "{stdout}"
    );
    assert!(stdout.contains("warning(s) in"), "{stdout}");
    assert!(!stdout.contains("error(s) in"), "{stdout}");
    assert!(!stdout.contains("RemovedStyle"), "{stdout}");
    assert!(!stdout.contains("FallbackOnlyStyle"), "{stdout}");
}

#[test]
fn render_uses_the_bundled_font_deterministic_path() {
    let temp = TempWorkspace::new("render");
    let input = temp.path.join("visible.docx");
    let first_dir = temp.path.join("first");
    let second_dir = temp.path.join("second");
    let mut document = fixture_document(&[]);
    document
        .add_paragraph("")
        .add_run("Visible deterministic text")
        .set_font("Helvetica Neue");
    document.save(&input).unwrap();
    let expected = Document::open(&input)
        .unwrap()
        .render_page_to_png_deterministic(0, 24.0)
        .unwrap()
        .unwrap();

    let selected_output = cli(&[
        "render",
        path_text(&input),
        "--output-dir",
        path_text(&first_dir),
        "--dpi",
        "24",
        "--page",
        "0",
    ]);
    let selected_stderr =
        assert_success_with_font_diagnostics(&selected_output, "render selected page");
    assert_eq!(
        selected_stderr,
        "Font 'Helvetica Neue' substituted: selected 'Carlito' from the bundled tier\n"
    );
    let selected_png = first_dir.join("visible_page1.png");
    let selected_bytes = fs::read(&selected_png).unwrap();
    assert_eq!(
        String::from_utf8(selected_output.stdout).unwrap(),
        format!(
            "Page 1 -> {} ({} bytes)\n",
            selected_png.display(),
            selected_bytes.len()
        )
    );
    let dimensions = png_dimensions(&selected_bytes);
    assert!(dimensions.0 > 0 && dimensions.1 > 0);
    assert_eq!(selected_bytes, expected);

    let all_output = cli(&[
        "render",
        path_text(&input),
        "--output-dir",
        path_text(&second_dir),
        "--dpi",
        "24",
    ]);
    let all_stderr = assert_success_with_font_diagnostics(&all_output, "render all pages");
    assert_eq!(
        all_stderr,
        "Font 'Helvetica Neue' substituted: selected 'Carlito' from the bundled tier\n"
    );
    let all_png = second_dir.join("visible_page1.png");
    let all_bytes = fs::read(&all_png).unwrap();
    assert_eq!(
        String::from_utf8(all_output.stdout).unwrap(),
        format!(
            "Page 1 -> {} ({} bytes)\nRendered 1 page(s) at 24 DPI\n",
            all_png.display(),
            all_bytes.len()
        )
    );
    assert_eq!(all_bytes, expected);

    assert_eq!(fs::read(selected_png).unwrap(), fs::read(all_png).unwrap());
}

#[test]
fn issue_253_cli_revision_view_selects_tracked_output() {
    let temp = TempWorkspace::new("issue-253-view");
    let input = temp.path.join("redline.docx");
    let mut document = fixture_document(&["Keep OLDWORD here."]);
    document
        .compare(
            &fixture_document(&["Keep NEWWORD here."]),
            "Reviewer",
            "2026-09-30T12:00:00Z",
        )
        .unwrap();
    document.save(&input).unwrap();
    let opened = Document::open(&input).unwrap();
    let accepted_pdf = opened.to_pdf().unwrap();
    let tracked_pdf = opened
        .to_pdf_with_options(RenderOptions {
            revision_view: RevisionView::Tracked,
            revision_style: RevisionStyle::Plain,
            use_system_fonts: false,
        })
        .unwrap();
    assert_ne!(accepted_pdf, tracked_pdf);
    for (view, expected) in [("accepted", accepted_pdf), ("tracked", tracked_pdf)] {
        let output = temp.path.join(format!("{view}.pdf"));
        let result = cli(&[
            "convert",
            path_text(&input),
            "--to",
            "pdf",
            "-o",
            path_text(&output),
            "--revision-view",
            view,
            "--revision-style",
            "plain",
        ]);
        assert_eq!(
            assert_success_with_font_diagnostics(&result, view),
            "Font 'Calibri' substituted: selected 'Carlito' from the bundled tier\n"
        );
        assert_eq!(fs::read(&output).unwrap(), expected);
    }
    let invalid = temp.path.join("invalid.pdf");
    let result = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "pdf",
        "-o",
        path_text(&invalid),
        "--revision-view",
        "final",
    ]);
    assert_eq!(result.status.code(), Some(2));
    assert!(!invalid.exists());
    let html = temp.path.join("tracked.html");
    let result = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "html",
        "-o",
        path_text(&html),
        "--revision-view",
        "tracked",
    ]);
    assert_eq!(result.status.code(), Some(1));
    assert!(!html.exists());

    let tracked_png = opened
        .render_page_to_png_deterministic_with_options(
            0,
            24.0,
            RenderOptions {
                revision_view: RevisionView::Tracked,
                revision_style: RevisionStyle::Plain,
                use_system_fonts: false,
            },
        )
        .unwrap()
        .unwrap();
    let rendered = temp.path.join("rendered");
    let result = cli(&[
        "render",
        path_text(&input),
        "--dpi",
        "24",
        "--output-dir",
        path_text(&rendered),
        "--revision-view",
        "tracked",
    ]);
    assert_eq!(
        assert_success_with_font_diagnostics(&result, "tracked render"),
        "Font 'Calibri' substituted: selected 'Carlito' from the bundled tier\n"
    );
    assert_eq!(
        fs::read(rendered.join("redline_page1.png")).unwrap(),
        tracked_png
    );
}

#[test]
fn fx465_cli_tracked_pdf_defaults_to_word_author_colors() {
    let temp = TempWorkspace::new("word-author-colors");
    let input = temp.path.join("redline.docx");
    let mut document = fixture_document(&["Original"]);
    document
        .compare(
            &fixture_document(&["Tracked text"]),
            "Reviewer",
            "2026-09-30T12:00:00Z",
        )
        .unwrap();
    document.save(&input).unwrap();
    let render = |name: &str, style: Option<&str>| {
        let output = temp.path.join(format!("{name}.pdf"));
        let mut args = vec![
            "convert",
            path_text(&input),
            "--to",
            "pdf",
            "-o",
            path_text(&output),
            "--revision-view",
            "tracked",
        ];
        if let Some(style) = style {
            args.extend(["--revision-style", style]);
        }
        assert_success_with_font_diagnostics(&cli(&args), name);
        fs::read(output).unwrap()
    };
    let default = render("implicit", None);
    let plain = render("plain", Some("plain"));
    assert!(default != plain, "tracked PDF default uses author colors");
    assert_eq!(default, render("word", Some("word")));
}

#[test]
fn cli_revision_style_colours_the_tracked_view_only() {
    let temp = TempWorkspace::new("revision-style");
    let input = temp.path.join("redline.docx");
    let mut document = fixture_document(&["Keep OLDWORD here."]);
    document
        .compare(
            &fixture_document(&["Keep NEWWORD here."]),
            "Reviewer",
            "2026-09-30T12:00:00Z",
        )
        .unwrap();
    document.save(&input).unwrap();
    let opened = Document::open(&input).unwrap();
    let legal = RenderOptions {
        revision_view: RevisionView::Tracked,
        revision_style: RevisionStyle::Legal,
        use_system_fonts: false,
    };
    let legal_pdf = opened.to_pdf_with_options(legal).unwrap();
    assert_ne!(
        legal_pdf,
        opened
            .to_pdf_with_options(RenderOptions {
                revision_style: RevisionStyle::Plain,
                ..legal
            })
            .unwrap()
    );
    let output = temp.path.join("legal.pdf");
    let result = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "pdf",
        "-o",
        path_text(&output),
        "--revision-view",
        "tracked",
        "--revision-style",
        "legal",
    ]);
    assert_eq!(
        assert_success_with_font_diagnostics(&result, "legal convert"),
        "Font 'Calibri' substituted: selected 'Carlito' from the bundled tier\n"
    );
    assert_eq!(fs::read(&output).unwrap(), legal_pdf);

    let legal_png = opened
        .render_page_to_png_deterministic_with_options(0, 24.0, legal)
        .unwrap()
        .unwrap();
    let rendered = temp.path.join("rendered");
    let result = cli(&[
        "render",
        path_text(&input),
        "--dpi",
        "24",
        "--output-dir",
        path_text(&rendered),
        "--revision-view",
        "tracked",
        "--revision-style",
        "legal",
    ]);
    assert_eq!(
        assert_success_with_font_diagnostics(&result, "legal render"),
        "Font 'Calibri' substituted: selected 'Carlito' from the bundled tier\n"
    );
    assert_eq!(
        fs::read(rendered.join("redline_page1.png")).unwrap(),
        legal_png
    );

    // A style outside the tracked view, or an unknown one, is refused.
    let refused = temp.path.join("refused.pdf");
    for (style, view, code) in [("legal", "accepted", 1), ("color", "tracked", 2)] {
        for command in [
            vec![
                "convert",
                path_text(&input),
                "--to",
                "pdf",
                "-o",
                path_text(&refused),
            ],
            vec![
                "render",
                path_text(&input),
                "--output-dir",
                path_text(&refused),
            ],
        ] {
            let mut args = command;
            args.extend(["--revision-view", view, "--revision-style", style]);
            let result = cli(&args);
            assert_eq!(result.status.code(), Some(code), "{args:?}");
            assert!(!refused.exists());
        }
    }
    let result = cli(&[
        "render",
        path_text(&input),
        "--output-dir",
        path_text(&refused),
        "--revision-style",
        "legal",
    ]);
    assert!(
        String::from_utf8_lossy(&result.stderr)
            .contains("--revision-style applies only with --revision-view tracked")
    );
}

#[test]
fn render_page_and_pages_flags_keep_legacy_and_range_indexing_separate() {
    let temp = TempWorkspace::new("render-page-pages");
    let input = temp.path.join("pages.docx");
    let page_dir = temp.path.join("page");
    let pages_dir = temp.path.join("pages");
    let mut document = fixture_document(&[]);
    document.add_paragraph("page one");
    document.add_paragraph("page two").page_break_before(true);
    document.save(&input).unwrap();

    let expected = Document::open(&input)
        .unwrap()
        .render_page_to_png_deterministic(1, 36.0)
        .unwrap()
        .unwrap();

    let legacy = cli(&[
        "render",
        path_text(&input),
        "--output-dir",
        path_text(&page_dir),
        "--dpi",
        "36",
        "--page",
        "1",
    ]);
    assert_eq!(
        assert_success_with_font_diagnostics(&legacy, "render zero-based legacy page"),
        "Font 'Calibri' substituted: selected 'Carlito' from the bundled tier\n"
    );
    let legacy_png = page_dir.join("pages_page2.png");
    assert_eq!(fs::read(&legacy_png).unwrap(), expected);
    assert_eq!(
        String::from_utf8(legacy.stdout).unwrap(),
        format!(
            "Page 2 -> {} ({} bytes)\n",
            legacy_png.display(),
            expected.len()
        )
    );

    let ranged = cli(&[
        "render",
        path_text(&input),
        "--output-dir",
        path_text(&pages_dir),
        "--dpi",
        "36",
        "--pages",
        "2",
    ]);
    assert_eq!(
        assert_success_with_font_diagnostics(&ranged, "render one-based page range"),
        "Font 'Calibri' substituted: selected 'Carlito' from the bundled tier\n"
    );
    let ranged_png = pages_dir.join("pages_page2.png");
    assert_eq!(fs::read(&ranged_png).unwrap(), expected);
    assert_eq!(
        String::from_utf8(ranged.stdout).unwrap(),
        format!(
            "Page 2 -> {} ({} bytes)\nRendered 1 page(s) at 36 DPI\n",
            ranged_png.display(),
            expected.len()
        )
    );

    let conflict_dir = temp.path.join("conflict");
    let conflict = cli(&[
        "render",
        path_text(&input),
        "--output-dir",
        path_text(&conflict_dir),
        "--page",
        "0",
        "--pages",
        "1",
    ]);
    assert!(!conflict.status.success());
    assert!(
        String::from_utf8_lossy(&conflict.stderr).contains("cannot be used with"),
        "unexpected conflict stderr: {}",
        String::from_utf8_lossy(&conflict.stderr)
    );
    assert!(!conflict_dir.exists());

    let bad_page_dir = temp.path.join("bad-page");
    let rejected = cli(&[
        "render",
        path_text(&input),
        "--output-dir",
        path_text(&bad_page_dir),
        "--page",
        "2",
    ]);
    assert!(!rejected.status.success());
    assert!(!bad_page_dir.exists());
}

#[test]
fn image_export_ranges_share_declared_index_conventions() {
    let temp = TempWorkspace::new("image-options");
    let input = temp.path.join("pages.docx");
    let mut document = fixture_document(&[]);
    document.add_paragraph("page one");
    document.add_paragraph("page two").page_break_before(true);
    document.add_paragraph("page three").page_break_before(true);
    document.save(&input).unwrap();

    let converted = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "jpeg",
        "--dpi",
        "72",
        "--quality",
        "80",
        "--pages",
        "2",
    ]);
    assert_eq!(
        assert_success_with_font_diagnostics(&converted, "convert selected JPEG"),
        "Font 'Calibri' substituted: selected 'Carlito' from the bundled tier\n"
    );
    let jpeg = input.with_extension("jpg");
    let expected = Document::open(&input)
        .unwrap()
        .render_pages_deterministic(
            &[1],
            rdocx::RasterOptions {
                dpi: 72.0,
                format: rdocx::RasterFormat::Jpeg { quality: 80 },
            },
        )
        .unwrap();
    let rdocx::RasterOutput::SeparatePages(expected) = expected else {
        panic!("JPEG output should be separate pages");
    };
    assert_eq!(fs::read(&jpeg).unwrap(), expected[0]);
    assert!(!temp.path.join("pages_001.jpg").exists());

    let default_all = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "png",
        "--dpi",
        "72",
        "--output",
        path_text(&temp.path.join("all.png")),
    ]);
    assert_eq!(
        assert_success_with_font_diagnostics(&default_all, "convert all deterministic PNG pages"),
        "Font 'Calibri' substituted: selected 'Carlito' from the bundled tier\n"
    );
    for one_based in 1..=3 {
        assert!(
            temp.path.join(format!("all_{one_based:03}.png")).exists(),
            "missing deterministic default page {one_based}"
        );
    }

    let rendered = cli(&[
        "render",
        path_text(&input),
        "--output-dir",
        path_text(&temp.path.join("tiff-out")),
        "--format",
        "tiff",
        "--dpi",
        "72",
        "--pages",
        "1,3",
    ]);
    assert_eq!(
        assert_success_with_font_diagnostics(&rendered, "render selected TIFF"),
        "Font 'Calibri' substituted: selected 'Carlito' from the bundled tier\n"
    );
    assert!(
        fs::read(temp.path.join("tiff-out/pages.tiff"))
            .unwrap()
            .starts_with(b"II*\0")
    );

    let bad_quality = temp.path.join("bad.jpg");
    let rejected = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "jpeg",
        "--output",
        path_text(&bad_quality),
        "--quality",
        "0",
        "--pages",
        "1",
    ]);
    assert!(!rejected.status.success());
    assert!(!bad_quality.exists());

    let bad_dir = temp.path.join("bad-range");
    let rejected = cli(&[
        "render",
        path_text(&input),
        "--output-dir",
        path_text(&bad_dir),
        "--pages",
        "4",
    ]);
    assert!(!rejected.status.success());
    assert!(!bad_dir.exists());

    let commands = include_str!("../src/commands.rs");
    assert!(
        !commands.contains("doc.layout()"),
        "Word CLI image selection must use the deterministic render snapshot, not ambient layout"
    );
}

#[test]
fn multi_file_image_export_preserves_existing_outputs_and_streams_separate_pages() {
    let temp = TempWorkspace::new("image-streaming");
    let input = temp.path.join("pages.docx");
    let output = temp.path.join("export.png");
    let mut document = fixture_document(&[]);
    document.add_paragraph("page one");
    document.add_paragraph("page two").page_break_before(true);
    document.save(&input).unwrap();

    let preexisting = temp.path.join("export_002.png");
    fs::write(&preexisting, b"keep me").unwrap();
    let rejected = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "png",
        "--output",
        path_text(&output),
        "--dpi",
        "72",
    ]);

    assert!(!rejected.status.success());
    assert!(!temp.path.join("export_001.png").exists());
    assert_eq!(fs::read(preexisting).unwrap(), b"keep me");

    let commands = include_str!("../src/commands.rs");
    assert!(commands.contains("render_one_raster_page"));
    assert!(
        !commands.contains("RasterOutput::SeparatePages(images)"),
        "separate PNG and JPEG export must not branch on an all-pages image Vec"
    );
    assert!(
        !commands.contains("zip(images.iter())"),
        "separate PNG and JPEG export must not retain every encoded page"
    );
}

#[test]
fn cli_collaboration_commands_are_schema_stable_and_atomic() {
    let temp = TempWorkspace::new("collaboration-schema");
    let input = temp.path.join("input.docx");
    write_document(&input, &["Comment target"]);

    let listed = cli(&["comment", "list", path_text(&input), "--json"]);
    assert_success(&listed, "comment list");
    let value: serde_json::Value = serde_json::from_slice(&listed.stdout).unwrap();
    assert_eq!(
        value,
        json!({
            "schema": 1,
            "scope": "all_stories",
            "comments": [],
        })
    );

    let invalid_output = temp.path.join("invalid-comment.docx");
    let invalid = cli(&[
        "comment",
        "add",
        path_text(&input),
        "--start-paragraph",
        "99",
        "--start-run",
        "0",
        "--end-paragraph",
        "99",
        "--end-run",
        "1",
        "--author",
        "Alice",
        "--text",
        "Invalid",
        "--output",
        path_text(&invalid_output),
        "--json",
    ]);
    assert_eq!(invalid.status.code(), Some(1));
    assert!(invalid.stdout.is_empty());
    assert!(!invalid_output.exists());

    let edited = temp.path.join("edited.docx");
    let redline = temp.path.join("redline.docx");
    write_document(&edited, &["Edited target"]);
    let compared = cli(&[
        "compare",
        path_text(&input),
        path_text(&edited),
        "--author",
        "Alice",
        "--timestamp",
        "2026-09-13T12:00:00Z",
        "--output",
        path_text(&redline),
        "--json",
    ]);
    assert_success(&compared, "compare JSON");
    let value: serde_json::Value = serde_json::from_slice(&compared.stdout).unwrap();
    assert_eq!(
        value,
        json!({
            "schema": 1,
            "scope": "all-supported-stories",
            "options": {
                "granularity": "word",
                "ignore_formatting": false,
                "ignore_whitespace": false,
                "ignore_fields": false,
                "ignore_comments": false,
                "ignored_stories": [],
            },
            "revisions": 2,
            "stories": [
                {
                    "kind": "body",
                    "part_name": "/word/document.xml",
                    "owner_index": 0,
                    "revisions": 2,
                },
            ],
            "main_story_revisions": 2,
            "diagnostics": [],
            "output": path_text(&redline),
        })
    );

    let revisions = cli(&["revision", "list", path_text(&redline), "--json"]);
    assert_success(&revisions, "revision list JSON");
    let value: serde_json::Value = serde_json::from_slice(&revisions.stdout).unwrap();
    assert_eq!(
        value,
        json!({
            "schema": 1,
            "scope": "all-supported-stories",
            "revisions": [
                {
                    "id": 0,
                    "author": "Alice",
                    "timestamp": "2026-09-13T12:00:00Z",
                    "kind": "deletion",
                    "text": "Comment",
                    "story": {
                        "kind": "body",
                        "part_name": "/word/document.xml",
                        "owner_index": 0,
                    },
                },
                {
                    "id": 1,
                    "author": "Alice",
                    "timestamp": "2026-09-13T12:00:00Z",
                    "kind": "insertion",
                    "text": "Edited",
                    "story": {
                        "kind": "body",
                        "part_name": "/word/document.xml",
                        "owner_index": 0,
                    },
                },
            ],
        })
    );

    let toc_output = temp.path.join("toc.docx");
    let rebuilt = cli(&[
        "toc",
        "rebuild",
        path_text(&input),
        "--output",
        path_text(&toc_output),
        "--json",
    ]);
    assert_success(&rebuilt, "toc rebuild JSON");
    let value: serde_json::Value = serde_json::from_slice(&rebuilt.stdout).unwrap();
    assert_eq!(
        value,
        json!({
            "schema": 1,
            "scope": "main",
            "entry_count": 0,
            "bookmark_count": 0,
            "diagnostic_count": 0,
            "output": path_text(&toc_output),
        })
    );
    assert_eq!(
        Document::open(toc_output).unwrap().text(),
        "Comment target\n"
    );
}

#[test]
fn comment_commands_round_trip_one_resolved_thread() {
    let temp = TempWorkspace::new("comment-round-trip");
    let input = temp.path.join("input.docx");
    let added_path = temp.path.join("added.docx");
    let replied_path = temp.path.join("replied.docx");
    let resolved_path = temp.path.join("resolved.docx");
    let removed_path = temp.path.join("removed.docx");
    write_document(&input, &["Comment target"]);

    let added = cli(&[
        "comment",
        "add",
        path_text(&input),
        "--start-paragraph",
        "0",
        "--start-run",
        "0",
        "--end-paragraph",
        "0",
        "--end-run",
        "1",
        "--author",
        "Alice",
        "--initials",
        "AL",
        "--text",
        "Review this",
        "--output",
        path_text(&added_path),
        "--json",
    ]);
    assert_success(&added, "comment add");
    let value: serde_json::Value = serde_json::from_slice(&added.stdout).unwrap();
    assert_eq!(
        value,
        json!({
            "schema": 1,
            "scope": "main",
            "action": "add",
            "comment_id": 0,
            "output": path_text(&added_path),
        })
    );

    let replied = cli(&[
        "comment",
        "reply",
        path_text(&added_path),
        "--id",
        "0",
        "--author",
        "Bob",
        "--text",
        "Agreed",
        "--output",
        path_text(&replied_path),
        "--json",
    ]);
    assert_success(&replied, "comment reply");
    let value: serde_json::Value = serde_json::from_slice(&replied.stdout).unwrap();
    assert_eq!(
        value,
        json!({
            "schema": 1,
            "scope": "main",
            "action": "reply",
            "comment_id": 1,
            "parent_id": 0,
            "output": path_text(&replied_path),
        })
    );

    let resolved = cli(&[
        "comment",
        "resolve",
        path_text(&replied_path),
        "--id",
        "0",
        "--output",
        path_text(&resolved_path),
        "--json",
    ]);
    assert_success(&resolved, "comment resolve");
    let value: serde_json::Value = serde_json::from_slice(&resolved.stdout).unwrap();
    assert_eq!(
        value,
        json!({
            "schema": 1,
            "scope": "main",
            "action": "resolve",
            "comment_id": 0,
            "output": path_text(&resolved_path),
        })
    );
    let listed = cli(&["comment", "list", path_text(&resolved_path), "--json"]);
    assert_success(&listed, "comment list resolved thread");
    let value: serde_json::Value = serde_json::from_slice(&listed.stdout).unwrap();
    assert_eq!(
        value,
        json!({
            "schema": 1,
            "scope": "all_stories",
            "comments": [
                {
                    "id": 0,
                    "author": "Alice",
                    "initials": "AL",
                    "date": null,
                    "text": "Review this",
                    "parent_id": null,
                    "resolved": true,
                    "anchor_text": "Comment target",
                    "anchor": {
                        "start": { "story_kind": "body", "part_name": "/word/document.xml", "owner_index": 0, "item_kind": "paragraph", "index_path": [0], "run_index": 0, "direct_body_index": 0 },
                        "end": { "story_kind": "body", "part_name": "/word/document.xml", "owner_index": 0, "item_kind": "paragraph", "index_path": [0], "run_index": 1, "direct_body_index": 0 },
                    },
                    "anchor_issue": null,
                },
                {
                    "id": 1,
                    "author": "Bob",
                    "initials": null,
                    "date": null,
                    "text": "Agreed",
                    "parent_id": 0,
                    "resolved": false,
                    "anchor_text": "Comment target",
                    "anchor": {
                        "start": { "story_kind": "body", "part_name": "/word/document.xml", "owner_index": 0, "item_kind": "paragraph", "index_path": [0], "run_index": 0, "direct_body_index": 0 },
                        "end": { "story_kind": "body", "part_name": "/word/document.xml", "owner_index": 0, "item_kind": "paragraph", "index_path": [0], "run_index": 2, "direct_body_index": 0 },
                    },
                    "anchor_issue": null,
                },
            ],
        })
    );

    let removed = cli(&[
        "comment",
        "remove",
        path_text(&resolved_path),
        "--id",
        "0",
        "--output",
        path_text(&removed_path),
        "--json",
    ]);
    assert_success(&removed, "comment remove");
    let value: serde_json::Value = serde_json::from_slice(&removed.stdout).unwrap();
    assert_eq!(
        value,
        json!({
            "schema": 1,
            "scope": "main",
            "action": "remove",
            "comment_id": 0,
            "output": path_text(&removed_path),
        })
    );
    assert!(Document::open(&removed_path).unwrap().comments().is_empty());
    assert_eq!(Document::open(&input).unwrap().comments().len(), 0);
}

/// GitHub issue #172: `comment add` counts runs the way `text --json` lists
/// them, including the runs of an inline content control.
#[test]
fn comment_add_counts_the_runs_that_text_json_lists() {
    let temp = TempWorkspace::new("comment-inline-control");
    let input = temp.path.join("input.docx");
    let mut document = fixture_document(&[]);
    let mut paragraph = document.add_paragraph("");
    for text in ["before ", "TAR", "GET", " after"] {
        paragraph.add_run(text);
    }
    drop(paragraph);
    document.save(&input).unwrap();
    let mut package = OpcPackage::open(&input).unwrap();
    let part = package.main_document_part().unwrap();
    let xml = String::from_utf8(package.get_part(&part).unwrap().to_vec()).unwrap();
    let start = xml[..xml.find(">TAR<").unwrap()].rfind("<w:r>").unwrap();
    let end =
        xml.find(">GET<").unwrap() + xml[xml.find(">GET<").unwrap()..].find("</w:r>").unwrap();
    let xml = format!(
        "{}<w:sdt><w:sdtPr/><w:sdtContent>{}</w:r></w:sdtContent></w:sdt>{}",
        &xml[..start],
        &xml[start..end],
        &xml[end + "</w:r>".len()..]
    );
    package.set_part(&part, xml.into_bytes());
    package.save(&input).unwrap();

    let text = cli(&["text", path_text(&input), "--json"]);
    assert_success(&text, "text --json");
    let value: serde_json::Value = serde_json::from_slice(&text.stdout).unwrap();
    let runs = value["paragraphs"][0]["runs"]
        .as_array()
        .unwrap()
        .iter()
        .map(|run| run["text"].as_str().unwrap())
        .collect::<Vec<_>>();
    assert_eq!(runs, ["before ", "TAR", "GET", " after"]);

    let add = |start_run: &str, end_run: &str, output: &Path| {
        cli(&[
            "comment",
            "add",
            path_text(&input),
            "--start-paragraph",
            "0",
            "--start-run",
            start_run,
            "--end-paragraph",
            "0",
            "--end-run",
            end_run,
            "--author",
            "Alice",
            "--text",
            "Here",
            "--output",
            path_text(output),
        ])
    };
    let added = temp.path.join("added.docx");
    assert_success(&add("1", "3", &added), "comment add");
    let package = OpcPackage::open(&added).unwrap();
    let xml = String::from_utf8(package.get_part(&part).unwrap().to_vec()).unwrap();
    let anchored =
        &xml[xml.find("<w:commentRangeStart").unwrap()..xml.find("<w:commentRangeEnd").unwrap()];
    let anchored_text = anchored
        .split("<w:t>")
        .skip(1)
        .map(|text| &text[..text.find("</w:t>").unwrap()])
        .collect::<String>();
    assert_eq!(anchored_text, "TARGET");

    // From inside the control to after it cannot be anchored exactly.
    let refused = temp.path.join("refused.docx");
    let output = add("2", "4", &refused);
    assert_eq!(output.status.code(), Some(1));
    assert!(
        String::from_utf8_lossy(&output.stderr)
            .contains("crosses the edge of an inline content control"),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    assert!(!refused.exists());
}

#[test]
fn comment_anchor_selects_second_occurrence_and_reopens() {
    let temp = TempWorkspace::new("fx153-comment-anchor");
    let input = temp.path.join("input.docx");
    let output = temp.path.join("anchored.docx");
    write_document(&input, &["First target", "Second target"]);
    let result = cli(&[
        "comment",
        "add",
        path_text(&input),
        "--anchor",
        "target",
        "--occurrence",
        "1",
        "--author",
        "Reviewer",
        "--text",
        "note",
        "--output",
        path_text(&output),
    ]);
    assert_success(&result, "comment add --anchor");
    let reopened = Document::open(&output).unwrap();
    assert_eq!(reopened.comments()[0].text(), "note");
}

#[test]
fn issue434_reply_range_and_initials() {
    let temp = TempWorkspace::new("issue434-reply");
    let input = temp.path.join("input.docx");
    let mut seed = Document::new();
    seed.add_paragraph("thirty");
    let root = seed
        .add_comment_on_text("thirty", 0, "Ada", None, "root", None)
        .unwrap();
    seed.save(&input).unwrap();
    for (label, initials) in [("omitted", None), ("empty", Some("")), ("value", Some("B"))] {
        let output = temp.path.join(format!("{label}.docx"));
        let parent_id = root.to_string();
        let mut args = vec![
            "comment",
            "reply",
            path_text(&input),
            "--id",
            &parent_id,
            "--author",
            "Ben",
            "--text",
            "reply",
            "--output",
            path_text(&output),
            "--json",
        ];
        if let Some(value) = initials {
            args.extend(["--initials", value]);
        }
        let actual = cli(&args);
        assert_success(&actual, "reply initials");
        let reread = Document::open(&output).unwrap();
        let comments = reread.comments();
        let reply = comments
            .iter()
            .find(|item| item.parent_id() == Some(root))
            .unwrap();
        assert_eq!(reply.initials(), initials);
        assert_eq!(
            reread.comment_anchor_text(reply.id()).unwrap().as_deref(),
            Some("thirty")
        );
        let record: Value = serde_json::from_slice(&actual.stdout).unwrap();
        assert_eq!(record["action"], "reply");
    }
    let output = temp.path.join("invalid.docx");
    fs::write(&output, b"unchanged").unwrap();
    let actual = cli(&[
        "comment",
        "reply",
        path_text(&input),
        "--id",
        "999",
        "--author",
        "Ben",
        "--text",
        "reply",
        "--output",
        path_text(&output),
    ]);
    assert_eq!(actual.status.code(), Some(1));
    assert_eq!(fs::read(output).unwrap(), b"unchanged");
}

#[test]
fn comment_add_and_reply_write_the_given_rfc3339_date() {
    const ADDED: &str = "2026-09-29T08:30:00Z";
    const REPLIED: &str = "2026-09-29T10:45:00+02:00";
    let temp = TempWorkspace::new("comment-dates");
    let input = temp.path.join("input.docx");
    let added_path = temp.path.join("added.docx");
    let replied_path = temp.path.join("replied.docx");
    write_document(&input, &["Comment target"]);
    let add = |date: &str, output: &Path| {
        cli(&[
            "comment",
            "add",
            path_text(&input),
            "--start-paragraph",
            "0",
            "--start-run",
            "0",
            "--end-paragraph",
            "0",
            "--end-run",
            "1",
            "--author",
            "Alice",
            "--text",
            "Review this",
            "--date",
            date,
            "--output",
            path_text(output),
        ])
    };

    assert_success(&add(ADDED, &added_path), "dated comment add");
    let replied = cli(&[
        "comment",
        "reply",
        path_text(&added_path),
        "--id",
        "0",
        "--author",
        "Bob",
        "--text",
        "Agreed",
        "--date",
        REPLIED,
        "--output",
        path_text(&replied_path),
    ]);
    assert_success(&replied, "dated comment reply");

    let document = Document::open(&replied_path).unwrap();
    let dates = document
        .comments()
        .iter()
        .map(|comment| comment.date().map(str::to_owned))
        .collect::<Vec<_>>();
    assert_eq!(dates, [Some(ADDED.to_owned()), Some(REPLIED.to_owned())]);
    let comments_xml = package_part_text(&replied_path, "/word/comments.xml");
    assert!(comments_xml.contains(&format!(r#"w:date="{ADDED}""#)));
    assert!(comments_xml.contains(&format!(r#"w:date="{REPLIED}""#)));

    for invalid in ["2026-02-30T00:00:00Z", "2026-09-29", "yesterday"] {
        let rejected_path = temp.path.join("rejected.docx");
        let rejected = add(invalid, &rejected_path);
        assert_eq!(rejected.status.code(), Some(1), "{invalid}");
        assert!(rejected.stdout.is_empty());
        assert_eq!(
            String::from_utf8(rejected.stderr).unwrap(),
            format!("Error: invalid RFC 3339 comment timestamp: {invalid}\n")
        );
        assert!(!rejected_path.exists());
    }
    let rejected_reply_path = temp.path.join("rejected-reply.docx");
    let rejected_reply = cli(&[
        "comment",
        "reply",
        path_text(&added_path),
        "--id",
        "0",
        "--author",
        "Bob",
        "--text",
        "Agreed",
        "--date",
        "2026-09-29T25:00:00Z",
        "--output",
        path_text(&rejected_reply_path),
    ]);
    assert_eq!(rejected_reply.status.code(), Some(1));
    assert!(
        String::from_utf8_lossy(&rejected_reply.stderr)
            .contains("invalid RFC 3339 comment timestamp: 2026-09-29T25:00:00Z")
    );
    assert!(!rejected_reply_path.exists());
}

/// GitHub issue #163: `comment add --anchor TEXT [--occurrence N]` comments
/// on a piece of text without run index bookkeeping.
#[test]
fn comment_add_anchors_the_requested_occurrence_of_a_text() {
    const DATE: &str = "2026-09-30T09:15:00Z";
    let temp = TempWorkspace::new("comment-anchor");
    let input = temp.path.join("input.docx");
    write_document(
        &input,
        &["Alpha has target words.", "Beta repeats the target words."],
    );
    let add = |options: &[&str], output: &Path| {
        let mut args = vec!["comment", "add", path_text(&input)];
        args.extend_from_slice(options);
        args.extend_from_slice(&[
            "--author",
            "Alice",
            "--text",
            "Here",
            "--output",
            path_text(output),
        ]);
        cli(&args)
    };

    let added_path = temp.path.join("added.docx");
    let added = add(
        &[
            "--anchor",
            "target words",
            "--occurrence",
            "1",
            "--initials",
            "AL",
            "--date",
            DATE,
            "--json",
        ],
        &added_path,
    );
    assert_success(&added, "comment add --anchor");
    let value: Value = serde_json::from_slice(&added.stdout).unwrap();
    assert_eq!(
        value,
        json!({
            "schema": 1,
            "scope": "main",
            "action": "add",
            "comment_id": 0,
            "output": path_text(&added_path),
        })
    );
    let xml = package_part_text(&added_path, "/word/document.xml");
    let start = xml.find("<w:commentRangeStart").unwrap();
    let end = xml.find("<w:commentRangeEnd").unwrap();
    assert!(xml[..start].contains("Beta repeats the "), "{xml}");
    let anchored = xml[start..end]
        .split("<w:t")
        .skip(1)
        .map(|text| &text[text.find('>').unwrap() + 1..text.find("</w:t>").unwrap()])
        .collect::<String>();
    assert_eq!(anchored, "target words");
    let document = Document::open(&added_path).unwrap();
    let comment = &document.comments()[0];
    assert_eq!(
        (comment.text(), comment.initials(), comment.date()),
        ("Here".to_owned(), Some("AL"), Some(DATE))
    );
    assert_eq!(
        document.paragraph(1).unwrap().text(),
        "Beta repeats the target words."
    );

    // The first occurrence is the default.
    let first_path = temp.path.join("first.docx");
    assert_success(
        &add(&["--anchor", "target words"], &first_path),
        "comment add --anchor without --occurrence",
    );
    let xml = package_part_text(&first_path, "/word/document.xml");
    assert!(
        xml[..xml.find("<w:commentRangeStart").unwrap()].contains("Alpha has "),
        "{xml}"
    );

    for (options, message) in [
        (
            &["--anchor", "absent"][..],
            r#"Error: comment anchor text "absent" has no occurrence 0: it occurs 0 times in the main story"#,
        ),
        (
            &["--anchor", "target words", "--occurrence", "2"][..],
            r#"Error: comment anchor text "target words" has no occurrence 2: it occurs 2 times in the main story"#,
        ),
    ] {
        let refused_path = temp.path.join("refused.docx");
        let refused = add(options, &refused_path);
        assert_eq!(refused.status.code(), Some(1), "{options:?}");
        assert!(refused.stdout.is_empty());
        assert_eq!(
            String::from_utf8(refused.stderr).unwrap(),
            format!("{message}\n")
        );
        assert!(!refused_path.exists());
    }

    // The text and a run range are exclusive, and one of them is required.
    let range = [
        "--start-paragraph",
        "0",
        "--start-run",
        "0",
        "--end-paragraph",
        "0",
        "--end-run",
        "1",
    ];
    let with_range = |extra: &[&'static str]| {
        let mut options = range.to_vec();
        options.extend_from_slice(extra);
        options
    };
    for (options, message) in [
        (
            vec!["--anchor", "Alpha", "--start-paragraph", "0"],
            "cannot be used with",
        ),
        (with_range(&["--occurrence", "1"]), "cannot be used with"),
        (
            vec!["--occurrence", "1"],
            "required arguments were not provided",
        ),
        (vec![], "required arguments were not provided"),
    ] {
        let usage_path = temp.path.join("usage.docx");
        let usage = add(&options, &usage_path);
        assert_eq!(usage.status.code(), Some(2), "{options:?}");
        let stderr = String::from_utf8(usage.stderr).unwrap();
        assert!(stderr.contains(message), "{options:?}: {stderr}");
        assert!(!usage_path.exists());
    }
}

#[test]
fn revision_filters_change_only_matching_revisions() {
    let temp = TempWorkspace::new("revision-filters");
    let input = temp.path.join("input.docx");
    let by_id = temp.path.join("by-id.docx");
    let by_author = temp.path.join("by-author.docx");
    let by_date = temp.path.join("by-date.docx");
    write_revision_fixture(&input);

    let accepted = cli(&[
        "revision",
        "accept",
        path_text(&input),
        "--id",
        "10",
        "--output",
        path_text(&by_id),
        "--json",
    ]);
    assert_success(&accepted, "revision accept");
    let value: serde_json::Value = serde_json::from_slice(&accepted.stdout).unwrap();
    assert_eq!(
        value,
        json!({
            "schema": 1,
            "scope": "all-supported-stories",
            "action": "accept",
            "selector": { "kind": "id", "id": 10 },
            "resolved": 1,
            "output": path_text(&by_id),
        })
    );
    assert_eq!(
        Document::open(&by_id)
            .unwrap()
            .revisions()
            .iter()
            .map(|revision| revision.id())
            .collect::<Vec<_>>(),
        vec![20, 30]
    );

    let rejected = cli(&[
        "revision",
        "reject",
        path_text(&input),
        "--author",
        "Alice",
        "--output",
        path_text(&by_author),
    ]);
    assert_success(&rejected, "revision reject by author");
    assert_eq!(
        Document::open(&by_author)
            .unwrap()
            .revisions()
            .iter()
            .map(|revision| revision.id())
            .collect::<Vec<_>>(),
        vec![20]
    );

    let dated = cli(&[
        "revision",
        "accept",
        path_text(&input),
        "--start-date",
        "2026-01-02T00:00:00Z",
        "--end-date",
        "2026-01-02T00:00:00Z",
        "--output",
        path_text(&by_date),
    ]);
    assert_success(&dated, "revision accept by date");
    assert_eq!(
        Document::open(&by_date)
            .unwrap()
            .revisions()
            .iter()
            .map(|revision| revision.id())
            .collect::<Vec<_>>(),
        vec![10, 30]
    );

    let invalid_output = temp.path.join("invalid.docx");
    let invalid = cli(&[
        "revision",
        "accept",
        path_text(&input),
        "--start-date",
        "2026-01-01T00:00:00Z",
        "--output",
        path_text(&invalid_output),
    ]);
    assert_eq!(invalid.status.code(), Some(2));
    assert!(!invalid_output.exists());

    let conflicting_output = temp.path.join("conflicting.docx");
    let conflicting = cli(&[
        "revision",
        "reject",
        path_text(&input),
        "--id",
        "10",
        "--author",
        "Alice",
        "--output",
        path_text(&conflicting_output),
    ]);
    assert_eq!(conflicting.status.code(), Some(2));
    assert!(!conflicting_output.exists());
}

#[test]
fn compare_accept_and_reject_reproduce_each_input() {
    let temp = TempWorkspace::new("compare-round-trip");
    let original = temp.path.join("original.docx");
    let edited = temp.path.join("edited.docx");
    let redline = temp.path.join("redline.docx");
    let accepted_path = temp.path.join("accepted.docx");
    let rejected_path = temp.path.join("rejected.docx");
    write_document(&original, &["Original"]);
    write_document(&edited, &["Edited"]);

    let compared = cli(&[
        "compare",
        path_text(&original),
        path_text(&edited),
        "--author",
        "Alice",
        "--timestamp",
        "2026-09-13T12:00:00Z",
        "--output",
        path_text(&redline),
    ]);
    assert_success(&compared, "compare");
    let mut accepted = Document::open(&redline).unwrap();
    assert_eq!(accepted.accept_all().unwrap(), 2);
    accepted.save(&accepted_path).unwrap();
    let mut rejected = Document::open(&redline).unwrap();
    assert_eq!(rejected.reject_all().unwrap(), 2);
    rejected.save(&rejected_path).unwrap();

    assert_eq!(
        Document::open(accepted_path).unwrap().text(),
        Document::open(edited).unwrap().text()
    );
    assert_eq!(
        Document::open(rejected_path).unwrap().text(),
        Document::open(original).unwrap().text()
    );
}

const COMPARE_TIMESTAMP: &str = "2026-09-29T12:00:00Z";

#[test]
fn text_json_joins_nonempty_deleted_mark_paragraph_after_reopen() {
    let temp = TempWorkspace::new("f-x167-text-joined-paragraph");
    let input = temp.path.join("joined.docx");
    let accepted_path = temp.path.join("accepted.docx");
    write_document(&input, &["Tail"]);
    let mut package = OpcPackage::open(&input).unwrap();
    let xml = std::str::from_utf8(package.get_part("/word/document.xml").unwrap())
        .unwrap()
        .replacen(
            "<w:body>",
            concat!(
                r#"<w:body><w:p><w:pPr><w:rPr><w:del w:id="1" w:author="Ada"/></w:rPr></w:pPr><w:r><w:t xml:space="preserve">Joined </w:t></w:r></w:p>"#,
                r#"<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>Omega</w:t></w:r></w:p>"#,
            ),
            1,
        );
    package.set_part("/word/document.xml", xml.into_bytes());
    package.save(&input).unwrap();
    let mut accepted = Document::open(&input).unwrap();
    accepted.accept_all().unwrap();
    accepted.save(&accepted_path).unwrap();

    let records = |path: &Path| {
        let output = cli(&["text", path_text(path), "--json"]);
        assert_success(&output, "text --json");
        let value: Value = serde_json::from_slice(&output.stdout).unwrap();
        value["paragraphs"]
            .as_array()
            .unwrap()
            .iter()
            .map(|paragraph| {
                (
                    paragraph["text"].clone(),
                    paragraph["style"].clone(),
                    paragraph["runs"].clone(),
                )
            })
            .collect::<Vec<_>>()
    };
    assert_eq!(records(&input), records(&accepted_path));
}

#[test]
fn text_json_omits_accepted_deleted_table_rows() {
    let temp = TempWorkspace::new("f-x167-text-deleted-rows");
    let original = temp.path.join("original.docx");
    let edited = temp.path.join("edited.docx");
    let redline = temp.path.join("redline.docx");
    let mut document = fixture_document(&["a"]);
    let mut table = document.add_table(2, 1);
    table.cell(0, 0).unwrap().set_text("KEEP");
    table.cell(1, 0).unwrap().set_text("GONE");
    document.add_paragraph("b");
    document.save(&original).unwrap();
    let mut document = fixture_document(&["a"]);
    document
        .add_table(1, 1)
        .cell(0, 0)
        .unwrap()
        .set_text("KEEP");
    document.add_paragraph("b");
    document.save(&edited).unwrap();
    let compared = cli(&[
        "compare",
        path_text(&original),
        path_text(&edited),
        "--author",
        "Alice",
        "--timestamp",
        "2026-09-30T12:00:00Z",
        "--output",
        path_text(&redline),
    ]);
    assert_success(&compared, "compare");
    let plain = cli(&["text", path_text(&redline)]);
    assert_success(&plain, "text");
    assert_eq!(String::from_utf8(plain.stdout).unwrap(), "a\nKEEP\t\nb\n");
    let structured = cli(&["text", path_text(&redline), "--json"]);
    assert_success(&structured, "text --json");
    let value: Value = serde_json::from_slice(&structured.stdout).unwrap();
    let paragraphs = value["paragraphs"].as_array().unwrap();
    assert_eq!(paragraphs.len(), 3);
    assert_eq!(paragraphs[0]["text"], "a");
    assert_eq!(paragraphs[1]["text"], "KEEP");
    assert_eq!(paragraphs[1]["path"][0]["index"], 0);
    assert_eq!(paragraphs[2]["text"], "b");
}

#[test]
fn text_json_keeps_control_owned_rows_and_omits_deleted_ones() {
    let temp = TempWorkspace::new("f-x167-control-rows");
    let input = temp.path.join("control-rows.docx");
    write_document(&input, &["Tail"]);
    let mut package = OpcPackage::open(&input).unwrap();
    let xml = std::str::from_utf8(package.get_part("/word/document.xml").unwrap())
        .unwrap()
        .replacen(
            "<w:body>",
            concat!(
                r#"<w:body><w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid>"#,
                r#"<w:sdt><w:sdtContent><w:tr><w:tc><w:p><w:r><w:t>KEEP</w:t></w:r></w:p></w:tc></w:tr></w:sdtContent></w:sdt>"#,
                r#"<w:sdt><w:sdtContent><w:tr><w:trPr><w:del w:id="1" w:author="Ada"/></w:trPr><w:tc><w:p><w:r><w:t>GONE</w:t></w:r></w:p></w:tc></w:tr></w:sdtContent></w:sdt>"#,
                r#"</w:tbl>"#,
            ),
            1,
        );
    package.set_part("/word/document.xml", xml.into_bytes());
    package.save(&input).unwrap();

    let plain = cli(&["text", path_text(&input)]);
    assert_success(&plain, "text");
    assert_eq!(String::from_utf8(plain.stdout).unwrap(), "KEEP\t\nTail\n");
    let structured = cli(&["text", path_text(&input), "--json"]);
    assert_success(&structured, "text --json");
    let value: Value = serde_json::from_slice(&structured.stdout).unwrap();
    let paragraphs = value["paragraphs"].as_array().unwrap();
    assert_eq!(paragraphs.len(), 2);
    assert_eq!(paragraphs[0]["text"], "KEEP");
    assert_eq!(paragraphs[1]["text"], "Tail");
}

/// Run `rdocx compare --json` and return its record.
fn compare_record(original: &Path, edited: &Path, redline: &Path, options: &[&str]) -> Value {
    let mut args = vec![
        "compare",
        path_text(original),
        path_text(edited),
        "--author",
        "Reviewer",
        "--timestamp",
        COMPARE_TIMESTAMP,
        "--output",
        path_text(redline),
        "--json",
    ];
    args.extend_from_slice(options);
    let output = cli(&args);
    assert_success(&output, &format!("compare {options:?}"));
    serde_json::from_slice(&output.stdout).unwrap()
}

#[test]
fn compare_defaults_to_word_and_supports_run_and_character_granularity() {
    const LOREM: &str =
        "Lorem ipsum dolor sit amet, consectetur adipiscing elit, sed do eiusmod tempor.";
    let edited_text = LOREM.replace("dolor", "DOLOR");
    let temp = TempWorkspace::new("compare-granularity");
    let original = temp.path.join("original.docx");
    let edited = temp.path.join("edited.docx");
    write_document(&original, &[LOREM, "Second paragraph"]);
    write_document(&edited, &[&edited_text, "Second paragraph"]);

    for (granularity, recorded, deleted) in [
        (None, "word", "dolor"),
        (Some("run"), "run", LOREM),
        (Some("word"), "word", "dolor"),
        (Some("character"), "character", "dolor"),
    ] {
        let redline = temp
            .path
            .join(format!("redline-{recorded}-{}.docx", granularity.is_some()));
        let options = granularity
            .map(|granularity| vec!["--granularity", granularity])
            .unwrap_or_default();
        let record = compare_record(&original, &edited, &redline, &options);
        assert_eq!(record["options"]["granularity"], recorded);
        assert_eq!(record["main_story_revisions"], 2, "{granularity:?}");
        assert_eq!(
            deleted_text(&package_part_text(&redline, "/word/document.xml")).trim(),
            deleted,
            "{granularity:?}"
        );
        let mut accepted = Document::open(&redline).unwrap();
        accepted.accept_all().unwrap();
        assert_eq!(
            accepted.text(),
            format!("{edited_text}\nSecond paragraph\n")
        );
        let mut rejected = Document::open(&redline).unwrap();
        rejected.reject_all().unwrap();
        assert_eq!(rejected.text(), format!("{LOREM}\nSecond paragraph\n"));
    }
}

#[test]
fn compare_ignore_flags_keep_the_original_side() {
    let temp = TempWorkspace::new("compare-ignore");
    let path = |name: &str| temp.path.join(name);

    write_document(&path("plain.docx"), &["plain"]);
    let mut bold = fixture_document(&[]);
    bold.add_paragraph("").add_run("plain").set_bold(true);
    bold.save(path("bold.docx")).unwrap();

    write_document(&path("spaced.docx"), &["old  tail"]);
    write_document(&path("single.docx"), &["old tail"]);

    for (name, result) in [("page-one.docx", "1"), ("page-two.docx", "2")] {
        write_document(&path(name), &["FIELD"]);
        rewrite_run(&path(name), "FIELD", |_| {
            format!(
                r#"<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>{result}</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>"#
            )
        });
    }

    for (original, edited, flag, key) in [
        (
            "plain.docx",
            "bold.docx",
            "--ignore-formatting",
            "ignore_formatting",
        ),
        (
            "spaced.docx",
            "single.docx",
            "--ignore-whitespace",
            "ignore_whitespace",
        ),
        (
            "page-one.docx",
            "page-two.docx",
            "--ignore-fields",
            "ignore_fields",
        ),
    ] {
        let tracked = compare_record(
            &path(original),
            &path(edited),
            &path(&format!("tracked-{key}.docx")),
            &[],
        );
        assert_ne!(tracked["main_story_revisions"], 0, "{flag}");
        let ignored_path = path(&format!("ignored-{key}.docx"));
        let ignored = compare_record(&path(original), &path(edited), &ignored_path, &[flag]);
        assert_eq!(ignored["options"][key], true, "{flag}");
        assert_eq!(ignored["main_story_revisions"], 0, "{flag}");
        assert_eq!(
            Document::open(&ignored_path).unwrap().text(),
            Document::open(path(original)).unwrap().text(),
            "{flag}"
        );
    }

    // The edited side carries a comment added by the CLI and one changed word.
    write_document(&path("reviewed.docx"), &["Review this", "old ending"]);
    let commented = cli(&[
        "comment",
        "add",
        path_text(&path("reviewed.docx")),
        "--start-paragraph",
        "0",
        "--start-run",
        "0",
        "--end-paragraph",
        "0",
        "--end-run",
        "1",
        "--author",
        "Bob",
        "--text",
        "edited side note",
        "--output",
        path_text(&path("commented.docx")),
    ]);
    assert_success(&commented, "comment add on the edited copy");
    let replaced = cli(&[
        "replace",
        path_text(&path("commented.docx")),
        "--placeholder",
        "old",
        "--value",
        "new",
        "--expect",
        "1",
        "--output",
        path_text(&path("rewritten.docx")),
    ]);
    assert_success(&replaced, "replace on the edited copy");
    let redline = path("comments-ignored.docx");
    let record = compare_record(
        &path("reviewed.docx"),
        &path("rewritten.docx"),
        &redline,
        &["--ignore-comments"],
    );
    assert_eq!(record["options"]["ignore_comments"], true);
    assert_eq!(record["main_story_revisions"], 2);
    let document = Document::open(&redline).unwrap();
    assert!(document.comments().is_empty());
    assert_eq!(
        deleted_text(&package_part_text(&redline, "/word/document.xml")),
        "old"
    );
}

#[test]
fn compare_ignore_story_names_follow_the_python_story_kinds() {
    let temp = TempWorkspace::new("compare-stories");
    let original = temp.path.join("original.docx");
    let edited = temp.path.join("edited.docx");
    for (path, word) in [(&original, "old"), (&edited, "new")] {
        let mut document = fixture_document(&[&format!("{word} body")]);
        document.set_header(&format!("{word} header"));
        document.save(path).unwrap();
    }
    let header = header_part_name(&original);
    let both_tracked = ("old".to_owned(), "old".to_owned());
    let tracked_stories = |redline: &Path| {
        (
            deleted_text(&package_part_text(redline, "/word/document.xml")),
            deleted_text(&package_part_text(redline, &header)),
        )
    };

    let redline = temp.path.join("default.docx");
    let record = compare_record(&original, &edited, &redline, &[]);
    assert_eq!(record["options"]["ignored_stories"], json!([]));
    assert_eq!(tracked_stories(&redline), both_tracked);

    let redline = temp.path.join("header-ignored.docx");
    let record = compare_record(&original, &edited, &redline, &["--ignore-story", "header"]);
    assert_eq!(record["options"]["ignored_stories"], json!(["header"]));
    assert_eq!(tracked_stories(&redline), ("old".to_owned(), String::new()));
    assert!(package_part_text(&redline, &header).contains("old header"));

    let redline = temp.path.join("body-ignored.docx");
    let record = compare_record(&original, &edited, &redline, &["--ignore-story", "body"]);
    assert_eq!(record["options"]["ignored_stories"], json!(["body"]));
    assert_eq!(record["main_story_revisions"], 0);
    assert_eq!(tracked_stories(&redline), (String::new(), "old".to_owned()));

    let others = ["footer", "comment", "text_box", "footnote", "endnote"];
    let options = others
        .iter()
        .flat_map(|story| ["--ignore-story", story])
        .collect::<Vec<_>>();
    let redline = temp.path.join("others-ignored.docx");
    let record = compare_record(&original, &edited, &redline, &options);
    assert_eq!(record["options"]["ignored_stories"], json!(others));
    assert_eq!(tracked_stories(&redline), both_tracked);
}

#[test]
fn compare_rejects_unknown_and_duplicate_options_before_writing() {
    let temp = TempWorkspace::new("compare-invalid-options");
    let original = temp.path.join("original.docx");
    let edited = temp.path.join("edited.docx");
    let redline = temp.path.join("redline.docx");
    write_document(&original, &["before"]);
    write_document(&edited, &["after"]);

    for (options, status, message) in [
        (
            &["--granularity", "words"][..],
            2,
            r#"unknown comparison granularity "words", expected run, word, or character"#,
        ),
        (
            &["--ignore-story", "main"][..],
            2,
            r#"unknown comparison story "main", expected body, header, footer, comment, text_box, footnote, or endnote"#,
        ),
        (
            &["--ignore-story", "table_cell"][..],
            2,
            r#"unknown comparison story "table_cell""#,
        ),
        (
            &["--ignore-story", "header", "--ignore-story", "header"][..],
            1,
            "comparison options contain a duplicate ignored story",
        ),
    ] {
        let mut args = vec![
            "compare",
            path_text(&original),
            path_text(&edited),
            "--author",
            "Reviewer",
            "--timestamp",
            COMPARE_TIMESTAMP,
            "--output",
            path_text(&redline),
        ];
        args.extend_from_slice(options);
        let rejected = cli(&args);
        assert_eq!(rejected.status.code(), Some(status), "{options:?}");
        assert!(rejected.stdout.is_empty(), "{options:?}");
        let stderr = String::from_utf8(rejected.stderr).unwrap();
        assert!(stderr.contains(message), "{options:?}: {stderr}");
        assert!(!redline.exists(), "{options:?}");
    }
}

#[test]
fn compare_counts_the_revisions_it_creates_in_each_story() {
    let temp = TempWorkspace::new("footer-compare");
    let (original, edited) = write_footer_revision_inputs(&temp);
    let redline = temp.path.join("redline.docx");
    let text_redline = temp.path.join("text-redline.docx");

    let compared = compare_footer_inputs(&original, &edited, &redline, true);
    assert_success(&compared, "compare footer JSON");
    let value: serde_json::Value = serde_json::from_slice(&compared.stdout).unwrap();
    assert_eq!(
        value,
        json!({
            "schema": 1,
            "scope": "all-supported-stories",
            "options": {
                "granularity": "word",
                "ignore_formatting": false,
                "ignore_whitespace": false,
                "ignore_fields": false,
                "ignore_comments": false,
                "ignored_stories": [],
            },
            "revisions": 2,
            "stories": [
                {
                    "kind": "footer",
                    "part_name": "/word/footer1.xml",
                    "owner_index": 0,
                    "revisions": 2,
                },
            ],
            "main_story_revisions": 0,
            "diagnostics": [],
            "output": path_text(&redline),
        })
    );

    let compared = compare_footer_inputs(&original, &edited, &text_redline, false);
    assert_success(&compared, "compare footer text");
    assert_eq!(
        String::from_utf8_lossy(&compared.stdout),
        format!(
            "Created 2 revision element(s) in 1 story(ies)\n  footer\t/word/footer1.xml\t0\t2\nDiagnostics: 0\nWritten to {}\n",
            path_text(&text_redline)
        )
    );
}

#[test]
fn cli_structured_text_layout_and_guarded_replace_preserve_exact_contracts() {
    let temp = TempWorkspace::new("structured-automation");
    let input = temp.path.join("structured.docx");
    let mismatch = temp.path.join("mismatch.docx");
    let replaced = temp.path.join("replaced.docx");
    let mut document = fixture_document(&["Alpha TOKEN"]);
    {
        let mut table = document.add_table(1, 1);
        table.cell(0, 0).unwrap().set_text("Nested TOKEN");
    }
    document.save(&input).unwrap();

    let text = cli(&["text", path_text(&input), "--json"]);
    assert_success(&text, "structured text");
    let text: serde_json::Value = serde_json::from_slice(&text.stdout).unwrap();
    assert_eq!(text["schema"], 1);
    assert_eq!(text["scope"], "all-supported-stories");
    assert_eq!(text["revision_view"], "accepted");
    assert_eq!(text["paragraphs"].as_array().unwrap().len(), 2);
    assert_eq!(text["paragraphs"][0]["body_index"], 0);
    assert_eq!(text["paragraphs"][0]["path"], json!([]));
    assert_eq!(
        text["paragraphs"][1]["path"],
        json!([
            {"kind": "row", "index": 0},
            {"kind": "cell", "index": 0},
            {"kind": "paragraph", "index": 0}
        ])
    );

    let layout = cli(&["layout", path_text(&input), "--json"]);
    assert_success(&layout, "structured layout");
    let layout: serde_json::Value = serde_json::from_slice(&layout.stdout).unwrap();
    assert_eq!(layout["schema"], 1);
    assert_eq!(layout["scope"], "main");
    assert_eq!(layout["units"], "points");
    let body_items = layout["body_items"].as_array().unwrap();
    assert_eq!(body_items.len(), 2);
    for (body_index, item) in body_items.iter().enumerate() {
        assert_eq!(item["body_index"], body_index);
        let fragments = item["fragments"].as_array().unwrap();
        assert!(!fragments.is_empty());
        for fragment in fragments {
            assert!(fragment["physical_page"].as_u64().unwrap() >= 1);
            assert!(fragment["displayed_page"].as_u64().unwrap() >= 1);
            assert!(fragment["width"].as_f64().unwrap() > 0.0);
            assert!(fragment["height"].as_f64().unwrap() > 0.0);
        }
    }

    let guarded = cli(&[
        "replace",
        path_text(&input),
        "--placeholder",
        "TOKEN",
        "--value",
        "done",
        "--expect",
        "3",
        "--output",
        path_text(&mismatch),
    ]);
    assert!(!guarded.status.success());
    assert!(!mismatch.exists());

    let replaced_output = cli(&[
        "replace",
        path_text(&input),
        "--placeholder",
        "TOKEN",
        "--value",
        "done",
        "--expect",
        "2",
        "--output",
        path_text(&replaced),
    ]);
    assert_success(&replaced_output, "guarded replacement");
    assert_eq!(
        Document::open(replaced).unwrap().text(),
        "Alpha done\nNested done\t\n"
    );
}

#[test]
fn text_json_preserves_nested_paths_styles_numbering_and_run_formatting() {
    let temp = TempWorkspace::new("structured-text");
    let input = temp.path.join("text.docx");
    let mut document = fixture_document(&[]);
    {
        let mut paragraph = document.add_paragraph("");
        paragraph.set_style("Heading1");
        assert!(paragraph.set_numbering(7, 2));
        paragraph.add_run("plain");
        let mut formatted = paragraph.add_run("rich");
        formatted.set_bold(true);
        formatted.set_italic(false);
        formatted.set_font("Carlito");
        formatted.set_size(14.0);
        formatted.set_color("FF0000");
    }
    {
        let mut table = document.add_table(1, 1);
        table.cell(0, 0).unwrap().set_text("nested");
    }
    document.save(&input).unwrap();

    let output = cli(&["text", path_text(&input), "--json"]);
    assert_success(&output, "structured text formatting");
    let value: serde_json::Value = serde_json::from_slice(&output.stdout).unwrap();
    assert_eq!(
        value,
        json!({
            "schema": 1,
            "scope": "all-supported-stories",
            "revision_view": "accepted",
            "paragraphs": [
                {
                    "body_index": 0,
                    "path": [],
                    "style": "Heading1",
                    "numbering": {"num_id": 7, "level": 2},
                    "text": "plainrich",
                    "runs": [
                        {"index": 0, "text": "plain", "formatting": null},
                        {
                            "index": 1,
                            "text": "rich",
                            "formatting": {
                                "bold": true,
                                "italic": false,
                                "strike": null,
                                "underline": null,
                                "font": "Carlito",
                                "size_points": 14.0,
                                "color": "FF0000",
                                "highlight": null,
                                "language": null,
                                "style": null
                            }
                        }
                    ]
                },
                {
                    "body_index": 1,
                    "path": [
                        {"kind": "row", "index": 0},
                        {"kind": "cell", "index": 0},
                        {"kind": "paragraph", "index": 0}
                    ],
                    "style": null,
                    "numbering": null,
                    "text": "nested",
                    "runs": [
                        {"index": 0, "text": "nested", "formatting": null}
                    ]
                }
            ],
            "stories": []
        })
    );
}

fn write_footer_revision_inputs(temp: &TempWorkspace) -> (PathBuf, PathBuf) {
    let original = temp.path.join("original.docx");
    let edited = temp.path.join("edited.docx");
    for (path, footer) in [
        (&original, "Footer lorem ipsum"),
        (&edited, "Footer lorem IPSUM"),
    ] {
        let mut document = fixture_document(&["Body."]);
        document.set_footer(footer);
        document.save(path).expect("write footer fixture");
    }
    (original, edited)
}

fn compare_footer_inputs(original: &Path, edited: &Path, output: &Path, json: bool) -> Output {
    let mut args = vec![
        "compare",
        path_text(original),
        path_text(edited),
        "--author",
        "R",
        "--timestamp",
        "2026-09-27T12:00:00Z",
        "--output",
        path_text(output),
    ];
    if json {
        args.push("--json");
    }
    cli(&args)
}

#[test]
fn revision_list_names_the_story_of_compared_footer_revisions() {
    let temp = TempWorkspace::new("footer-revision-list");
    let (original, edited) = write_footer_revision_inputs(&temp);
    let redline = temp.path.join("redline.docx");
    let accepted = temp.path.join("accepted.docx");

    let unchanged = cli(&["revision", "list", path_text(&original)]);
    assert_success(&unchanged, "revision list without revisions");
    assert_eq!(
        String::from_utf8_lossy(&unchanged.stdout),
        "(no revisions)\n"
    );

    let compared = compare_footer_inputs(&original, &edited, &redline, false);
    assert_success(&compared, "compare footer");

    let listed = cli(&["revision", "list", path_text(&redline), "--json"]);
    assert_success(&listed, "revision list footer JSON");
    let value: serde_json::Value = serde_json::from_slice(&listed.stdout).unwrap();
    assert_eq!(value["scope"], "all-supported-stories");
    let records = value["revisions"].as_array().expect("revision records");
    assert_eq!(records.len(), 2, "{value}");
    for record in records {
        assert_eq!(
            record["story"],
            json!({
                "kind": "footer",
                "part_name": "/word/footer1.xml",
                "owner_index": 0,
            })
        );
        assert_eq!(record["author"], "R");
    }

    let listed = cli(&["revision", "list", path_text(&redline)]);
    assert_success(&listed, "revision list footer text");
    let lines = String::from_utf8_lossy(&listed.stdout).into_owned();
    assert_eq!(lines.lines().count(), 2, "{lines}");
    for line in lines.lines() {
        let columns = line.split('\t').collect::<Vec<_>>();
        assert_eq!(columns.len(), 7, "{line}");
        assert_eq!(columns[1..3], ["R", "2026-09-27T12:00:00Z"], "{line}");
        assert_eq!(columns[4..], ["footer", "/word/footer1.xml", "0"], "{line}");
    }

    let resolved = cli(&[
        "revision",
        "accept",
        path_text(&redline),
        "--output",
        path_text(&accepted),
        "--json",
    ]);
    assert_success(&resolved, "revision accept footer");
    let value: serde_json::Value = serde_json::from_slice(&resolved.stdout).unwrap();
    assert_eq!(value["resolved"], records.len());
}

#[test]
fn validate_distinguishes_orphans_point_comments_and_linked_replies() {
    let workspace = TempWorkspace::new("comment-ownership");
    let mut document = Document::new();
    document.add_paragraph("anchor");
    let root = document
        .add_comment(
            rdocx::RunRange {
                start: rdocx::RunPosition {
                    body_index: 0,
                    run_index: 0,
                },
                end: rdocx::RunPosition {
                    body_index: 0,
                    run_index: 1,
                },
            },
            "Ada",
            None,
            "root",
        )
        .unwrap();
    document.reply_to(root, "Ben", "reply").unwrap();
    let source = document.to_bytes().unwrap();
    for (label, orphan) in [("point", false), ("orphan", true)] {
        let mut package = OpcPackage::from_reader(std::io::Cursor::new(&source)).unwrap();
        let part = package.main_document_part().unwrap();
        let mut xml = String::from_utf8(package.get_part(&part).unwrap().to_vec()).unwrap();
        for name in ["commentRangeStart", "commentRangeEnd", "commentReference"] {
            if name == "commentReference" && !orphan {
                continue;
            }
            let needle = format!("<w:{name} ");
            while let Some(start) = xml.find(&needle) {
                let end = start + xml[start..].find("/>").unwrap() + 2;
                xml.replace_range(start..end, "");
            }
        }
        package.set_part(&part, xml.into_bytes());
        let path = workspace.path.join(format!("{label}.docx"));
        package
            .write_to(&mut std::fs::File::create(&path).unwrap())
            .unwrap();
        let output = cli(&["validate", path.to_str().unwrap()]);
        assert_eq!(
            output.status.success(),
            !orphan,
            "{label}: {} {}",
            String::from_utf8_lossy(&output.stdout),
            String::from_utf8_lossy(&output.stderr)
        );
    }
}

#[test]
fn comment_list_json_reports_typed_anchor_locations() {
    let workspace = TempWorkspace::new("comment-anchor-snapshots");
    let mut document = Document::new();
    document.add_paragraph("Alpha stays.");
    document.add_paragraph("Delta goes away.");
    document
        .add_comment(
            rdocx::RunRange {
                start: rdocx::RunPosition {
                    body_index: 1,
                    run_index: 0,
                },
                end: rdocx::RunPosition {
                    body_index: 1,
                    run_index: 1,
                },
            },
            "Ada",
            None,
            "Review Delta",
        )
        .unwrap();
    let path = workspace.path.join("source.docx");
    document.save(&path).unwrap();
    let output = cli(&["comment", "list", path_text(&path), "--json"]);
    assert_success(&output, "comment list JSON anchor");
    let value: Value = serde_json::from_slice(&output.stdout).unwrap();
    let root = &value["comments"][0];
    assert_eq!(root["anchor_text"], "Delta goes away.");
    assert_eq!(root["anchor"]["start"]["direct_body_index"], 1);
    assert_eq!(root["anchor"]["start"]["run_index"], 0);
    assert_eq!(root["anchor"]["end"]["run_index"], 1);
}

fn import_header_comment_anchors(document: &mut Document, part: &str, anchor: &str) {
    let ids: Vec<_> = document
        .comments()
        .iter()
        .map(|comment| comment.id())
        .collect();
    let mut package =
        OpcPackage::from_reader(std::io::Cursor::new(document.to_bytes().unwrap())).unwrap();
    let main = "/word/document.xml";
    let mut body = std::str::from_utf8(package.get_part(main).unwrap())
        .unwrap()
        .to_owned();
    let mut starts = String::new();
    let mut ends = String::new();
    for id in ids {
        let start = format!(r#"<w:commentRangeStart w:id="{id}"/>"#);
        let end = format!(r#"<w:commentRangeEnd w:id="{id}"/>"#);
        let reference = format!(r#"<w:commentReference w:id="{id}"/>"#);
        assert_eq!(body.matches(&start).count(), 1);
        assert_eq!(body.matches(&end).count(), 1);
        let at = body.find(&reference).unwrap();
        let run_start = body[..at]
            .rfind("<w:r>")
            .max(body[..at].rfind("<w:r "))
            .unwrap();
        let run_end = at + body[at..].find("</w:r>").unwrap() + "</w:r>".len();
        ends.push_str(&end);
        ends.push_str(&body[run_start..run_end]);
        body.replace_range(run_start..run_end, "");
        body = body.replacen(&start, "", 1).replacen(&end, "", 1);
        starts.push_str(&start);
    }
    package.set_part(main, body.into_bytes());
    let header = std::str::from_utf8(package.get_part(part).unwrap()).unwrap();
    let run = format!("<w:r><w:t>{anchor}</w:t></w:r>");
    assert_eq!(header.matches(&run).count(), 1);
    let header = header.replacen(&run, &format!("{starts}{run}{ends}"), 1);
    package.set_part(part, header.into_bytes());
    let mut bytes = std::io::Cursor::new(Vec::new());
    package.write_to(&mut bytes).unwrap();
    *document = Document::from_bytes(bytes.get_ref()).unwrap();
}

#[test]
fn comment_list_json_keeps_related_locations_and_point_orphan_states() {
    let workspace = TempWorkspace::new("comment-anchor-related-states");
    let mut document = Document::new();
    document.add_paragraph("body");
    document.set_header("header anchor");
    let story = document
        .stories()
        .unwrap()
        .into_iter()
        .find(|story| story.kind() == rdocx::StoryKind::Header)
        .unwrap();
    let location = document
        .story_items(&story)
        .unwrap()
        .into_iter()
        .find(|item| item.kind() == rdocx::StoryItemKind::Paragraph)
        .unwrap()
        .location()
        .clone();
    document
        .add_comment_on_text("body", 0, "Ada", None, "header note", None)
        .unwrap();
    import_header_comment_anchors(&mut document, story.part_name(), "header anchor");
    let path = workspace.path.join("header.docx");
    document.save(&path).unwrap();
    let output = cli(&["comment", "list", path_text(&path), "--json"]);
    assert_success(&output, "related comment list");
    let value: Value = serde_json::from_slice(&output.stdout).unwrap();
    assert_eq!(value["scope"], "all_stories");
    assert_eq!(value["comments"][0]["anchor_text"], "header anchor");
    for (boundary, run) in [("start", 0), ("end", 1)] {
        assert_eq!(
            value["comments"][0]["anchor"][boundary],
            json!({
                "story_kind": "header", "part_name": story.part_name(), "owner_index": story.owner_index(),
                "item_kind": "paragraph", "index_path": location.index_path(), "run_index": run,
                "direct_body_index": null,
            })
        );
    }
    let mut seed = Document::new();
    seed.add_paragraph("source");
    let id = seed
        .add_comment(
            rdocx::RunRange {
                start: rdocx::RunPosition {
                    body_index: 0,
                    run_index: 0,
                },
                end: rdocx::RunPosition {
                    body_index: 0,
                    run_index: 1,
                },
            },
            "Ada",
            None,
            "note",
        )
        .unwrap();
    let seed = seed.to_bytes().unwrap();
    for point in [true, false] {
        let mut package = oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(&seed)).unwrap();
        let mut main =
            String::from_utf8(package.get_part("/word/document.xml").unwrap().to_vec()).unwrap();
        for local in ["commentRangeStart", "commentRangeEnd"] {
            main = main.replace(&format!(r#"<w:{local} w:id="{id}"/>"#), "");
        }
        if !point {
            main = main.replace(&format!(r#"<w:commentReference w:id="{id}"/>"#), "");
        }
        package.set_part("/word/document.xml", main.into_bytes());
        let path = workspace
            .path
            .join(if point { "point.docx" } else { "orphan.docx" });
        package
            .write_to(&mut fs::File::create(&path).unwrap())
            .unwrap();
        let before = fs::read(&path).unwrap();
        let output = cli(&["comment", "list", path_text(&path), "--json"]);
        assert_success(&output, "point/orphan list");
        let value: Value = serde_json::from_slice(&output.stdout).unwrap();
        assert_eq!(value["comments"][0]["anchor"], Value::Null);
        assert_eq!(
            value["comments"][0]["anchor_text"],
            if point { json!("") } else { Value::Null }
        );
        assert_eq!(fs::read(&path).unwrap(), before);
    }
    // A range across table cells lists both cell endpoints. A comment whose
    // anchor cannot be read stays in the list with that comment's reason.
    let start = format!(r#"<w:commentRangeStart w:id="{id}"/>"#);
    let end =
        format!(r#"<w:commentRangeEnd w:id="{id}"/><w:r><w:commentReference w:id="{id}"/></w:r>"#);
    for (name, body) in [
        (
            "cells",
            format!(
                "<w:tbl><w:tr><w:tc><w:p>{start}<w:r><w:t>left</w:t></w:r></w:p></w:tc><w:tc><w:p><w:r><w:t>right</w:t></w:r>{end}</w:p></w:tc></w:tr></w:tbl><w:p/>"
            ),
        ),
        (
            "issue",
            format!(
                "<w:p>{start}<w:smartTag><w:r><w:t>wrapped</w:t></w:r></w:smartTag>{end}</w:p>"
            ),
        ),
    ] {
        let mut package = oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(&seed)).unwrap();
        let main =
            String::from_utf8(package.get_part("/word/document.xml").unwrap().to_vec()).unwrap();
        let head = main.find("<w:body>").unwrap() + "<w:body>".len();
        let main = format!(
            "{}{body}{}",
            &main[..head],
            &main[main.find("<w:sectPr").unwrap()..]
        );
        package.set_part("/word/document.xml", main.into_bytes());
        let path = workspace.path.join(format!("{name}.docx"));
        package
            .write_to(&mut fs::File::create(&path).unwrap())
            .unwrap();
        let output = cli(&["comment", "list", path_text(&path), "--json"]);
        assert_success(&output, name);
        let comment = &serde_json::from_slice::<Value>(&output.stdout).unwrap()["comments"][0];
        if name == "cells" {
            assert_eq!(comment["anchor_text"], "left\nright");
            assert_eq!(comment["anchor_issue"], Value::Null);
            for (boundary, owner, run) in [("start", 0, 0), ("end", 1, 1)] {
                assert_eq!(comment["anchor"][boundary]["story_kind"], "table_cell");
                assert_eq!(comment["anchor"][boundary]["owner_index"], owner);
                assert_eq!(comment["anchor"][boundary]["run_index"], run);
            }
        } else {
            assert_eq!(comment["anchor"], Value::Null);
            assert_eq!(comment["anchor_text"], Value::Null);
            assert!(
                comment["anchor_issue"]
                    .as_str()
                    .unwrap()
                    .contains(&format!("comment {id}"))
            );
        }
    }
}

#[test]
fn comment_move_outputs_reopen_with_unchanged_thread() {
    let workspace = TempWorkspace::new("comment-move");
    let input = workspace.path.join("input.docx");
    let output = workspace.path.join("output.docx");
    let mut document = Document::new();
    document.add_paragraph("SOURCE");
    document.add_paragraph("TARGET TARGET");
    let id = document
        .add_comment_on_text(
            "SOURCE",
            0,
            "Ada",
            Some("A"),
            "Review",
            Some("2026-10-08T12:00:00Z"),
        )
        .unwrap();
    document.reply_to(id, "Ben", "Reply").unwrap();
    document.resolve_comment(id, true).unwrap();
    document.save(&input).unwrap();
    let before = fs::read(&input).unwrap();
    let result = cli(&[
        "comment",
        "move",
        path_text(&input),
        &id.to_string(),
        "--text",
        "TARGET",
        "--occurrence",
        "1",
        "-o",
        path_text(&output),
        "--json",
    ]);
    assert_success(&result, "move root comment");
    let reopened = Document::open(&output).unwrap();
    assert_eq!(
        reopened.comment_anchor_text(id).unwrap().as_deref(),
        Some("TARGET")
    );
    assert_eq!(
        reopened.comment_anchor_text(id + 1).unwrap().as_deref(),
        Some("TARGET"),
        "CLI must move the existing reply with its root"
    );
    assert_eq!(reopened.comments().len(), 2);
    assert_eq!(reopened.comments()[0].id(), id);
    assert_eq!(reopened.comments()[0].resolved(), Some(true));
    assert_eq!(reopened.comments()[1].parent_id(), Some(id));
    assert_eq!(fs::read(&input).unwrap(), before);
}

#[test]
fn fx292_shared_reporter_move_survives_original_source_deletion() {
    let workspace = TempWorkspace::new("fx292-thread-move");
    let input = workspace.path.join("input.docx");
    let output = workspace.path.join("output.docx");
    let source = if let Some(path) = std::env::var_os("RDOCX_FX292_SHARED_INPUT") {
        fs::read(path).unwrap()
    } else {
        let mut document = Document::new();
        document.add_paragraph("Keep the bearing positions here.");
        document.add_paragraph("The bearing at pier 2 moved about 12 mm.");
        let root = document
            .add_comment_on_text("about 12 mm", 0, "R", None, "Which reference?", None)
            .unwrap();
        assert_eq!(
            document
                .reply_to(root, "A", "The 2019 survey marks.")
                .unwrap(),
            1
        );
        document.to_bytes().unwrap()
    };
    fs::write(&input, &source).unwrap();
    fs::write(&output, b"unchanged output sentinel").unwrap();
    let bad = cli(&[
        "comment",
        "move",
        path_text(&input),
        "999",
        "--text",
        "bearing positions",
        "-o",
        path_text(&output),
    ]);
    assert!(!bad.status.success());
    assert_eq!(
        std::str::from_utf8(&bad.stderr).unwrap().trim(),
        "Error: unknown comment 999"
    );
    assert_eq!(fs::read(&output).unwrap(), b"unchanged output sentinel");
    assert_eq!(fs::read(&input).unwrap(), source);
    // The positive publication uses a fresh target after the refusal proof.
    fs::remove_file(&output).unwrap();
    let result = cli(&[
        "comment",
        "move",
        path_text(&input),
        "0",
        "--text",
        "bearing positions",
        "-o",
        path_text(&output),
        "--json",
    ]);
    assert_success(&result, "move complete shared reporter thread");
    assert_eq!(fs::read(&input).unwrap(), source);
    let bytes = fs::read(&output).unwrap();
    let mut reopened = Document::from_bytes(&bytes).unwrap();
    assert_eq!(
        reopened.comment_anchor_text(0).unwrap().as_deref(),
        Some("bearing positions")
    );
    eprintln!(
        "F292 CLI root move and immutable input succeed, child={:?}",
        reopened.comment_anchor_text(1)
    );
    assert_eq!(
        reopened.comment_anchor_text(1).unwrap().as_deref(),
        Some("bearing positions"),
        "CLI shared-input child must follow root"
    );
    if let Some(path) = std::env::var_os("RDOCX_FX292_CLI_OUTPUT") {
        fs::write(path, &bytes).unwrap();
    }
    assert!(reopened.try_remove_content(1).unwrap());
    assert_eq!(
        reopened
            .comments()
            .iter()
            .map(|c| c.id())
            .collect::<Vec<_>>(),
        vec![0, 1]
    );
    assert_eq!(reopened.comments()[1].parent_id(), Some(0));
}

#[test]
fn whole_story_outputs_validate_without_comment_orphans() {
    let workspace = TempWorkspace::new("whole-story-ownership");
    let mut document = Document::new();
    document.add_paragraph("main retained");
    document.set_header("old header");
    let story = document
        .stories()
        .unwrap()
        .into_iter()
        .find(|s| s.kind() == rdocx::StoryKind::Header)
        .unwrap();
    let root = document
        .add_comment_on_text("main retained", 0, "Ada", None, "root", None)
        .unwrap();
    let reply = document.reply_to(root, "Ben", "reply").unwrap();
    document.reply_to(reply, "Cyd", "grandchild").unwrap();
    import_header_comment_anchors(&mut document, story.part_name(), "old header");
    let before = document.to_bytes().unwrap();
    document.try_set_header("new header").unwrap();
    let valid = workspace.path.join("valid.docx");
    document.save(&valid).unwrap();
    assert_success(
        &cli(&["validate", path_text(&valid)]),
        "whole-story cleanup validate",
    );
    let mut package = OpcPackage::from_reader(std::io::Cursor::new(before)).unwrap();
    package.set_part("/annotations/broken-ids.xml", b"<not-xml".to_vec());
    package.content_types.add_override(
        "/annotations/broken-ids.xml",
        "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml",
    );
    package.get_or_create_part_rels("/word/document.xml").add(
        "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds",
        "/annotations/broken-ids.xml",
    );
    let mut source = std::io::Cursor::new(Vec::new());
    package.write_to(&mut source).unwrap();
    let mut document = Document::from_bytes(source.get_ref()).unwrap();
    let before = document.to_bytes().unwrap();
    assert!(document.try_set_header("refused").is_err());
    assert_eq!(document.to_bytes().unwrap(), before);
    let refused = workspace.path.join("refused.docx");
    document.save(&refused).unwrap();
    let result = cli(&["validate", path_text(&refused)]);
    assert!(!result.status.success());
}

#[test]
fn fx195_font_directory_validation_precedes_publication() {
    let workspace = TempWorkspace::new("fx195-font-dir");
    let input = workspace.path.join("input.docx");
    let mut document = Document::new();
    document.add_paragraph("caller directory atomicity");
    document.save(&input).unwrap();
    let original = fs::read(&input).unwrap();
    let fonts = workspace.path.join("fonts");
    fs::create_dir(&fonts).unwrap();
    fs::write(fonts.join("bad.ttf"), b"not a font").unwrap();
    let output = workspace.path.join("out.png");
    for bad in [fonts.clone(), workspace.path.join("missing"), input.clone()] {
        for mode in ["convert", "render"] {
            fs::write(&output, b"sentinel").unwrap();
            let result = cli(&[
                mode,
                input.to_str().unwrap(),
                "--font-dir",
                bad.to_str().unwrap(),
                if mode == "convert" {
                    "--to"
                } else {
                    "--format"
                },
                "png",
                if mode == "render" {
                    "--output-dir"
                } else {
                    "--output"
                },
                output.to_str().unwrap(),
                "--force",
            ]);
            assert!(
                !result.status.success(),
                "{mode} accepted invalid font input"
            );
            assert!(
                String::from_utf8_lossy(&result.stderr).contains("font"),
                "font validation, not argument parsing: {}",
                String::from_utf8_lossy(&result.stderr)
            );
            assert_eq!(fs::read(&output).unwrap(), b"sentinel");
            assert_eq!(fs::read(&input).unwrap(), original);
        }
    }
    fs::remove_file(fonts.join("bad.ttf")).unwrap();
    fs::write(
        fonts.join("Carlito.ttf"),
        include_bytes!("../../oxml-layout/fonts/Carlito-Regular.ttf"),
    )
    .unwrap();
    let result = cli(&[
        "convert",
        input.to_str().unwrap(),
        "--font-dir",
        fonts.to_str().unwrap(),
        "--to",
        "png",
        "--output",
        output.to_str().unwrap(),
        "--force",
    ]);
    assert!(
        result.status.success(),
        "{}",
        String::from_utf8_lossy(&result.stderr)
    );
    assert!(fs::read(&output).unwrap().starts_with(b"\x89PNG\r\n\x1a\n"));
    assert_eq!(fs::read(&input).unwrap(), original);
}

fn fx195_caller_only_monospace() -> Vec<u8> {
    let mut bytes = include_bytes!("../../oxml-layout/fonts/LiberationMono-Regular.ttf").to_vec();
    for (from, to) in [
        (b"Liberation Mono".to_vec(), b"FX195CallerOnly".to_vec()),
        (
            "Liberation Mono"
                .encode_utf16()
                .flat_map(u16::to_be_bytes)
                .collect(),
            "FX195CallerOnly"
                .encode_utf16()
                .flat_map(u16::to_be_bytes)
                .collect(),
        ),
    ] {
        assert_eq!(from.len(), to.len());
        let mut count = 0;
        let mut position = 0;
        while let Some(relative) = bytes[position..]
            .windows(from.len())
            .position(|value| value == from)
        {
            let offset = position + relative;
            bytes[offset..offset + from.len()].copy_from_slice(&to);
            position = offset + from.len();
            count += 1;
        }
        assert!(count > 0);
    }
    assert!(
        oxml_layout::bundled_fonts::bundled_font_data()
            .iter()
            .all(|(name, data)| *name != "FX195CallerOnly" && *data != bytes)
    );
    bytes
}

#[test]
fn fx195_every_word_cli_entrypoint_uses_caller_only_face() {
    let workspace = TempWorkspace::new("fx195-caller-matrix");
    let input = workspace.path.join("caller.docx");
    let fonts = workspace.path.join("fonts");
    fs::create_dir(&fonts).unwrap();
    let bytes = fx195_caller_only_monospace();
    fs::write(fonts.join("FilenameAlias.ttf"), &bytes).unwrap();
    let mut document = Document::new();
    document
        .add_paragraph("")
        .add_run("iiiiWWWW caller matrix")
        .font("FX195CallerOnly");
    document.save(&input).unwrap();
    let before = fs::read(&input).unwrap();
    let refs = [("FilenameAlias", bytes.as_slice())];
    let layout = document
        .layout_with_fonts_and_bundled_fallback(&refs)
        .unwrap();
    assert!(
        layout
            .layout
            .fonts
            .iter()
            .any(|font| font.data.as_ref() == bytes.as_slice() && font.face_index == 0)
    );
    let ordinary = document.layout_deterministic().unwrap();
    assert_ne!(
        format!("{:?}", ordinary.layout.pages),
        format!("{:?}", layout.layout.pages)
    );
    let listed = cli(&[
        "layout",
        input.to_str().unwrap(),
        "--font-dir",
        fonts.to_str().unwrap(),
        "--json",
    ]);
    assert_success(&listed, "caller layout");
    let without = cli(&["layout", input.to_str().unwrap(), "--json"]);
    assert_success(&without, "ordinary layout");
    assert_ne!(
        listed.stdout, without.stdout,
        "layout must measure the caller face"
    );
    for format in ["pdf", "png", "jpeg", "tiff"] {
        let out = workspace.path.join(format!("converted.{format}"));
        let converted = cli(&[
            "convert",
            input.to_str().unwrap(),
            "--to",
            format,
            "--font-dir",
            fonts.to_str().unwrap(),
            "--dpi",
            "72",
            "--output",
            out.to_str().unwrap(),
        ]);
        assert_success(&converted, format);
        let expected = if format == "pdf" {
            oxml_pdf::render_to_pdf_checked(&layout.layout).unwrap()
        } else {
            let raster_format = match format {
                "png" => oxml_pdf::RasterFormat::Png {
                    transparent_background: false,
                },
                "jpeg" => oxml_pdf::RasterFormat::Jpeg { quality: 90 },
                _ => oxml_pdf::RasterFormat::Tiff,
            };
            match oxml_pdf::render_pages(
                &layout.layout,
                &[0],
                oxml_pdf::RasterOptions {
                    dpi: 72.0,
                    format: raster_format,
                },
            )
            .unwrap()
            {
                oxml_pdf::RasterOutput::SeparatePages(mut pages) => pages.remove(0),
                oxml_pdf::RasterOutput::MultiPageTiff(data) => data,
            }
        };
        assert_eq!(
            fs::read(&out).unwrap(),
            expected,
            "{format} selected caller paint"
        );
        if format != "pdf" {
            let directory = workspace.path.join(format!("render-{format}"));
            let rendered = cli(&[
                "render",
                input.to_str().unwrap(),
                "--format",
                format,
                "--font-dir",
                fonts.to_str().unwrap(),
                "--dpi",
                "72",
                "--pages",
                "1",
                "--output-dir",
                directory.to_str().unwrap(),
            ]);
            assert_success(&rendered, "caller render");
            let filename = match format {
                "tiff" => "caller.tiff",
                "jpeg" => "caller_page1.jpg",
                _ => "caller_page1.png",
            };
            assert_eq!(fs::read(directory.join(filename)).unwrap(), expected);
        }
    }
    let unsupported = workspace.path.join("no.html");
    let refused = cli(&[
        "convert",
        input.to_str().unwrap(),
        "--to",
        "html",
        "--font-dir",
        fonts.to_str().unwrap(),
        "--output",
        unsupported.to_str().unwrap(),
    ]);
    assert!(!refused.status.success());
    assert!(!unsupported.exists());
    let repeated = cli(&[
        "layout",
        input.to_str().unwrap(),
        "--font-dir",
        fonts.to_str().unwrap(),
        "--json",
    ]);
    assert_success(&repeated, "repeated layout");
    assert_eq!(repeated.stdout, listed.stdout);
    assert_eq!(fs::read(&input).unwrap(), before);
}

#[test]
fn word_replace_map_is_ordered_counted_and_atomic() {
    let temp = TempWorkspace::new("word-map");
    let input = temp.path.join("input.docx");
    let output = temp.path.join("output.docx");
    let map = temp.path.join("map.json");
    write_document(&input, &["A A"]);
    let before = fs::read(&input).unwrap();
    fs::write(&map, r#"[{"placeholder":"A","value":"B","expect":2},{"placeholder":"B","value":"C","expect":2}]"#).unwrap();
    let result = cli(&[
        "replace",
        path_text(&input),
        "--map",
        path_text(&map),
        "--output",
        path_text(&output),
        "--json",
    ]);
    assert_success(&result, "ordered map");
    let report: Value = serde_json::from_slice(&result.stdout).unwrap();
    assert_eq!(report["schema"], 1);
    assert_eq!(report["total_count"], 4);
    assert_eq!(
        Document::open(&output)
            .unwrap()
            .paragraph(0)
            .unwrap()
            .text(),
        "C C"
    );
    fs::remove_file(&output).unwrap();
    fs::write(&map, r#"[{"placeholder":"A","value":"B","expect":2},{"placeholder":"B","value":"C","expect":1}]"#).unwrap();
    let refused = cli(&[
        "replace",
        path_text(&input),
        "--map",
        path_text(&map),
        "--output",
        path_text(&output),
        "--json",
    ]);
    assert!(!refused.status.success());
    assert!(refused.stdout.is_empty());
    assert!(!output.exists());
    assert_eq!(fs::read(&input).unwrap(), before);
}

fn pixel_png() -> Vec<u8> {
    vec![
        137, 80, 78, 71, 13, 10, 26, 10, 0, 0, 0, 13, 73, 72, 68, 82, 0, 0, 0, 1, 0, 0, 0, 1, 8, 6,
        0, 0, 0, 31, 21, 196, 137, 0, 0, 0, 13, 73, 68, 65, 84, 8, 29, 99, 96, 96, 96, 248, 15, 0,
        1, 4, 1, 0, 30, 115, 156, 64, 0, 0, 0, 0, 73, 69, 78, 68, 174, 66, 96, 130,
    ]
}

fn json_stdout(output: &Output) -> Value {
    serde_json::from_slice(&output.stdout).expect("JSON standard output")
}

fn write_controls_document(path: &Path, controls: &[(&str, &str, &str)]) {
    write_document(path, &["seed"]);
    let body = controls
        .iter()
        .map(|(tag, properties, text)| {
            format!(
                r#"<w:sdt><w:sdtPr><w:tag w:val="{tag}"/>{properties}</w:sdtPr><w:sdtContent><w:p><w:r><w:t>{text}</w:t></w:r></w:p></w:sdtContent></w:sdt>"#
            )
        })
        .collect::<String>();
    let mut package =
        OpcPackage::from_reader(std::io::Cursor::new(fs::read(path).unwrap())).unwrap();
    package.set_part(
        "/word/document.xml",
        format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"><w:body>{body}<w:sectPr/></w:body></w:document>"#
        )
        .into_bytes(),
    );
    package.save(path).unwrap();
}

#[test]
fn fields_update_reports_general_and_layout_cache_results() {
    let temp = TempWorkspace::new("fields-update");
    let input = temp.path.join("fields.docx");
    let mut document = fixture_document(&[]);
    {
        let mut paragraph = document.add_paragraph("Page ");
        let mut run = paragraph.add_run("");
        run.add_field("PAGE", "9").unwrap();
        run.add_field("NUMPAGES", "9").unwrap();
        run.add_field(r#"DATE \@ "yyyy-MM-dd""#, "1999-01-01")
            .unwrap();
    }
    for _ in 0..2 {
        document
            .add_paragraph("Figure ")
            .add_run("")
            .add_field("SEQ Figure", "9")
            .unwrap();
    }
    for (instruction, stored) in [
        ("FILENAME", "old-name"),
        (r"FILENAME \p", "old-path"),
        ("UNSUPPORTED", "retained"),
    ] {
        document
            .add_paragraph("")
            .add_run("")
            .add_field(instruction, stored)
            .unwrap();
    }
    document.set_header("header seed");
    document.save(&input).unwrap();
    let mut package =
        OpcPackage::from_reader(std::io::Cursor::new(fs::read(&input).unwrap())).unwrap();
    let header_part = package
        .parts
        .keys()
        .find(|name| name.starts_with("/word/header") && name.ends_with(".xml"))
        .unwrap()
        .clone();
    let header_source = br#"<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:producer"><w:p><w:fldSimple w:instr="PAGE"><w:r><w:t>77</w:t></w:r></w:fldSimple><w:fldSimple w:instr="NUMPAGES"><w:r><w:t>88</w:t></w:r></w:fldSimple></w:p><v:keep value="opaque"/></w:hdr>"#;
    package.set_part(&header_part, header_source.to_vec());
    package.save(&input).unwrap();
    let input_before = fs::read(&input).unwrap();

    let output = temp.path.join("updated.docx");
    let result = cli(&[
        "fields",
        "update",
        path_text(&input),
        "--now",
        "2026-10-10T08:30:00",
        "-o",
        path_text(&output),
        "--json",
    ]);
    assert_success(&result, "fields update");
    let record = json_stdout(&result);
    assert_eq!(record["now"], "2026-10-10T08:30:00");
    assert_eq!(record["page_fields"], 1);
    assert_eq!(record["num_pages_fields"], 1);
    assert_eq!(record["ordinary_updated"], record["ordinary_fields"]);
    assert_eq!(
        record["total_updated"].as_u64().unwrap(),
        record["ordinary_updated"].as_u64().unwrap() + 2
    );
    assert!(
        record["saved_cache_scope"]
            .as_str()
            .unwrap()
            .contains("header-footer")
    );
    let evaluations = record["evaluations"].as_array().unwrap();
    assert_eq!(evaluations[0]["instruction"], "PAGE");
    assert_eq!(evaluations[0]["cached_result"], "9");
    assert_eq!(evaluations[0]["outcome"]["kind"], "deferred_pagination");
    assert_eq!(
        evaluations[2]["outcome"],
        serde_json::json!({"kind":"resolved","text":"2026-10-10"})
    );
    assert_eq!(evaluations[7]["outcome"]["kind"], "keep_stored");
    assert!(!record["diagnostics"].as_array().unwrap().is_empty());
    assert_eq!(
        Document::open(&output)
            .unwrap()
            .paragraph(0)
            .unwrap()
            .text(),
        "Page 112026-10-10"
    );

    let updated = Document::open(&output).unwrap();
    assert_eq!(updated.paragraph(1).unwrap().text(), "Figure 1");
    assert_eq!(updated.paragraph(2).unwrap().text(), "Figure 2");
    assert_eq!(updated.paragraph(3).unwrap().text(), "fields.docx");
    assert_eq!(
        updated.paragraph(4).unwrap().text(),
        fs::canonicalize(&input).unwrap().to_str().unwrap()
    );
    assert_eq!(updated.paragraph(5).unwrap().text(), "retained");
    let saved_package =
        OpcPackage::from_reader(std::io::Cursor::new(fs::read(&output).unwrap())).unwrap();
    let saved_header = std::str::from_utf8(saved_package.get_part(&header_part).unwrap()).unwrap();
    assert!(
        saved_header.contains(r#"w:instr="PAGE" w:dirty="1"><w:r><w:t>77</w:t>"#),
        "{saved_header}"
    );
    assert!(
        saved_header.contains(r#"w:instr="NUMPAGES" w:dirty="1"><w:r><w:t>88</w:t>"#),
        "{saved_header}"
    );
    assert!(
        saved_header.contains(r#"<v:keep value="opaque"/>"#),
        "{saved_header}"
    );
    let twice = temp.path.join("twice.docx");
    Document::open(&output).unwrap().save(&twice).unwrap();
    assert_eq!(
        Document::open(&twice).unwrap().paragraph(4).unwrap().text(),
        fs::canonicalize(&input).unwrap().to_str().unwrap()
    );
    assert_eq!(fs::read(&input).unwrap(), input_before);

    let clock = temp.path.join("clock.docx");
    let result = cli(&[
        "fields",
        "update",
        path_text(&input),
        "-o",
        path_text(&clock),
        "--json",
    ]);
    assert_success(&result, "fields update with the clock");
    assert!(json_stdout(&result)["now"].is_null());
    assert!(
        Document::open(&clock)
            .unwrap()
            .paragraph(0)
            .unwrap()
            .text()
            .ends_with("1999-01-01")
    );

    let invalid = cli(&[
        "fields",
        "update",
        path_text(&input),
        "--now",
        "2026-02-30T08:30:00",
        "-o",
        path_text(&temp.path.join("invalid.docx")),
    ]);
    assert_eq!(invalid.status.code(), Some(2));
    for (index, invalid_time) in [
        "2026-10-10",
        "2026-10-10T08:30",
        "2026-10-10T08:30:00.5",
        "2026-10-10T08:30:00Z",
        "2026-10-10T08:30:00+01:00",
        "2026-10-10t08:30:00",
        "2026-10-10T08:30:60",
        "2026-10-10T24:30:00",
    ]
    .iter()
    .enumerate()
    {
        let destination = temp.path.join(format!("refused-{index}.docx"));
        let result = cli(&[
            "fields",
            "update",
            path_text(&input),
            "--now",
            invalid_time,
            "-o",
            path_text(&destination),
        ]);
        assert_eq!(
            result.status.code(),
            Some(2),
            "{invalid_time}: {}",
            String::from_utf8_lossy(&result.stderr)
        );
        assert!(!destination.exists());
        assert_eq!(fs::read(&input).unwrap(), input_before);
    }
}

#[test]
fn word_regex_map_has_native_scope_and_capture_counts() {
    let temp = TempWorkspace::new("regex-map");
    let input = temp.path.join("in.docx");
    let output = temp.path.join("out.docx");
    let map = temp.path.join("map.json");
    write_document(&input, &["one12 two34"]);
    let before = fs::read(&input).unwrap();
    fs::write(
        &map,
        r#"[{"placeholder":"([a-z]+)([0-9]+)","value":"$2:$1","expect":2}]"#,
    )
    .unwrap();
    let result = cli(&[
        "replace",
        path_text(&input),
        "--map",
        path_text(&map),
        "--regex",
        "-o",
        path_text(&output),
        "--json",
    ]);
    assert_success(&result, "regex map");
    assert_eq!(
        Document::open(&output)
            .unwrap()
            .paragraph(0)
            .unwrap()
            .text(),
        "12:one 34:two"
    );
    fs::remove_file(&output).unwrap();
    fs::write(
        &map,
        r#"[{"placeholder":"one","value":"changed"},{"placeholder":"[","value":"x"}]"#,
    )
    .unwrap();
    let refused = cli(&[
        "replace",
        path_text(&input),
        "--map",
        path_text(&map),
        "--regex",
        "-o",
        path_text(&output),
    ]);
    assert!(!refused.status.success());
    assert!(!output.exists());
    assert_eq!(fs::read(input).unwrap(), before);
}

#[test]
fn fill_tag_updates_all_matching_controls_atomically() {
    let temp = TempWorkspace::new("fill-tag");
    let input = temp.path.join("in.docx");
    let output = temp.path.join("out.docx");
    write_controls_document(
        &input,
        &[
            ("client", "<w:text/>", "before"),
            ("client", "<w:text/>", "other"),
        ],
    );
    let before = fs::read(&input).unwrap();
    let result = cli(&[
        "fill",
        path_text(&input),
        "--tag",
        "client=A=B",
        "-o",
        path_text(&output),
        "--json",
    ]);
    assert_success(&result, "fill tag");
    assert_eq!(json_stdout(&result)["tags"][0]["count"], 2);
    assert!(
        Document::open(&output)
            .unwrap()
            .content_controls()
            .iter()
            .all(|c| c.text() == "A=B")
    );
    fs::remove_file(&output).unwrap();
    for tags in [["client=x", "missing=y"], ["client=x", "client=y"]] {
        let refused = cli(&[
            "fill",
            path_text(&input),
            "--tag",
            tags[0],
            "--tag",
            tags[1],
            "-o",
            path_text(&output),
        ]);
        assert!(!refused.status.success());
        assert!(!output.exists());
        assert_eq!(fs::read(&input).unwrap(), before);
    }
}

#[test]
fn word_meta_get_set_preserves_core_custom_types() {
    let temp = TempWorkspace::new("meta-types");
    let input = temp.path.join("in.docx");
    let output = temp.path.join("out.docx");
    write_document(&input, &["keep"]);
    let result = cli(&[
        "meta",
        "set",
        path_text(&input),
        "--title",
        "Changed",
        "--custom",
        "count=int:4",
        "--custom",
        "text=str:a:b=c",
        "--custom",
        "when=filetime:2024-02-29T12:00:00+01:00",
        "-o",
        path_text(&output),
        "--json",
    ]);
    assert_success(&result, "meta set");
    let doc = Document::open(&output).unwrap();
    assert_eq!(doc.title(), Some("Changed"));
    assert_eq!(
        doc.custom_property("count").unwrap().value,
        rdocx::CustomPropertyValue::I4(4)
    );
    assert_eq!(
        doc.custom_property("text").unwrap().value,
        rdocx::CustomPropertyValue::Lpwstr("a:b=c".into())
    );
    let report = cli(&["meta", "get", path_text(&output), "--json"]);
    assert_success(&report, "meta get");
    assert_eq!(json_stdout(&report)["custom"][0]["pid"], 2);
    fs::remove_file(&output).unwrap();
    let before = fs::read(&input).unwrap();
    for value in [
        "x=bool:1",
        "x=float:NaN",
        "x=filetime:2023-02-29T12:00:00Z",
        "x=empty:bad",
    ] {
        let refused = cli(&[
            "meta",
            "set",
            path_text(&input),
            "--custom",
            value,
            "-o",
            path_text(&output),
        ]);
        assert!(!refused.status.success());
        assert!(!output.exists());
        assert_eq!(fs::read(&input).unwrap(), before);
    }
}

#[test]
fn inspect_adds_pictures_and_public_counts_compatibly() {
    let temp = TempWorkspace::new("inspect-counts");
    let input = temp.path.join("in.docx");
    write_document(&input, &["one two"]);
    let result = cli(&["inspect", path_text(&input), "--json"]);
    assert_success(&result, "inspect counts");
    let json = json_stdout(&result);
    assert_eq!(json["schema"], 1);
    assert_eq!(json["paragraphs"], 1);
    assert_eq!(json["word_count"], 2);
    assert_eq!(json["character_count"], 7);
    assert_eq!(json["page_count"], 1);
    assert_eq!(json["count_scope"], "accepted-main-body");
    assert_eq!(json["pictures"], json!([]));
}

#[test]
fn images_extract_preserves_bytes_and_reports_story_owners() {
    let temp = TempWorkspace::new("extract-owners");
    let input = temp.path.join("in.docx");
    let dir = temp.path.join("images");
    let mut doc = fixture_document(&["before"]);
    let body = doc.stories().unwrap()[0].clone();
    doc.add_picture_with_options(
        &body,
        &pixel_png(),
        "../../evil.png",
        rdocx::PictureOptions {
            width: rdocx::Length::emu(914400),
            height: rdocx::Length::emu(457200),
            crop: None,
            anchor: None,
            name: None,
            description: None,
            title: None,
            decorative: false,
        },
    )
    .unwrap();
    doc.save(&input).unwrap();
    let result = cli(&[
        "images",
        "extract",
        path_text(&input),
        path_text(&dir),
        "--json",
    ]);
    assert_success(&result, "extract owners");
    let json = json_stdout(&result);
    assert_eq!(json["extracted_parts"], 1);
    assert_eq!(json["pictures"][0]["file"], "image-000001.png");
    assert_eq!(fs::read(dir.join("image-000001.png")).unwrap(), pixel_png());
    let again = cli(&["images", "extract", path_text(&input), path_text(&dir)]);
    assert!(!again.status.success());
    assert_eq!(fs::read(dir.join("image-000001.png")).unwrap(), pixel_png());
    let empty = temp.path.join("empty.docx");
    write_document(&empty, &["no image"]);
    let absent = temp.path.join("absent");
    let result = cli(&[
        "images",
        "extract",
        path_text(&empty),
        path_text(&absent),
        "--json",
    ]);
    assert_success(&result, "empty extraction");
    assert!(!absent.exists());
}

#[test]
fn fx204_shared_media_and_external_images_retain_physical_owner_identity() {
    let temp = TempWorkspace::new("shared-external");
    let input = temp.path.join("in.docx");
    let output = temp.path.join("images");
    let mut doc = fixture_document(&["body"]);
    doc.try_set_header("header").unwrap();
    for kind in [rdocx::StoryKind::Body, rdocx::StoryKind::Header] {
        let story = doc
            .stories()
            .unwrap()
            .into_iter()
            .find(|s| s.kind() == kind)
            .unwrap();
        doc.add_picture_with_options(
            &story,
            &pixel_png(),
            "picture.png",
            rdocx::PictureOptions {
                width: rdocx::Length::emu(914400),
                height: rdocx::Length::emu(457200),
                crop: None,
                anchor: None,
                name: None,
                description: None,
                title: None,
                decorative: false,
            },
        )
        .unwrap();
    }
    doc.save(&input).unwrap();
    let pictures = doc.pictures().unwrap();
    assert_eq!(pictures.len(), 2);
    let body = pictures
        .iter()
        .find(|p| p.location.story().kind() == rdocx::StoryKind::Body)
        .unwrap();
    let header = pictures
        .iter()
        .find(|p| p.location.story().kind() == rdocx::StoryKind::Header)
        .unwrap();
    let media = body.media_part_name.clone().unwrap();
    let mut package =
        OpcPackage::from_reader(std::io::Cursor::new(fs::read(&input).unwrap())).unwrap();
    package
        .get_or_create_part_rels(header.location.story().part_name())
        .items
        .iter_mut()
        .find(|r| r.id == header.relationship_id)
        .unwrap()
        .target = media.to_ascii_uppercase();
    package.save(&input).unwrap();
    let before = fs::read(&input).unwrap();
    let result = cli(&[
        "images",
        "extract",
        path_text(&input),
        path_text(&output),
        "--json",
    ]);
    assert_success(&result, "shared image owners");
    let report = json_stdout(&result);
    assert_eq!(report["extracted_parts"], 1);
    assert_eq!(report["pictures"].as_array().unwrap().len(), 2);
    assert_eq!(report["pictures"][0]["file"], report["pictures"][1]["file"]);
    assert_ne!(
        report["pictures"][0]["story"]["part_name"],
        report["pictures"][1]["story"]["part_name"]
    );
    assert_eq!(fs::read(&input).unwrap(), before);
    let external = temp.path.join("external.docx");
    let xml = String::from_utf8(
        package
            .get_part(body.location.story().part_name())
            .unwrap()
            .to_vec(),
    )
    .unwrap()
    .replace(
        &format!("r:embed=\"{}\"", body.relationship_id),
        &format!("r:link=\"{}\"", body.relationship_id),
    );
    package.set_part(body.location.story().part_name(), xml.into_bytes());
    let relationship = package
        .get_or_create_part_rels(body.location.story().part_name())
        .items
        .iter_mut()
        .find(|r| r.id == body.relationship_id)
        .unwrap();
    relationship.target = "https://example.invalid/never-fetched.png".into();
    relationship.target_mode = Some("External".into());
    package.save(&external).unwrap();
    let external_dir = temp.path.join("external-images");
    let result = cli(&[
        "images",
        "extract",
        path_text(&external),
        path_text(&external_dir),
        "--json",
    ]);
    assert_success(&result, "external image inventory");
    let report = json_stdout(&result);
    assert_eq!(report["pictures"][0]["status"], "external");
    assert!(report["pictures"][0]["file"].is_null());
    assert_eq!(
        report["pictures"][0]["url"],
        "https://example.invalid/never-fetched.png"
    );
    assert_eq!(report["extracted_parts"], 1);
    let mut reopened = Document::open(&external).unwrap();
    let linked = reopened
        .pictures()
        .unwrap()
        .into_iter()
        .find(|p| p.external_url.is_some())
        .unwrap();
    let before = reopened.to_bytes().unwrap();
    assert!(
        reopened
            .set_picture_size_at(&linked, rdocx::Length::emu(2), rdocx::Length::emu(2))
            .is_err()
    );
    assert_eq!(reopened.to_bytes().unwrap(), before);
}

#[test]
fn fx204_empty_maps_and_hostile_maps_preserve_input_and_outputs() {
    let temp = TempWorkspace::new("map-refusals");
    let input = temp.path.join("in.docx");
    let output = temp.path.join("out.docx");
    let map = temp.path.join("map.json");
    write_document(&input, &["A"]);
    let before = fs::read(&input).unwrap();
    fs::write(&map, "[]").unwrap();
    let result = cli(&[
        "replace",
        path_text(&input),
        "--map",
        path_text(&map),
        "-o",
        path_text(&output),
        "--json",
    ]);
    assert_success(&result, "empty map");
    assert_eq!(json_stdout(&result)["pairs"], json!([]));
    assert_eq!(
        Document::open(&output)
            .unwrap()
            .paragraph(0)
            .unwrap()
            .text(),
        "A"
    );
    fs::remove_file(&output).unwrap();
    for value in [
        r#"[{"placeholder":"A","value":"B","expect":true}]"#,
        r#"[{"placeholder":"A","value":"B","unknown":0}]"#,
        r#"[{"placeholder":"A","value":"B"},{"placeholder":"B","value":"\u0000"}]"#,
    ] {
        fs::write(&map, value).unwrap();
        let result = cli(&[
            "replace",
            path_text(&input),
            "--map",
            path_text(&map),
            "-o",
            path_text(&output),
            "--json",
        ]);
        assert!(!result.status.success());
        assert!(result.stdout.is_empty());
        assert!(!output.exists());
        assert_eq!(fs::read(&input).unwrap(), before);
    }
}

#[test]
fn every_new_command_has_help_and_reference_contract() {
    for args in [
        &["replace", "--help"][..],
        &["fields", "update", "--help"],
        &["images", "extract", "--help"],
        &["meta", "set", "--help"],
        &["fill", "--help"],
    ] {
        let result = cli(args);
        assert_success(&result, "command help");
        assert!(!result.stdout.is_empty());
    }
    let replace = cli(&["replace", "--help"]);
    let help = String::from_utf8(replace.stdout).unwrap();
    for flag in ["--map", "--regex", "--expect", "--json"] {
        assert!(help.contains(flag));
    }
    let image_help = cli(&["images", "extract", "--help"]);
    assert!(
        !String::from_utf8(image_help.stdout)
            .unwrap()
            .contains("--force")
    );
}

#[test]
fn new_mutations_reject_input_aliases_and_output_collisions() {
    let temp = TempWorkspace::new("new-output-refusal");
    let input = temp.path.join("in.docx");
    let output = temp.path.join("out.docx");
    write_document(&input, &["A"]);
    let before = fs::read(&input).unwrap();
    let alias = temp.path.join("hardlink.docx");
    fs::hard_link(&input, &alias).unwrap();
    for path in [&input, &alias] {
        for args in [
            vec![
                "replace",
                path_text(&input),
                "-p",
                "A",
                "-v",
                "B",
                "-o",
                path_text(path),
            ],
            vec!["fields", "update", path_text(&input), "-o", path_text(path)],
            vec![
                "meta",
                "set",
                path_text(&input),
                "--title",
                "B",
                "-o",
                path_text(path),
            ],
        ] {
            let result = cli(&args);
            assert!(!result.status.success());
            assert_eq!(fs::read(&input).unwrap(), before);
        }
    }
    fs::write(&output, b"keep").unwrap();
    let result = cli(&[
        "meta",
        "set",
        path_text(&input),
        "--title",
        "B",
        "-o",
        path_text(&output),
    ]);
    assert!(!result.status.success());
    assert_eq!(fs::read(output).unwrap(), b"keep");
}

#[test]
fn fx217_cli_html_markdown_template_local_images_and_atomic_refusal() {
    let ws = TempWorkspace::new("fx217-import");
    let image = pixel_png();
    fs::write(ws.path.join("face name.png"), &image).unwrap();
    let mut template = Document::new();
    template.add_paragraph("Discard template");
    let template_path = ws.path.join("template.docx");
    template.save(&template_path).unwrap();
    for (extension, body) in [
        (
            "html",
            r#"<h1>Title</h1><p><img src="face%20name.png" alt="specimen"></p>"#,
        ),
        ("md", "# Title\n\n![specimen](face%20name.png)\n"),
    ] {
        let source = ws.path.join(format!("source.{extension}"));
        let output = ws.path.join(format!("result-{extension}.docx"));
        fs::write(&source, body).unwrap();
        let result = cli(&[
            "convert",
            source.to_str().unwrap(),
            "-o",
            output.to_str().unwrap(),
            "--template",
            template_path.to_str().unwrap(),
        ]);
        assert!(
            result.status.success(),
            "{}",
            String::from_utf8_lossy(&result.stderr)
        );
        let document = Document::open(&output).unwrap();
        assert_eq!(document.paragraph(0).unwrap().text(), "Title");
        assert!(!document.text().contains("Discard template"));
        assert_eq!(document.pictures().unwrap().len(), 1);
        assert_eq!(document.pictures().unwrap()[0].bytes, image);
        let before = fs::read(&output).unwrap();
        let collision = cli(&[
            "convert",
            source.to_str().unwrap(),
            "--to",
            "docx",
            "-o",
            output.to_str().unwrap(),
        ]);
        assert!(!collision.status.success());
        assert_eq!(fs::read(&output).unwrap(), before);
        assert_eq!(fs::read(&source).unwrap(), body.as_bytes());
        for flags in [
            &["--dpi", "150"][..],
            &["--quality", "90"],
            &["--revision-view", "accepted"],
            &["--transparent"],
        ] {
            let refused = ws.path.join("refused.docx");
            let mut args = vec![
                "convert",
                source.to_str().unwrap(),
                "-o",
                refused.to_str().unwrap(),
            ];
            args.extend_from_slice(flags);
            assert!(!cli(&args).status.success());
            assert!(!refused.exists());
        }
        let aliases = cli(&[
            "convert",
            source.to_str().unwrap(),
            "-o",
            source.to_str().unwrap(),
            "--force",
        ]);
        assert!(!aliases.status.success());
        assert_eq!(fs::read(&source).unwrap(), body.as_bytes());
        let unsafe_input = ws.path.join(format!("unsafe.{extension}"));
        fs::write(
            &unsafe_input,
            if extension == "md" {
                "![unsafe](../face.png)"
            } else {
                r#"<img src="../face.png">"#
            },
        )
        .unwrap();
        let refused = ws.path.join("unsafe.docx");
        assert!(
            !cli(&[
                "convert",
                unsafe_input.to_str().unwrap(),
                "-o",
                refused.to_str().unwrap()
            ])
            .status
            .success()
        );
        assert!(!refused.exists());
    }
    assert!(
        Document::open(&template_path)
            .unwrap()
            .text()
            .contains("Discard template")
    );
}

#[test]
fn fx217_cli_local_resources_are_bounded_and_owned() {
    let ws = TempWorkspace::new("fx217-resource-bounds");
    for (name, body) in [
        ("encoding", r#"<img src="bad%ZZ.png">"#),
        (
            "network",
            r#"<img src="https://example.invalid/image.png">"#,
        ),
    ] {
        let input = ws.path.join(format!("{name}.html"));
        let output = ws.path.join(format!("{name}.docx"));
        fs::write(&input, body).unwrap();
        assert!(
            !cli(&[
                "convert",
                input.to_str().unwrap(),
                "-o",
                output.to_str().unwrap()
            ])
            .status
            .success()
        );
        assert!(!output.exists());
        assert_eq!(fs::read_to_string(&input).unwrap(), body);
    }
    let missing = ws.path.join("missing.html");
    let output = ws.path.join("missing.docx");
    fs::write(&missing, r#"<p>Kept</p><img src="missing.png">"#).unwrap();
    let result = cli(&[
        "convert",
        missing.to_str().unwrap(),
        "-o",
        output.to_str().unwrap(),
    ]);
    assert!(
        result.status.success(),
        "{}",
        String::from_utf8_lossy(&result.stderr)
    );
    assert!(!result.stderr.is_empty());
    let document = Document::open(&output).unwrap();
    assert!(document.text().contains("Kept"));
    assert!(document.pictures().unwrap().is_empty());
    let large = ws.path.join("large.html");
    fs::File::create(&large)
        .unwrap()
        .set_len(64 * 1024 * 1024 + 1)
        .unwrap();
    let refused = ws.path.join("large.docx");
    assert!(
        !cli(&[
            "convert",
            large.to_str().unwrap(),
            "-o",
            refused.to_str().unwrap()
        ])
        .status
        .success()
    );
    assert!(!refused.exists());
    #[cfg(unix)]
    {
        let outside = TempWorkspace::new("fx217-outside-image");
        let image = outside.path.join("outside.png");
        fs::write(&image, pixel_png()).unwrap();
        std::os::unix::fs::symlink(&image, ws.path.join("escape.png")).unwrap();
        let input = ws.path.join("escape.html");
        let output = ws.path.join("escape.docx");
        fs::write(&input, r#"<img src="escape.png">"#).unwrap();
        assert!(
            !cli(&[
                "convert",
                input.to_str().unwrap(),
                "-o",
                output.to_str().unwrap()
            ])
            .status
            .success()
        );
        assert!(!output.exists());
    }
}

#[test]
fn fx220_cli_fonts_embed_all_faces_list_actual_parts_and_remove() {
    let workspace = TempWorkspace::new("fx220-faces");
    let source = workspace.path.join("source.docx");
    Document::new().save(&source).unwrap();
    let original = fs::read(&source).unwrap();
    let font = workspace.path.join("font.ttf");
    let data = include_bytes!("../../oxml-layout/fonts/Gelasio-Regular.ttf");
    fs::write(&font, data).unwrap();
    let mut current = source.clone();
    for (index, kind) in ["regular", "bold", "italic", "bold-italic"]
        .iter()
        .enumerate()
    {
        let output = workspace.path.join(format!("face{index}.docx"));
        let mut args = vec![
            "font",
            "embed",
            current.to_str().unwrap(),
            "--name",
            "FX220 CLI",
            "--font",
            font.to_str().unwrap(),
            "--kind",
            kind,
            "--license-authorized",
            "--license-identity",
            "OFL-1.1",
            "--output",
            output.to_str().unwrap(),
            "--json",
        ];
        if index == 0 {
            args.extend([
                "--font-key",
                "{01234567-89AB-CDEF-0123-456789ABCDEF}",
                "--subsetted",
            ]);
        }
        let result = cli(&args);
        assert!(
            result.status.success(),
            "{}",
            String::from_utf8_lossy(&result.stderr)
        );
        let record: serde_json::Value = serde_json::from_slice(&result.stdout).unwrap();
        assert_eq!(record["schema"], 1);
        current = output;
    }
    let result = cli(&["font", "list", current.to_str().unwrap(), "--json"]);
    assert!(
        result.status.success(),
        "{}",
        String::from_utf8_lossy(&result.stderr)
    );
    let record: serde_json::Value = serde_json::from_slice(&result.stdout).unwrap();
    assert_eq!(record["schema"], 1);
    let entry = record["fonts"]
        .as_array()
        .unwrap()
        .iter()
        .find(|font| font["name"] == "FX220 CLI")
        .unwrap();
    let faces = entry["faces"].as_array().unwrap();
    assert_eq!(faces.len(), 4);
    assert_eq!(
        faces[0]["font_key"],
        "{01234567-89AB-CDEF-0123-456789ABCDEF}"
    );
    assert_eq!(faces[0]["subsetted"], true);
    assert_eq!(faces[1]["font_key"], rdocx::derive_font_key(data).unwrap());
    let package = OpcPackage::open(&current).unwrap();
    for (face, kind) in faces
        .iter()
        .zip(["regular", "bold", "italic", "bold-italic"])
    {
        assert_eq!(face["kind"], kind);
        assert_eq!(face["format"], "odttf");
        let body = package
            .get_part(face["part_name"].as_str().unwrap())
            .unwrap();
        assert_eq!(face["stored_len"].as_u64().unwrap() as usize, body.len());
        assert_eq!(face["decoded_len"].as_u64().unwrap() as usize, data.len());
    }
    let native = Document::open(&current).unwrap();
    let native_fonts = native.try_fonts().unwrap();
    let index = native_fonts
        .iter()
        .position(|font| font.name == "FX220 CLI")
        .unwrap();
    assert!(
        native_fonts[index]
            .embedded_fonts
            .iter()
            .all(|face| face.data == data)
    );
    let (part, length) = native.font_part_metadata(index, 0).unwrap();
    assert_eq!(part, faces[0]["part_name"].as_str().unwrap());
    assert_eq!(length, data.len());
    assert!(native.font_part_metadata(index, 4).is_err());
    assert!(native.font_part_metadata(usize::MAX, 0).is_err());
    let removed = workspace.path.join("removed.docx");
    let result = cli(&[
        "font",
        "remove",
        current.to_str().unwrap(),
        "--name",
        "FX220 CLI",
        "--kind",
        "bold",
        "--output",
        removed.to_str().unwrap(),
        "--json",
    ]);
    assert!(
        result.status.success(),
        "{}",
        String::from_utf8_lossy(&result.stderr)
    );
    let record: serde_json::Value = serde_json::from_slice(&result.stdout).unwrap();
    assert_eq!(record["removed"], true);
    let result = cli(&["font", "list", removed.to_str().unwrap(), "--json"]);
    let record: serde_json::Value = serde_json::from_slice(&result.stdout).unwrap();
    let entry = record["fonts"]
        .as_array()
        .unwrap()
        .iter()
        .find(|font| font["name"] == "FX220 CLI")
        .unwrap();
    assert_eq!(entry["faces"].as_array().unwrap().len(), 3);
    let all_removed = workspace.path.join("all-removed.docx");
    let result = cli(&[
        "font",
        "remove",
        removed.to_str().unwrap(),
        "--name",
        "FX220 CLI",
        "--output",
        all_removed.to_str().unwrap(),
        "--json",
    ]);
    assert!(result.status.success());
    let result = cli(&["font", "list", all_removed.to_str().unwrap(), "--json"]);
    let record: serde_json::Value = serde_json::from_slice(&result.stdout).unwrap();
    assert!(
        record["fonts"]
            .as_array()
            .unwrap()
            .iter()
            .all(|font| font["name"] != "FX220 CLI")
    );
    assert_eq!(fs::read(&source).unwrap(), original);
    assert_eq!(fs::read(&font).unwrap(), data);
}

#[test]
fn fx220_cli_font_settings_keep_absence_and_false_distinct() {
    let workspace = TempWorkspace::new("fx220-settings");
    let source = workspace.path.join("source.docx");
    Document::new().save(&source).unwrap();
    let original = fs::read(&source).unwrap();
    let mut current = source.clone();
    for (index, setting) in ["true", "false", "none"].iter().enumerate() {
        let output = workspace.path.join(format!("settings{index}.docx"));
        let result = cli(&[
            "font",
            "settings",
            current.to_str().unwrap(),
            "--embed-true-type-fonts",
            setting,
            "--embed-system-fonts",
            setting,
            "--save-subset-fonts",
            setting,
            "--output",
            output.to_str().unwrap(),
            "--json",
        ]);
        assert!(
            result.status.success(),
            "{}",
            String::from_utf8_lossy(&result.stderr)
        );
        let record: serde_json::Value = serde_json::from_slice(&result.stdout).unwrap();
        let expected = match *setting {
            "true" => json!(true),
            "false" => json!(false),
            _ => serde_json::Value::Null,
        };
        assert_eq!(record["settings"]["embed_true_type_fonts"], expected);
        assert_eq!(record["settings"]["save_subset_fonts"], expected);
        assert_eq!(record["settings"]["embed_system_fonts"], expected);
        let reread = cli(&["font", "settings", output.to_str().unwrap(), "--json"]);
        assert!(reread.status.success());
        let reread: serde_json::Value = serde_json::from_slice(&reread.stdout).unwrap();
        assert_eq!(reread["settings"], record["settings"]);
        current = output;
    }
    for args in [
        vec!["--embed-true-type-fonts", "false"],
        vec!["--output", current.to_str().unwrap()],
    ] {
        let result = cli(&[&["font", "settings", source.to_str().unwrap()][..], &args].concat());
        assert!(!result.status.success());
    }
    assert_eq!(fs::read(&source).unwrap(), original);
}

#[test]
fn fx251_font_existing_output_diagnostic_has_no_unavailable_force() {
    let workspace = TempWorkspace::new("fx251-font-collision");
    let source = workspace.path.join("source.docx");
    Document::new().save(&source).unwrap();
    let font = workspace.path.join("font.ttf");
    fs::write(
        &font,
        include_bytes!("../../oxml-layout/fonts/Caladea-Regular.ttf"),
    )
    .unwrap();
    let output = workspace.path.join("existing.docx");
    fs::write(&output, b"retain existing output").unwrap();
    let before_source = fs::read(&source).unwrap();
    let before_font = fs::read(&font).unwrap();
    let commands = [
        vec![
            "font",
            "embed",
            path_text(&source),
            "--name",
            "Licensed",
            "--font",
            path_text(&font),
            "--license-authorized",
            "--license-identity",
            "Apache-2.0: Caladea",
        ],
        vec!["font", "remove", path_text(&source), "--name", "Licensed"],
        vec![
            "font",
            "settings",
            path_text(&source),
            "--embed-true-type-fonts",
            "true",
        ],
    ];
    for command in &commands {
        for collision in [&output, &source] {
            let result = cli(&[&command[..], &["--output", path_text(collision)]].concat());
            assert!(!result.status.success());
            let error = String::from_utf8_lossy(&result.stderr);
            assert!(!error.contains("--force"), "{error}");
            assert_eq!(fs::read(&output).unwrap(), b"retain existing output");
            assert_eq!(fs::read(&source).unwrap(), before_source);
        }
    }
    let result = cli(&[&commands[0][..], &["--output", path_text(&font)]].concat());
    assert!(!result.status.success());
    assert!(!String::from_utf8_lossy(&result.stderr).contains("--force"));
    assert_eq!(fs::read(&font).unwrap(), before_font);
    #[cfg(unix)]
    {
        let doc_symlink = workspace.path.join("document-symlink.docx");
        let doc_hardlink = workspace.path.join("document-hardlink.docx");
        let font_symlink = workspace.path.join("font-symlink.docx");
        let font_hardlink = workspace.path.join("font-hardlink.docx");
        std::os::unix::fs::symlink(&source, &doc_symlink).unwrap();
        fs::hard_link(&source, &doc_hardlink).unwrap();
        std::os::unix::fs::symlink(&font, &font_symlink).unwrap();
        fs::hard_link(&font, &font_hardlink).unwrap();
        for command in &commands {
            for collision in [&doc_symlink, &doc_hardlink] {
                let result = cli(&[&command[..], &["--output", path_text(collision)]].concat());
                assert!(!result.status.success());
                assert!(!String::from_utf8_lossy(&result.stderr).contains("--force"));
            }
        }
        for collision in [&font_symlink, &font_hardlink] {
            let result = cli(&[&commands[0][..], &["--output", path_text(collision)]].concat());
            assert!(!result.status.success());
            assert!(!String::from_utf8_lossy(&result.stderr).contains("--force"));
        }
        assert_eq!(fs::read(&source).unwrap(), before_source);
        assert_eq!(fs::read(&font).unwrap(), before_font);
    }
    assert!(fs::read_dir(&workspace.path).unwrap().all(|entry| {
        !entry
            .unwrap()
            .file_name()
            .to_string_lossy()
            .ends_with(".tmp")
    }));
}

#[test]
fn fx220_cli_font_refusals_preserve_inputs_and_existing_outputs() {
    let workspace = TempWorkspace::new("fx220-refusals");
    let source = workspace.path.join("source.docx");
    Document::new().save(&source).unwrap();
    let original = fs::read(&source).unwrap();
    let font = workspace.path.join("font.ttf");
    let data = include_bytes!("../../oxml-layout/fonts/Gelasio-Regular.ttf");
    fs::write(&font, data).unwrap();
    let output = workspace.path.join("output.docx");
    let common = [
        "font",
        "embed",
        source.to_str().unwrap(),
        "--name",
        "FX220 CLI",
        "--font",
        font.to_str().unwrap(),
    ];
    for extra in [
        vec!["--license-identity", "OFL-1.1"],
        vec!["--license-authorized", "--license-identity", " "],
        vec![
            "--license-authorized",
            "--license-identity",
            "OFL-1.1",
            "--kind",
            "invalid",
        ],
        vec![
            "--license-authorized",
            "--license-identity",
            "OFL-1.1",
            "--font-key",
            "invalid",
        ],
    ] {
        let result = cli(&[&common[..], &extra, &["--output", output.to_str().unwrap()]].concat());
        assert!(!result.status.success());
        assert!(!output.exists());
    }
    let license = ["--license-authorized", "--license-identity", "OFL-1.1"];
    for collision in [&source, &font, &output] {
        if collision == &output {
            fs::write(collision, b"keep existing output").unwrap();
        }
        let before = fs::read(collision).unwrap();
        let result = cli(&[
            &common[..],
            &license,
            &["--output", collision.to_str().unwrap()],
        ]
        .concat());
        assert!(!result.status.success());
        assert_eq!(fs::read(collision).unwrap(), before);
    }
    let invalid = workspace.path.join("invalid.ttf");
    fs::write(&invalid, b"not a font").unwrap();
    let oversized = workspace.path.join("oversized.ttf");
    fs::File::create(&oversized)
        .unwrap()
        .set_len(64 * 1024 * 1024 + 1)
        .unwrap();
    let absent_output = workspace.path.join("absent.docx");
    for bad_font in [&invalid, &oversized, &workspace.path] {
        let result = cli(&[
            "font",
            "embed",
            source.to_str().unwrap(),
            "--name",
            "FX220 CLI",
            "--font",
            bad_font.to_str().unwrap(),
            "--license-authorized",
            "--license-identity",
            "OFL-1.1",
            "--output",
            absent_output.to_str().unwrap(),
        ]);
        assert!(!result.status.success());
        assert!(!absent_output.exists());
    }
    #[cfg(unix)]
    {
        let alias = workspace.path.join("source-alias.docx");
        std::os::unix::fs::symlink(&source, &alias).unwrap();
        let hard_alias = workspace.path.join("font-hard-alias.docx");
        fs::hard_link(&font, &hard_alias).unwrap();
        for collision in [&alias, &hard_alias] {
            let result = cli(&[
                &common[..],
                &license,
                &["--output", collision.to_str().unwrap()],
            ]
            .concat());
            assert!(!result.status.success());
        }
    }
    assert_eq!(fs::read(&source).unwrap(), original);
    assert_eq!(fs::read(&font).unwrap(), data);
    assert!(fs::read_dir(&workspace.path).unwrap().all(|entry| {
        !entry
            .unwrap()
            .file_name()
            .to_string_lossy()
            .ends_with(".tmp")
    }));
    let help = cli(&["font", "embed", "--help"]);
    assert!(help.status.success());
    let help = String::from_utf8(help.stdout).unwrap();
    for flag in [
        "--license-authorized",
        "--license-identity",
        "--font",
        "--kind",
        "--output",
    ] {
        assert!(help.contains(flag));
    }
}

#[test]
fn fx231_cli_word_html_whitespace_roundtrip() {
    let ws = TempWorkspace::new("fx231-html");
    let source = ws.path.join("input.html");
    let output = ws.path.join("output.docx");
    fs::write(
        &source,
        "<p>a <b>b </b> c&nbsp;&nbsp;d</p><p><a href='https://example.test/'>x </a><i> </i> y</p>",
    )
    .unwrap();
    let result = cli(&[
        "convert",
        source.to_str().unwrap(),
        "-o",
        output.to_str().unwrap(),
    ]);
    assert_success(&result, "HTML whitespace import");
    let document = Document::open(&output).unwrap();
    let paragraph = document.paragraph(0).unwrap();
    assert_eq!(
        paragraph
            .runs()
            .map(|run| (run.text(), run.is_bold()))
            .collect::<Vec<_>>(),
        [
            ("a ".to_owned(), false),
            ("b ".to_owned(), true),
            ("c\u{a0}\u{a0}d".to_owned(), false)
        ]
    );
    assert_eq!(document.paragraph(1).unwrap().text(), "x y");
    let links = document.links();
    assert_eq!(links.len(), 1);
    assert_eq!(links[0].text, "x ");
    assert_eq!(links[0].url.as_deref(), Some("https://example.test/"));
}

fn fx241_legacy(name: &str, maximum: usize) -> String {
    format!(
        r#"<w:p><w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="{name}"/><w:enabled/><w:calcOnExit w:val="0"/><w:textInput><w:default w:val="old"/><w:maxLength w:val="{maximum}"/></w:textInput></w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMTEXT </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>old</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#
    )
}

fn fx241_control(tag: &str, properties: &str, contents: &str) -> String {
    format!(
        r#"<w:sdt><w:sdtPr><w:tag w:val="{tag}"/>{properties}</w:sdtPr><w:sdtContent>{contents}</w:sdtContent></w:sdt>"#
    )
}

fn fx241_template(path: &Path, body: &str) {
    write_document(path, &["seed"]);
    let mut package = OpcPackage::open(path).unwrap();
    package.set_part("/word/document.xml", format!(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:p="urn:producer"><w:body>{body}<w:sectPr/></w:body></w:document>"#).into_bytes());
    package.set_part("/customXml/opaque.xml", b"<opaque exact='yes'/>".to_vec());
    package.save(path).unwrap();
}

fn fx241_fill(input: &Path, values: &Path, output: &Path) -> Output {
    cli(&[
        "fill",
        path_text(input),
        "--values",
        path_text(values),
        "-o",
        path_text(output),
        "--json",
    ])
}

#[test]
fn fx241_cli_fill_five_kinds_preserves_order_source_and_old_tag_contract() {
    let temp = TempWorkspace::new("fx241-five");
    let input = temp.path.join("input.docx");
    let output = temp.path.join("output.docx");
    let values = temp.path.join("values.json");
    let text = "<w:p><w:r><w:t>old</w:t></w:r></w:p>";
    let body = [fx241_control("plain", r#"<w:alias w:val="Plain alias"/><w:text/>"#, text),
        fx241_control("check", r#"<w14:checkbox><w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>"#, text),
        fx241_control("choice", r#"<w:dropDownList w:lastValue="one"><w:listItem w:displayText="One" w:value="one"/><w:listItem w:displayText="Two" w:value="two"/></w:dropDownList>"#, text),
        fx241_control("date", r#"<w:date w:fullDate="2026-09-15T00:00:00Z"><w:dateFormat w:val="yyyy-MM-dd"/></w:date>"#, text), fx241_legacy("legacy", 40)].concat();
    fx241_template(&input, &body);
    let before = fs::read(&input).unwrap();
    fs::write(&values, r#"{"legacy":"filled","Plain alias":"Ada","check":true,"choice":"two","date":"2026-10-16"}"#).unwrap();
    let result = fx241_fill(&input, &values, &output);
    assert_success(&result, "five-kind values");
    let report = json_stdout(&result);
    let rows = report["assignments"].as_array().unwrap();
    assert_eq!(
        rows.iter()
            .map(|x| x["key"].as_str().unwrap())
            .collect::<Vec<_>>(),
        ["legacy", "Plain alias", "check", "choice", "date"]
    );
    assert_eq!(rows[0]["source_part"], "/word/document.xml");
    assert_eq!(rows[0]["ordinal"], 0);
    assert_eq!(rows[1]["selector_route"], "alias");
    let reopened = Document::open(&output).unwrap();
    assert_eq!(
        reopened.legacy_form_fields().unwrap()[0].value,
        rdocx::LegacyFormFieldValue::Text("filled".into())
    );
    let texts = reopened
        .content_controls()
        .iter()
        .map(|x| x.text())
        .collect::<Vec<_>>();
    assert_eq!(texts, ["Ada", "☒", "Two", "2026-10-16"]);
    let xml = package_part_text(&output, "/word/document.xml");
    assert!(xml.contains("w14:checked w14:val=\"1\""));
    assert!(xml.contains("MS Gothic"));
    assert!(xml.contains("2026-10-16T00:00:00Z"));
    assert!(xml.contains("yyyy-MM-dd"));
    assert!(xml.contains("w:default w:val=\"old\""));
    assert_eq!(
        package_part_text(&output, "/customXml/opaque.xml"),
        "<opaque exact='yes'/>"
    );
    assert_eq!(fs::read(&input).unwrap(), before);
    fs::remove_file(&output).unwrap();
    let conflict = cli(&[
        "fill",
        path_text(&input),
        "--values",
        path_text(&values),
        "--tag",
        "plain=x",
        "-o",
        path_text(&output),
    ]);
    assert_eq!(conflict.status.code(), Some(2));
    assert!(!output.exists());
}

#[test]
fn fx249_fill_typed_values_match_python_after_reopen() {
    let temp = TempWorkspace::new("fx249-typed");
    let input = temp.path.join("input.docx");
    let output = temp.path.join("output.docx");
    let values = temp.path.join("values.json");
    let text = "<w:p><w:r><w:t>old</w:t></w:r></w:p>";
    let binding = r#"<w:dataBinding w:storeItemID="{11111111-1111-1111-1111-111111111111}" w:xpath="/root/date"/>"#;
    let date = format!(
        r#"{binding}<w:showingPlcHdr/><p:showingPlcHdr/><w:date w:fullDate="2026-09-15T00:00:00Z"><w:dateFormat w:val="dd/MM/yyyy"/><w:storeMappedDataAs w:val="date"/></w:date>"#
    );
    let body = [fx241_control("date", &date, text), fx241_control("choice", r#"<w:alias w:val="Choice alias"/><w:showingPlcHdr/><w:dropDownList><w:listItem w:displayText="Draft" w:value="draft"/><w:listItem w:displayText="Final" w:value="final"/></w:dropDownList>"#, text)].concat();
    fx241_template(&input, &body);
    let mut package = OpcPackage::open(&input).unwrap();
    package.set_part(
        "/customXml/data249.xml",
        b"<root><date>old</date></root>".to_vec(),
    );
    package.set_part("/customXml/props249.xml", br#"<ds:datastoreItem xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml" ds:itemID="{11111111-1111-1111-1111-111111111111}"><ds:schemaRefs/></ds:datastoreItem>"#.to_vec());
    package.get_or_create_part_rels("/word/document.xml").add(
        "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml",
        "../customXml/data249.xml",
    );
    package
        .get_or_create_part_rels("/customXml/data249.xml")
        .add(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps",
            "props249.xml",
        );
    package.content_types.add_override(
        "/customXml/props249.xml",
        "application/vnd.openxmlformats-officedocument.customXmlProperties+xml",
    );
    package.save(&input).unwrap();
    let before = fs::read(&input).unwrap();
    fs::write(&values, r#"{"date":"2026-10-31","Choice alias":"final"}"#).unwrap();
    assert_success(
        &fx241_fill(&input, &values, &output),
        "typed date/list fill",
    );
    let reopened = Document::open(&output).unwrap();
    assert_eq!(
        reopened
            .content_controls()
            .iter()
            .map(|control| control.text())
            .collect::<Vec<_>>(),
        ["31/10/2026", "Final"]
    );
    let xml = package_part_text(&output, "/word/document.xml");
    assert!(xml.contains("w:fullDate=\"2026-10-31T00:00:00Z\""));
    assert!(!xml.contains("<w:showingPlcHdr"));
    assert!(xml.contains("<p:showingPlcHdr/>"));
    assert_eq!(
        package_part_text(&output, "/customXml/data249.xml"),
        "<root><date>2026-10-31</date></root>"
    );
    assert_eq!(
        package_part_text(&output, "/customXml/opaque.xml"),
        "<opaque exact='yes'/>"
    );
    assert_eq!(fs::read(&input).unwrap(), before);
    fs::remove_file(&output).unwrap();
    for invalid in [
        r#"{"date":"2026-10-31","choice":"Archived"}"#,
        r#"{"date":"2026-02-29","choice":"final"}"#,
    ] {
        fs::write(&values, invalid).unwrap();
        let failed = fx241_fill(&input, &values, &output);
        assert!(!failed.status.success());
        assert!(!output.exists());
        assert_eq!(fs::read(&input).unwrap(), before);
    }
    // A late binding refusal cannot publish an earlier selected display.
    let mut package = OpcPackage::open(&input).unwrap();
    package.set_part(
        "/customXml/data249.xml",
        b"<root><other>old</other></root>".to_vec(),
    );
    package.save(&input).unwrap();
    let before = fs::read(&input).unwrap();
    fs::write(&values, r#"{"choice":"final","date":"2026-10-31"}"#).unwrap();
    assert!(!fx241_fill(&input, &values, &output).status.success());
    assert!(!output.exists());
    assert_eq!(fs::read(&input).unwrap(), before);
}

#[test]
fn fx241_json_and_target_refusals_leave_input_and_output_untouched() {
    let temp = TempWorkspace::new("fx241-refuse");
    let input = temp.path.join("input.docx");
    let output = temp.path.join("output.docx");
    let values = temp.path.join("values.json");
    let body = fx241_control(
        "plain",
        r#"<w:alias w:val="alias"/><w:text/>"#,
        "<w:p><w:r><w:t>old</w:t></w:r></w:p>",
    ) + &fx241_legacy("legacy", 4);
    fx241_template(&input, &body);
    let before = fs::read(&input).unwrap();
    let mut invalid = vec![
        "{}".to_string(),
        r#"{"plain":"a","plain":"b"}"#.into(),
        r#"{"plain":"a","pl\u0061in":"b"}"#.into(),
        r#"{"plain":"a","alias":"b"}"#.into(),
        r#"{"missing":"x"}"#.into(),
        r#"{"plain":null}"#.into(),
        r#"{"plain":1}"#.into(),
        r#"{"plain":true}"#.into(),
        r#"{"plain":1.5}"#.into(),
        r#"{"legacy":-1}"#.into(),
        r#"{"plain":[]}"#.into(),
        r#"{"plain":{}}"#.into(),
        r#"{"plain":"x",}"#.into(),
        "{\u{a0}\"plain\":\"x\"}".into(),
        r#"{"plain":"early","legacy":"too-long"}"#.into(),
        r#"{"plain":"x"} garbage"#.into(),
        r#"{"":"x"}"#.into(),
    ];
    invalid.push(format!(
        "{{{}}}",
        (0..4097)
            .map(|i| format!("\"key{i}\":\"x\""))
            .collect::<Vec<_>>()
            .join(",")
    ));
    invalid.push(format!("{{\"plain\":\"{}\"}}", "x".repeat(1024 * 1024)));
    for raw in invalid {
        fs::write(&values, raw.as_bytes()).unwrap();
        let result = fx241_fill(&input, &values, &output);
        assert_eq!(
            result.status.code(),
            Some(1),
            "{raw:.100}: {}",
            String::from_utf8_lossy(&result.stderr)
        );
        assert!(!output.exists());
        assert_eq!(fs::read(&input).unwrap(), before);
    }
    fs::write(&values, [b'{', 0xff, b'}']).unwrap();
    assert_eq!(fx241_fill(&input, &values, &output).status.code(), Some(1));
    assert!(!output.exists());
    fs::write(&output, b"existing output").unwrap();
    fs::write(&values, r#"{"plain":"changed"}"#).unwrap();
    assert_eq!(fx241_fill(&input, &values, &output).status.code(), Some(1));
    assert_eq!(fs::read(&output).unwrap(), b"existing output");
    assert_eq!(fs::read(&input).unwrap(), before);
}

#[test]
fn fx241_duplicate_and_cross_kind_selectors_refuse_instead_of_first_match() {
    let temp = TempWorkspace::new("fx241-collision");
    let input = temp.path.join("input.docx");
    let output = temp.path.join("output.docx");
    let values = temp.path.join("values.json");
    let control = fx241_control("same", "<w:text/>", "<w:p><w:r><w:t>old</w:t></w:r></w:p>");
    for body in [
        control.clone() + &control,
        control.clone() + &fx241_legacy("same", 40),
        fx241_legacy("same", 40) + &fx241_legacy("same", 40),
    ] {
        fx241_template(&input, &body);
        let before = fs::read(&input).unwrap();
        fs::write(&values, r#"{"same":"new"}"#).unwrap();
        let result = fx241_fill(&input, &values, &output);
        assert_eq!(result.status.code(), Some(1));
        assert!(String::from_utf8_lossy(&result.stderr).contains("exactly one target"));
        assert!(!output.exists());
        assert_eq!(fs::read(&input).unwrap(), before);
    }
    fx241_template(&input, &(control.clone() + &control));
    let result = cli(&[
        "fill",
        path_text(&input),
        "--tag",
        "same=all",
        "-o",
        path_text(&output),
        "--json",
    ]);
    assert_success(&result, "existing all-match tags");
    assert_eq!(json_stdout(&result)["tags"][0]["count"], 2);
}

#[test]
fn fx241_mixed_ordinal_shift_refuses_and_nested_sdt_native_semantics_survive() {
    let temp = TempWorkspace::new("fx241-overlap");
    let input = temp.path.join("input.docx");
    let output = temp.path.join("output.docx");
    let values = temp.path.join("values.json");
    let outer = fx241_control("outer", "<w:text/>", &fx241_legacy("removed", 40));
    fx241_template(
        &input,
        &(outer + &fx241_legacy("target", 40) + &fx241_legacy("wrong", 40)),
    );
    let before = fs::read(&input).unwrap();
    fs::write(&values, r#"{"target":"chosen","outer":"replace"}"#).unwrap();
    let result = fx241_fill(&input, &values, &output);
    assert_eq!(result.status.code(), Some(1));
    assert!(String::from_utf8_lossy(&result.stderr).contains("legacy inventory"));
    assert!(!output.exists());
    assert_eq!(fs::read(&input).unwrap(), before);
    let inner = fx241_control(
        "inner",
        "<w:text/>",
        "<w:p><w:r><w:t>inside</w:t></w:r></w:p>",
    );
    let outer = fx241_control(
        "outer",
        "<w:text/>",
        &("<w:p><w:r><w:t>own</w:t></w:r></w:p>".to_string() + &inner),
    );
    fx241_template(&input, &outer);
    let before = fs::read(&input).unwrap();
    for raw in [
        r#"{"outer":"replaced","inner":"selected"}"#,
        r#"{"inner":"selected","outer":"replaced"}"#,
    ] {
        fs::write(&values, raw).unwrap();
        let result = fx241_fill(&input, &values, &output);
        assert_success(&result, "selected nested SDTs retain native semantics");
        let reopened = Document::open(&output).unwrap();
        assert_eq!(
            reopened
                .content_controls()
                .iter()
                .map(|x| x.text())
                .collect::<Vec<_>>(),
            ["replaced", "selected"]
        );
        assert_eq!(fs::read(&input).unwrap(), before);
        fs::remove_file(&output).unwrap();
    }
    fs::write(&values, r#"{"outer":"replaced"}"#).unwrap();
    let result = fx241_fill(&input, &values, &output);
    assert_success(&result, "outer-only replacement");
    let reopened = Document::open(&output).unwrap();
    assert_eq!(reopened.content_controls().len(), 2);
    assert_eq!(reopened.content_controls()[0].text(), "replaced");
}

#[test]
fn fx241_typed_legacy_cli_and_late_bound_failure_are_atomic() {
    let temp = TempWorkspace::new("fx241-typed");
    let input = temp.path.join("input.docx");
    let output = temp.path.join("output.docx");
    let values = temp.path.join("values.json");
    let control = fx241_control("early", "<w:text/>", "<w:p><w:r><w:t>old</w:t></w:r></w:p>");
    let checkbox = r#"<w:p><w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="flag"/><w:checkBox><w:sizeAuto/><w:default w:val="0"/><w:checked w:val="0"/></w:checkBox></w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMCHECKBOX </w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    let dropdown = r#"<w:p><w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="pick"/><w:ddList><w:result w:val="0"/><w:listEntry w:val="one"/><w:listEntry w:val="two"/></w:ddList></w:ffData></w:fldChar></w:r><w:r><w:instrText> FORMDROPDOWN </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>one</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>"#;
    fx241_template(&input, &(control.clone() + checkbox + dropdown));
    let before = fs::read(&input).unwrap();
    for raw in [
        r#"{"early":"candidate","flag":1}"#,
        r#"{"flag":"true"}"#,
        r#"{"pick":true}"#,
        r#"{"early":"candidate","pick":2}"#,
        r#"{"pick":18446744073709551616}"#,
    ] {
        fs::write(&values, raw).unwrap();
        assert_eq!(fx241_fill(&input, &values, &output).status.code(), Some(1));
        assert!(!output.exists());
        assert_eq!(fs::read(&input).unwrap(), before);
    }
    fs::write(&values, r#"{"pick":1,"early":"candidate","flag":true}"#).unwrap();
    assert_success(&fx241_fill(&input, &values, &output), "typed legacy values");
    let fields = Document::open(&output)
        .unwrap()
        .legacy_form_fields()
        .unwrap();
    assert_eq!(fields[0].value, rdocx::LegacyFormFieldValue::Checked(true));
    assert_eq!(
        fields[1].value,
        rdocx::LegacyFormFieldValue::SelectedIndex(1)
    );
    fs::remove_file(&output).unwrap();
    let binding = r#"<w:dataBinding w:storeItemID="{11111111-1111-1111-1111-111111111111}" w:xpath="/root/value"/><w:text/>"#;
    fx241_template(
        &input,
        &(control
            + &fx241_control(
                "late",
                binding,
                "<w:p><w:r><w:t>bound old</w:t></w:r></w:p>",
            )),
    );
    let before = fs::read(&input).unwrap();
    fs::write(
        &values,
        r#"{"early":"candidate","late":"missing datastore"}"#,
    )
    .unwrap();
    let result = fx241_fill(&input, &values, &output);
    assert_eq!(result.status.code(), Some(1));
    assert!(!output.exists());
    assert_eq!(fs::read(&input).unwrap(), before);
}

#[test]
fn fx240_unsigned_status_material_bound_and_output_refusal() {
    let workspace = TempWorkspace::new("fx240-signing");
    let input = workspace.path.join("unsigned.docx");
    Document::new().save(&input).unwrap();
    let result = cli(&["verify-signatures", input.to_str().unwrap(), "--json"]);
    assert_eq!(result.status.code(), Some(1));
    let json: serde_json::Value = serde_json::from_slice(&result.stdout).unwrap();
    assert_eq!(json["schema"], 1);
    assert_eq!(json["status"], "unsigned");
    assert_eq!(json["signatures"], serde_json::json!([]));
    let before = fs::read(&input).unwrap();
    let key = workspace.path.join("oversized.key");
    let cert = workspace.path.join("invalid.cert");
    fs::write(&key, vec![b'x'; 1024 * 1024 + 1]).unwrap();
    fs::write(&cert, b"invalid").unwrap();
    let output = workspace.path.join("refused.docx");
    let result = cli(&[
        "sign",
        input.to_str().unwrap(),
        "--key",
        key.to_str().unwrap(),
        "--cert",
        cert.to_str().unwrap(),
        "-o",
        output.to_str().unwrap(),
        "--json",
    ]);
    assert_eq!(result.status.code(), Some(1));
    assert!(result.stdout.is_empty());
    assert!(!output.exists());
    assert_eq!(fs::read(&input).unwrap(), before);
    fs::write(&output, b"keep").unwrap();
    let result = cli(&[
        "sign",
        input.to_str().unwrap(),
        "--key",
        key.to_str().unwrap(),
        "--cert",
        cert.to_str().unwrap(),
        "-o",
        output.to_str().unwrap(),
    ]);
    assert_eq!(result.status.code(), Some(1));
    assert_eq!(fs::read(&output).unwrap(), b"keep");
    assert_eq!(
        cli(&["sign", input.to_str().unwrap()]).status.code(),
        Some(2)
    );
    assert!(!workspace.path.read_dir().unwrap().any(|entry| {
        entry
            .unwrap()
            .file_name()
            .to_string_lossy()
            .contains(".tmp")
    }));
}

#[test]
fn fx240_text_and_json_io_failures_exit_one_without_panicking() {
    let workspace = TempWorkspace::new("fx240-stdout");
    let input = workspace.path.join("unsigned.docx");
    Document::new().save(&input).unwrap();
    let before = fs::read(&input).unwrap();
    let material = |name: &str, label: &str| {
        let source = include_str!("../../oxml-opc/src/signature.rs");
        let prefix = format!("const {name}: &str = \"");
        let encoded = source
            .split_once(prefix.as_str())
            .unwrap()
            .1
            .split_once('"')
            .unwrap()
            .0;
        format!("-----BEGIN {label}-----\n{encoded}\n-----END {label}-----\n")
    };
    let key = workspace.path.join("key.pem");
    let cert = workspace.path.join("cert.pem");
    fs::write(
        &key,
        material("TEST_PRIVATE_KEY_PKCS8_BASE64", "PRIVATE KEY"),
    )
    .unwrap();
    fs::write(
        &cert,
        material("TEST_CERTIFICATE_DER_BASE64", "CERTIFICATE"),
    )
    .unwrap();
    for signing in [false, true] {
        for as_json in [false, true] {
            let output = workspace.path.join(format!("signed-{as_json}.docx"));
            let mut command = Command::new(env!("CARGO_BIN_EXE_rdocx"));
            if signing {
                command
                    .arg("sign")
                    .arg(&input)
                    .arg("--key")
                    .arg(&key)
                    .arg("--cert")
                    .arg(&cert)
                    .arg("-o")
                    .arg(&output);
            } else {
                command.arg("verify-signatures").arg(&input);
            }
            if as_json {
                command.arg("--json");
            }
            let (reader, writer) = std::io::pipe().unwrap();
            drop(reader);
            let result = command
                .stdout(writer)
                .stderr(Stdio::piped())
                .output()
                .unwrap();
            assert_eq!(
                result.status.code(),
                Some(1),
                "signing={signing}, json={as_json}: {}",
                String::from_utf8_lossy(&result.stderr)
            );
            assert!(String::from_utf8_lossy(&result.stderr).starts_with("Error:"));
            assert!(!String::from_utf8_lossy(&result.stderr).contains("panicked"));
            assert_eq!(fs::read(&input).unwrap(), before);
            if signing {
                // Publication precedes reporting. A report I/O error keeps the valid new package.
                let reports = Document::open(&output)
                    .unwrap()
                    .verify_signatures()
                    .unwrap();
                assert!(!reports.is_empty());
                assert!(
                    reports
                        .iter()
                        .all(|report| report.cryptographically_valid && report.coverage_complete)
                );
            } else {
                assert!(!output.exists());
            }
        }
    }
}

#[test]
fn issue390_comment_resolution_preserves_unknown_state() {
    let temp = TempWorkspace::new("comment-unknown");
    let input = temp.path.join("input.docx");
    let mut document = Document::new();
    document.add_paragraph("Comment target");
    let id = document
        .add_comment(
            rdocx::RunRange {
                start: rdocx::RunPosition {
                    body_index: 0,
                    run_index: 0,
                },
                end: rdocx::RunPosition {
                    body_index: 0,
                    run_index: 1,
                },
            },
            "Alice",
            Some("AL"),
            "Review this",
        )
        .unwrap();
    assert_eq!(document.comments()[0].resolved(), Some(false));
    assert!(document.resolve_comment(id, true).unwrap());
    document.save(&input).unwrap();
    let mut package = OpcPackage::from_reader(fs::File::open(&input).unwrap()).unwrap();
    let parts = package
        .parts
        .keys()
        .filter(|name| name.to_ascii_lowercase().contains("commentsextended"))
        .cloned()
        .collect::<Vec<_>>();
    assert_eq!(parts.len(), 1);
    for part in &parts {
        package.remove_part(part);
        package.content_types.remove_override(part);
    }
    package
        .get_part_rels_mut("/word/document.xml")
        .unwrap()
        .items
        .retain(|relationship| {
            !relationship
                .target
                .to_ascii_lowercase()
                .contains("commentsextended")
        });
    let unknown = temp.path.join("unknown.docx");
    package
        .write_to(fs::File::create(&unknown).unwrap())
        .unwrap();
    let reopened = Document::open(&unknown).unwrap();
    assert_eq!(reopened.comments()[0].resolved(), None);
    let listed = cli(&["comment", "list", path_text(&unknown), "--json"]);
    assert_success(&listed, "comment list unknown resolution");
    let value: serde_json::Value = serde_json::from_slice(&listed.stdout).unwrap();
    assert_eq!(value["comments"][0]["resolved"], json!(false));
    assert_eq!(value["comments"][0]["id"], json!(id));
}

#[test]
fn issue425_compare_keeps_the_revisions_of_an_earlier_redline() {
    let temp = TempWorkspace::new("issue425-compare-redline");
    let first = temp.path.join("first.docx");
    let second = temp.path.join("second.docx");
    let redline = temp.path.join("redline.docx");
    let edited = temp.path.join("edited.docx");
    let refused = temp.path.join("refused.docx");
    let combined = temp.path.join("combined.docx");
    let refused_output = temp.path.join("refused-output.docx");
    write_document(&first, &["Reviewed once.", "Edited later."]);
    write_document(&second, &["Reviewed twice.", "Edited later."]);
    let compare = |original: &Path, edited: &Path, author: &str, output: &Path| {
        cli(&[
            "compare",
            path_text(original),
            path_text(edited),
            "--author",
            author,
            "--timestamp",
            COMPARE_TIMESTAMP,
            "--output",
            path_text(output),
            "--json",
        ])
    };
    let first_review = compare(&first, &second, "Alice", &redline);
    assert_success(&first_review, "first compare");
    let edit_redline = |from: &str, to: &str, output: &Path| {
        let mut package = OpcPackage::open(&redline).unwrap();
        let xml = std::str::from_utf8(package.get_part("/word/document.xml").unwrap())
            .unwrap()
            .replacen(from, to, 1);
        package.set_part("/word/document.xml", xml.into_bytes());
        package.save(output).unwrap();
    };
    edit_redline(">Edited later.<", ">Edited again.<", &edited);
    edit_redline(">twice<", ">thrice<", &refused);

    let second_review = compare(&redline, &edited, "Bob", &combined);
    assert_success(&second_review, "second compare");
    let record: Value = serde_json::from_slice(&second_review.stdout).unwrap();
    assert_eq!(record["revisions"], json!(2));
    assert_eq!(record["main_story_revisions"], json!(2));
    let authors = Document::open(&combined)
        .unwrap()
        .revisions()
        .iter()
        .map(|revision| revision.author().to_owned())
        .collect::<Vec<_>>();
    assert_eq!(authors, ["Alice", "Alice", "Bob", "Bob"]);
    let alice = |path: &Path| {
        let package = OpcPackage::open(path).unwrap();
        let xml = std::str::from_utf8(package.get_part("/word/document.xml").unwrap())
            .unwrap()
            .to_owned();
        let mut reader = quick_xml::NsReader::from_str(&xml);
        let mut depth = 0usize;
        let mut selected = None;
        loop {
            let before = reader.buffer_position() as usize;
            let (namespace, event) = reader.read_resolved_event().unwrap();
            match event {
                quick_xml::events::Event::Start(element) => {
                    if selected.is_none()
                        && element.local_name().as_ref() == b"p"
                        && namespace
                            == quick_xml::name::ResolveResult::Bound(quick_xml::name::Namespace(
                                b"http://schemas.openxmlformats.org/wordprocessingml/2006/main",
                            ))
                    {
                        selected = Some((before, depth));
                    }
                    depth += 1;
                }
                quick_xml::events::Event::End(_) => {
                    depth -= 1;
                    if let Some((start, owner_depth)) = selected
                        && depth == owner_depth
                    {
                        break xml[start..reader.buffer_position() as usize].to_owned();
                    }
                }
                quick_xml::events::Event::Eof => panic!("missing first Word paragraph: {xml}"),
                _ => {}
            }
        }
    };
    assert!(alice(&redline).contains(r#"w:author="Alice""#));
    assert_eq!(alice(&combined), alice(&redline));

    let human_output = temp.path.join("human.docx");
    let human_review = cli(&[
        "compare",
        path_text(&redline),
        path_text(&edited),
        "--author",
        "Bob",
        "--timestamp",
        COMPARE_TIMESTAMP,
        "--output",
        path_text(&human_output),
    ]);
    assert_success(&human_review, "human second compare");
    assert!(
        String::from_utf8_lossy(&human_review.stdout).contains("Created 2 revision element(s)")
    );

    let same_author = temp.path.join("same-author.docx");
    let same_review = compare(&redline, &edited, "Alice", &same_author);
    assert_success(&same_review, "same author second compare");
    let same_record: Value = serde_json::from_slice(&same_review.stdout).unwrap();
    assert_eq!(same_record["revisions"], json!(2));
    assert_eq!(same_record["main_story_revisions"], json!(2));
    assert_eq!(Document::open(&same_author).unwrap().revisions().len(), 4);

    let unchanged = temp.path.join("unchanged.docx");
    let no_review = compare(&redline, &redline, "Alice", &unchanged);
    assert_success(&no_review, "identical redline compare");
    let no_record: Value = serde_json::from_slice(&no_review.stdout).unwrap();
    assert_eq!(no_record["revisions"], json!(0));
    assert_eq!(no_record["main_story_revisions"], json!(0));
    assert_eq!(alice(&unchanged), alice(&redline));

    let failed = compare(&redline, &refused, "Bob", &refused_output);
    assert!(!failed.status.success());
    let stderr = String::from_utf8_lossy(&failed.stderr);
    assert!(
        stderr.contains(
            "comparison cannot change body/paragraph[0], which holds an existing tracked revision"
        ),
        "{stderr}"
    );
    assert!(!refused_output.exists());

    let property_original = temp.path.join("property-original.docx");
    let property_edited = temp.path.join("property-edited.docx");
    let property_output = temp.path.join("property-output.docx");
    for (value, path) in [("before", &property_original), ("after", &property_edited)] {
        let mut package = OpcPackage::open(&redline).unwrap();
        let mut xml = std::str::from_utf8(package.get_part("/word/document.xml").unwrap())
            .unwrap()
            .to_owned();
        let start = xml.find("<w:p").unwrap();
        let at = start + xml[start..].find('>').unwrap() + 1;
        xml.insert_str(
            at,
            &format!(
                r#"<w:pPr xmlns:v="urn:producer" v:note="{value}"><w:jc w:val="left"/></w:pPr>"#
            ),
        );
        package.set_part("/word/document.xml", xml.into_bytes());
        package.save(path).unwrap();
    }
    let property_before = fs::read(&property_original).unwrap();
    let property_edited_before = fs::read(&property_edited).unwrap();
    let failed = compare(
        &property_original,
        &property_edited,
        "Bob",
        &property_output,
    );
    assert!(
        !failed.status.success(),
        "protected source edit succeeded, output_exists={}, stdout={}",
        property_output.exists(),
        String::from_utf8_lossy(&failed.stdout)
    );
    assert!(String::from_utf8_lossy(&failed.stderr).contains("body/paragraph[0]"));
    assert!(failed.stdout.is_empty());
    assert!(!property_output.exists());
    assert_eq!(fs::read(&property_original).unwrap(), property_before);
    assert_eq!(fs::read(&property_edited).unwrap(), property_edited_before);

    // The documented workaround resolves independent copies before comparison.
    let preserved_redline = fs::read(&redline).unwrap();
    let preserved_edited = fs::read(&refused).unwrap();
    let resolved_original = temp.path.join("resolved-original.docx");
    let resolved_edited = temp.path.join("resolved-edited.docx");
    let workaround_output = temp.path.join("workaround-review.docx");
    for (input, output) in [(&redline, &resolved_original), (&refused, &resolved_edited)] {
        let resolved = cli(&[
            "revision",
            "accept",
            path_text(input),
            "--author",
            "Alice",
            "--output",
            path_text(output),
            "--json",
        ]);
        assert_success(&resolved, "checked workaround resolution");
        assert!(
            Document::open(output)
                .unwrap()
                .story_revisions()
                .unwrap()
                .is_empty()
        );
    }
    let workaround = compare(
        &resolved_original,
        &resolved_edited,
        "Bob",
        &workaround_output,
    );
    assert_success(&workaround, "checked workaround compare");
    let record: Value = serde_json::from_slice(&workaround.stdout).unwrap();
    assert_eq!(record["revisions"], json!(2));
    let mut accepted = Document::open(&workaround_output).unwrap();
    assert_eq!(accepted.accept_all().unwrap(), 2);
    assert!(accepted.text().contains("Reviewed thrice."));
    assert!(!accepted.text().contains("Reviewed twice."));
    let mut rejected = Document::open(&workaround_output).unwrap();
    assert_eq!(rejected.reject_all().unwrap(), 2);
    assert!(rejected.text().contains("Reviewed twice."));
    assert!(!rejected.text().contains("Reviewed thrice."));
    assert_eq!(fs::read(&redline).unwrap(), preserved_redline);
    assert_eq!(fs::read(&refused).unwrap(), preserved_edited);
}

#[test]
fn issue425_new_counts_keep_ignored_textbox_identity_separate_from_body() {
    let temp = TempWorkspace::new("issue425-ignored-counts");
    let original = temp.path.join("original.docx");
    let edited = temp.path.join("edited.docx");
    let output = temp.path.join("output.docx");
    let human_output = temp.path.join("human.docx");
    let held = format!(
        r#"<w:txbxContent><w:p><w:ins w:id="0" w:author="Ada" w:date="{COMPARE_TIMESTAMP}"><w:r><w:t>held box</w:t></w:r></w:ins></w:p></w:txbxContent>"#
    );
    for (path, text) in [(&original, "before"), (&edited, "after")] {
        write_document(path, &["seed"]);
        let mut package = OpcPackage::open(path).unwrap();
        let xml = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:v="urn:schemas-microsoft-com:vml"><w:body><w:p><w:r><w:t>{text}</w:t></w:r></w:p><w:p><w:r><w:pict><v:shape id="box" style="width:100pt;height:50pt"><v:textbox>{held}</v:textbox></v:shape></w:pict></w:r></w:p><w:sectPr/></w:body></w:document>"#
        );
        package.set_part("/word/document.xml", xml.into_bytes());
        package.save(path).unwrap();
    }
    let original_bytes = fs::read(&original).unwrap();
    let edited_bytes = fs::read(&edited).unwrap();
    let run = |path: &Path, json_output: bool| {
        let mut args = vec![
            "compare",
            path_text(&original),
            path_text(&edited),
            "--author",
            "Ada",
            "--timestamp",
            COMPARE_TIMESTAMP,
            "--ignore-story",
            "text_box",
            "--output",
            path_text(path),
        ];
        if json_output {
            args.push("--json");
        }
        cli(&args)
    };
    let json_result = run(&output, true);
    let human_result = run(&human_output, false);
    assert_success(&json_result, "ignored box JSON compare");
    assert_success(&human_result, "ignored box human compare");
    for path in [&output, &human_output] {
        assert!(package_part_text(path, "/word/document.xml").contains(&held));
        let revisions = Document::open(path).unwrap().story_revisions().unwrap();
        assert_eq!(
            revisions
                .iter()
                .filter(|r| r.story().kind() == rdocx::StoryKind::TextBox)
                .count(),
            1
        );
    }
    assert_eq!(fs::read(&original).unwrap(), original_bytes);
    assert_eq!(fs::read(&edited).unwrap(), edited_bytes);
    let record: Value = serde_json::from_slice(&json_result.stdout).unwrap();
    let human = String::from_utf8(human_result.stdout).unwrap();
    assert_eq!(record["revisions"], json!(2));
    assert_eq!(record["main_story_revisions"], json!(2));
    assert!(
        record["stories"]
            == json!([{"kind":"body", "part_name":"/word/document.xml", "owner_index":0, "revisions":2}])
            && human.contains("Created 2 revision element(s) in 1 story(ies)")
            && human.contains("body\t/word/document.xml\t0\t2")
            && !human.contains("text-box"),
        "JSON={record}, human={human}"
    );
}

#[test]
fn issue426_toc_cli_keeps_all_original_switch_controls_and_styled_omission() {
    let temp = TempWorkspace::new("issue426-toc");
    for (case, merged, outline, styled) in [
        (0, false, false, false),
        (1, false, true, false),
        (2, true, false, false),
        (3, true, true, false),
        (4, true, false, true),
    ] {
        let input = temp.path.join(format!("input{case}.docx"));
        let output = temp.path.join(format!("output{case}.docx"));
        let mut document = fixture_document(&[]);
        document
            .set_style(
                rdocx::StyleBuilder::paragraph("Heading1", "Heading 1").paragraph_properties(
                    rdocx_oxml::properties::CT_PPr {
                        outline_lvl: Some(0),
                        ..Default::default()
                    },
                ),
            )
            .unwrap();
        document.save(&input).unwrap();
        let mut package = OpcPackage::open(&input).unwrap();
        let first = if merged {
            r#"<w:tcPr><w:vMerge w:val="restart"/></w:tcPr>"#
        } else {
            ""
        };
        let second = if merged {
            "<w:tcPr><w:vMerge/></w:tcPr>"
        } else {
            ""
        };
        let style = if styled {
            r#"<w:pPr><w:pStyle w:val="Heading1"/></w:pPr>"#
        } else {
            ""
        };
        let instruction = if outline {
            r#"TOC \o "1-2" \h \u"#
        } else {
            r#"TOC \o "1-2" \h"#
        };
        let heading = |text: &str| {
            format!(
                r#"<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>{text}</w:t></w:r></w:p>"#
            )
        };
        let body = format!(
            r#"<w:p><w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText>{instruction}</w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>OLD TOC</w:t></w:r></w:p><w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>{}<w:tbl><w:tblGrid><w:gridCol w:w="2400"/></w:tblGrid><w:tr><w:tc>{first}<w:p><w:r><w:t>cell 00</w:t></w:r></w:p></w:tc></w:tr><w:tr><w:tc>{second}<w:p>{style}<w:r><w:t>cell 10</w:t></w:r></w:p></w:tc></w:tr></w:tbl>{}"#,
            heading("First section"),
            heading("Second section")
        );
        package.set_part("/word/document.xml",format!(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>{body}</w:body></w:document>"#).into_bytes());
        package.save(&input).unwrap();
        let before = fs::read(&input).unwrap();
        let result = cli(&[
            "toc",
            "rebuild",
            path_text(&input),
            "--output",
            path_text(&output),
            "--json",
        ]);
        assert_success(&result, &format!("issue426 case{case}"));
        let json: Value = serde_json::from_slice(&result.stdout).unwrap();
        assert_eq!(json["entry_count"], 2);
        let mut reopened = Document::open(&output).unwrap();
        let entries = reopened
            .paragraphs()
            .into_iter()
            .filter(|p| p.style_id().is_some_and(|style| style.starts_with("TOC")))
            .map(|p| p.text().split('\t').next().unwrap().to_owned())
            .collect::<Vec<_>>();
        assert_eq!(entries, ["First section", "Second section"]);
        assert_eq!(reopened.rebuild_toc().unwrap().entry_count, 2);
        assert_eq!(fs::read(&input).unwrap(), before);
    }
}

#[test]
fn issue424_cli_layout_and_pdf_clear_five_spaced_normal_paragraphs_and_logo_table() {
    let temp = TempWorkspace::new("issue424-logo");
    let input = temp.path.join("logo.docx");
    let pdf = temp.path.join("logo.pdf");
    let mut document = fixture_document(&[]);
    for index in 0..40 {
        document.add_paragraph(&format!("Body line {index}"));
    }
    // Valid one-pixel RGB PNG with checked IDAT checksum and chunk CRCs.
    let png = [
        0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44,
        0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x02, 0x00, 0x00, 0x00, 0x90,
        0x77, 0x53, 0xde, 0x00, 0x00, 0x00, 0x0c, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0xf8,
        0xcf, 0xc0, 0x00, 0x00, 0x03, 0x01, 0x01, 0x00, 0xc9, 0xfe, 0x92, 0xef, 0x00, 0x00, 0x00,
        0x00, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82,
    ];
    document.set_header_image(
        &png,
        "logo.png",
        rdocx::Length::cm(1.5),
        rdocx::Length::cm(1.5),
    );
    document.section_properties_mut().margin_top = Some(rdocx_oxml::Twips(1134));
    document.set_header_footer_distance(rdocx::Length::cm(1.27), rdocx::Length::cm(1.27));
    document.save(&input).unwrap();
    let mut package = OpcPackage::open(&input).unwrap();
    let header = header_part_name(&input);
    let source = String::from_utf8(package.get_part(&header).unwrap().to_vec()).unwrap();
    let root = source.find("<w:hdr").unwrap();
    let start = root + source[root..].find('>').unwrap() + 1;
    let end = source.rfind("</w:hdr>").unwrap();
    let paragraphs=(0..5).map(|i|format!(r#"<w:p><w:pPr><w:pStyle w:val="Normal"/><w:spacing w:after="160"/></w:pPr><w:r><w:t>Normal header paragraph {i}</w:t></w:r></w:p>"#)).collect::<String>();
    let inner = format!(
        r#"<w:tbl><w:tblGrid><w:gridCol w:w="2200"/><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc>{}</w:tc><w:tc><w:p><w:r><w:t>Organization descriptive logo table</w:t></w:r></w:p></w:tc></w:tr></w:tbl>{paragraphs}"#,
        &source[start..end]
    );
    package.set_part(
        &header,
        format!("{}{inner}{}", &source[..start], &source[end..]).into_bytes(),
    );
    package.save(&input).unwrap();
    let before = fs::read(&input).unwrap();
    let result = cli(&["layout", path_text(&input), "--json"]);
    assert_success(&result, "issue424 layout");
    let json: Value = serde_json::from_slice(&result.stdout).unwrap();
    let top = json["body_items"][0]["fragments"][0]["y"].as_f64().unwrap();
    assert!(
        top >= 36.0 + 1.5 / 2.54 * 72.0 + 5.0 * 12.0 + 5.0 * 8.0,
        "actual full-header body top={top}"
    );
    let result = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "pdf",
        "--output",
        path_text(&pdf),
    ]);
    assert_eq!(
        assert_success_with_font_diagnostics(&result, "issue424 PDF"),
        "Font 'Calibri' substituted: selected 'Carlito' from the bundled tier\n"
    );
    assert!(fs::read(&pdf).unwrap().starts_with(b"%PDF-"));
    assert_eq!(fs::read(&input).unwrap(), before);
}

#[test]
fn issue423_cli_update_formats_supported_pages_and_retains_unsupported_source() {
    let temp = TempWorkspace::new("issue423-format");
    for (fmt, instruction, expected, updated) in [
        ("upperRoman", r"PAGE \* LOWER", "vii", 1),
        ("future", r"PAGE \* Arabic", "STORED", 0),
        ("decimal", "PAGE", "7", 1),
    ] {
        let input = temp.path.join(format!("{fmt}-input.docx"));
        let output = temp.path.join(format!("{fmt}-output.docx"));
        fixture_document(&[]).save(&input).unwrap();
        let mut package = OpcPackage::open(&input).unwrap();
        let source = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:fldSimple w:instr="{instruction}"><w:r><w:t>STORED</w:t></w:r></w:fldSimple></w:p><w:sectPr><w:pgNumType w:fmt="{fmt}" w:start="7"/></w:sectPr></w:body></w:document>"#
        );
        package.set_part("/word/document.xml", source.into_bytes());
        package.save(&input).unwrap();
        let before = fs::read(&input).unwrap();
        let result = cli(&[
            "fields",
            "update",
            path_text(&input),
            "-o",
            path_text(&output),
            "--json",
        ]);
        assert_success(&result, "issue423 fields update");
        let report = json_stdout(&result);
        assert_eq!(report["page_fields"], updated);
        let mut reopened = Document::open(&output).unwrap();
        assert_eq!(reopened.paragraphs()[0].text(), expected);
        let part = package_part_text(&output, "/word/document.xml");
        assert!(part.contains(&format!(r#"w:fmt="{fmt}""#)));
        assert_eq!(reopened.update_page_fields().unwrap(), updated as usize);
        assert_eq!(fs::read(&input).unwrap(), before);
    }
}

#[test]
fn issue423_cli_duplicate_numbering_overlay_preserves_source_and_refusals() {
    let temp = TempWorkspace::new("issue423-overlay");
    for (name, later, expected, updated) in [
        (
            "both",
            r#"<w:pgNumType w:fmt="decimal" w:start="27"/>"#,
            "27",
            1,
        ),
        ("format", r#"<w:pgNumType w:fmt="decimal"/>"#, "12", 1),
        ("start", r#"<w:pgNumType w:start="27"/>"#, "xxvii", 1),
        ("empty", "<w:pgNumType/>", "xii", 1),
        (
            "invalid",
            r#"<w:pgNumType w:fmt="decimal" w:start="bad"/>"#,
            "STORED",
            0,
        ),
    ] {
        let input = temp.path.join(format!("{name}-input.docx"));
        let output = temp.path.join(format!("{name}-output.docx"));
        fixture_document(&[]).save(&input).unwrap();
        let mut package = OpcPackage::open(&input).unwrap();
        let numbering = format!(r#"<w:pgNumType w:fmt="lowerRoman" w:start="12"/>{later}"#);
        let source = format!(
            r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:fldSimple w:instr="PAGE"><w:r><w:t>STORED</w:t></w:r></w:fldSimple></w:p><w:sectPr>{numbering}</w:sectPr></w:body></w:document>"#
        );
        package.set_part("/word/document.xml", source.into_bytes());
        package.save(&input).unwrap();
        let before = fs::read(&input).unwrap();
        let result = cli(&[
            "fields",
            "update",
            path_text(&input),
            "-o",
            path_text(&output),
            "--json",
        ]);
        assert_success(&result, name);
        assert_eq!(json_stdout(&result)["page_fields"], updated);
        let reopened = Document::open(&output).unwrap();
        assert_eq!(reopened.paragraphs()[0].text(), expected, "{name}");
        assert!(package_part_text(&output, "/word/document.xml").contains(&numbering));
        assert_eq!(fs::read(&input).unwrap(), before);
    }
}

#[cfg(not(feature = "system-fonts"))]
#[test]
fn cli_explicit_system_fonts_refuse_without_the_feature_and_publish_nothing() {
    let workspace = TempWorkspace::new("system-fonts-off");
    let input = workspace.path.join("input.docx");
    let mut document = fixture_document(&[]);
    document.add_paragraph("explicit system refusal");
    document.save(&input).unwrap();
    let original = fs::read(&input).unwrap();

    let fonts = workspace.path.join("fonts");
    fs::create_dir(&fonts).unwrap();
    fs::write(
        fonts.join("Carlito.ttf"),
        include_bytes!("../../oxml-layout/fonts/Carlito-Regular.ttf"),
    )
    .unwrap();

    let caller_image = workspace.path.join("caller-only.png");
    assert_success_with_font_diagnostics(
        &cli(&[
            "convert",
            path_text(&input),
            "--to",
            "png",
            "--font-dir",
            path_text(&fonts),
            "--dpi",
            "24",
            "--output",
            path_text(&caller_image),
        ]),
        "feature-off caller image",
    );
    let font_files = oxml_layout::FontFile::from_dir(&fonts).unwrap();
    let refs = font_files
        .iter()
        .map(|font| (font.family.as_str(), &*font.data))
        .collect::<Vec<_>>();
    let caller_layout = Document::open(&input)
        .unwrap()
        .layout_with_fonts_and_bundled_fallback_and_options(&refs, RenderOptions::default())
        .unwrap();
    assert_eq!(
        fs::read(&caller_image).unwrap(),
        oxml_pdf::render_page_to_png(&caller_layout.layout, 0, 24.0).unwrap()
    );
    let refusal = "system fonts are not available in this build";

    for format in ["pdf", "png"] {
        let converted = workspace.path.join(format!("converted.{format}"));
        for caller in [false, true] {
            let mut args = vec![
                "convert",
                path_text(&input),
                "--to",
                format,
                "--system-fonts",
                "--output",
                path_text(&converted),
            ];
            if caller {
                args.extend(["--font-dir", path_text(&fonts)]);
            }
            let result = cli(&args);
            assert_eq!(result.status.code(), Some(1), "convert caller={caller}");
            assert!(
                String::from_utf8_lossy(&result.stderr).contains(refusal),
                "convert caller={caller}: {}",
                String::from_utf8_lossy(&result.stderr)
            );
            assert!(
                !converted.exists(),
                "convert caller={caller} published output"
            );
            assert_eq!(fs::read(&input).unwrap(), original);
        }
    }
    let rendered = workspace.path.join("rendered");
    for caller in [false, true] {
        let mut args = vec![
            "render",
            path_text(&input),
            "--system-fonts",
            "--output-dir",
            path_text(&rendered),
            "--dpi",
            "24",
        ];
        if caller {
            args.extend(["--font-dir", path_text(&fonts)]);
        }
        let result = cli(&args);
        assert_eq!(result.status.code(), Some(1), "render caller={caller}");
        assert!(
            String::from_utf8_lossy(&result.stderr).contains(refusal),
            "render caller={caller}: {}",
            String::from_utf8_lossy(&result.stderr)
        );
        assert!(
            !rendered.join("input_page1.png").exists(),
            "render caller={caller} published output"
        );
    }

    for caller in [false, true] {
        let mut args = vec!["layout", path_text(&input), "--system-fonts", "--json"];
        if caller {
            args.extend(["--font-dir", path_text(&fonts)]);
        }
        let result = cli(&args);
        assert_eq!(result.status.code(), Some(1), "layout caller={caller}");
        assert!(
            String::from_utf8_lossy(&result.stderr).contains(refusal),
            "layout caller={caller}: {}",
            String::from_utf8_lossy(&result.stderr)
        );
        assert!(
            result.stdout.is_empty(),
            "layout caller={caller} printed a layout"
        );
    }

    // `inspect` gains no font-policy flag, so clap refuses it as an option.
    let inspect = cli(&["inspect", path_text(&input), "--system-fonts"]);
    assert_eq!(
        inspect.status.code(),
        Some(2),
        "inspect must reject --system-fonts"
    );
    assert!(String::from_utf8_lossy(&inspect.stderr).contains("system-fonts"));

    // An empty caller directory without the flag is omission, not a caller set.
    // This must be a genuinely empty directory, not the populated `fonts` path
    // used by the explicit-system refusal loops above.
    let empty_fonts = workspace.path.join("empty-fonts");
    fs::create_dir(&empty_fonts).unwrap();
    let omitted = cli(&[
        "layout",
        path_text(&input),
        "--font-dir",
        path_text(&empty_fonts),
        "--json",
    ]);
    assert_success(&omitted, "empty-directory omission layout");
    let plain = cli(&["layout", path_text(&input), "--json"]);
    assert_success(&plain, "plain layout");
    assert_eq!(omitted.stdout, plain.stdout);
}

#[cfg(feature = "system-fonts")]
#[test]
fn cli_font_policy_routes_bundled_omission_and_the_system_opt_in_per_command() {
    let workspace = TempWorkspace::new("system-fonts-on");
    let input = workspace.path.join("input.docx");
    let mut document = fixture_document(&[]);
    document.add_paragraph("font policy routes");
    document
        .add_paragraph("")
        .add_run("iiiiWWWW caller matrix")
        .font("FX195CallerOnly");
    document.save(&input).unwrap();
    let opened = Document::open(&input).unwrap();

    let empty_fonts = workspace.path.join("empty-fonts");
    fs::create_dir(&empty_fonts).unwrap();

    // Omission is bundled. No flag and an empty directory share the
    // deterministic result for all three commands.
    let deterministic_pdf = opened
        .to_pdf_deterministic_with_options(RenderOptions::default())
        .unwrap();
    let plain_pdf = workspace.path.join("plain.pdf");
    let plain_stderr = assert_success_with_font_diagnostics(
        &cli(&[
            "convert",
            path_text(&input),
            "--to",
            "pdf",
            "--output",
            path_text(&plain_pdf),
        ]),
        "plain convert",
    );
    assert_eq!(fs::read(&plain_pdf).unwrap(), deterministic_pdf);
    assert!(
        plain_stderr
            .contains("Font 'Calibri' substituted: selected 'Carlito' from the bundled tier")
    );
    assert!(plain_stderr.contains("Font 'FX195CallerOnly' substituted: selected '"));
    let empty_pdf = workspace.path.join("empty.pdf");
    let empty_stderr = assert_success_with_font_diagnostics(
        &cli(&[
            "convert",
            path_text(&input),
            "--to",
            "pdf",
            "--font-dir",
            path_text(&empty_fonts),
            "--output",
            path_text(&empty_pdf),
        ]),
        "empty-directory convert",
    );
    assert_eq!(fs::read(&empty_pdf).unwrap(), deterministic_pdf);
    assert_eq!(empty_stderr, plain_stderr);

    let deterministic_png = opened
        .render_page_to_png_deterministic_with_options(0, 24.0, RenderOptions::default())
        .unwrap()
        .unwrap();
    let plain_render = workspace.path.join("plain-render");
    let render_stderr = assert_success_with_font_diagnostics(
        &cli(&[
            "render",
            path_text(&input),
            "--output-dir",
            path_text(&plain_render),
            "--dpi",
            "24",
        ]),
        "plain render",
    );
    assert_eq!(render_stderr, plain_stderr);
    assert_eq!(
        fs::read(plain_render.join("input_page1.png")).unwrap(),
        deterministic_png
    );

    let plain_layout = cli(&["layout", path_text(&input), "--json"]);
    assert_success(&plain_layout, "plain layout");
    let empty_layout = cli(&[
        "layout",
        path_text(&input),
        "--font-dir",
        path_text(&empty_fonts),
        "--json",
    ]);
    assert_success(&empty_layout, "empty-directory layout");
    assert_eq!(plain_layout.stdout, empty_layout.stdout);

    // The explicit opt-in selects the system tier on the same three routes.
    let system = RenderOptions {
        use_system_fonts: true,
        ..RenderOptions::default()
    };
    let system_pdf_path = workspace.path.join("system.pdf");
    let system_stderr = assert_success_with_font_diagnostics(
        &cli(&[
            "convert",
            path_text(&input),
            "--to",
            "pdf",
            "--system-fonts",
            "--output",
            path_text(&system_pdf_path),
        ]),
        "system convert",
    );
    assert!(system_stderr.contains("Font 'FX195CallerOnly' substituted: selected '"));
    assert_eq!(
        fs::read(&system_pdf_path).unwrap(),
        opened.to_pdf_with_options(system).unwrap()
    );

    let system_png = opened
        .render_page_to_png_with_options(0, 24.0, system)
        .unwrap()
        .unwrap();
    let system_render = workspace.path.join("system-render");
    let system_render_stderr = assert_success_with_font_diagnostics(
        &cli(&[
            "render",
            path_text(&input),
            "--system-fonts",
            "--output-dir",
            path_text(&system_render),
            "--dpi",
            "24",
        ]),
        "system render",
    );
    assert_eq!(system_render_stderr, system_stderr);
    assert_eq!(
        fs::read(system_render.join("input_page1.png")).unwrap(),
        system_png
    );

    let system_layout = cli(&["layout", path_text(&input), "--system-fonts", "--json"]);
    assert_success(&system_layout, "system layout");
    let system_layout: Value = serde_json::from_slice(&system_layout.stdout).unwrap();
    assert_eq!(
        system_layout["page_count"],
        opened
            .layout_with_options(system)
            .unwrap()
            .layout
            .pages
            .len()
    );

    // A nonempty caller directory keeps caller priority on the bundled route.
    let caller_fonts = workspace.path.join("caller-fonts");
    fs::create_dir(&caller_fonts).unwrap();
    let caller_bytes = fx195_caller_only_monospace();
    fs::write(caller_fonts.join("FilenameAlias.ttf"), &caller_bytes).unwrap();
    let caller_pdf = workspace.path.join("caller.pdf");
    let caller_stderr = assert_success_with_font_diagnostics(
        &cli(&[
            "convert",
            path_text(&input),
            "--to",
            "pdf",
            "--font-dir",
            path_text(&caller_fonts),
            "--output",
            path_text(&caller_pdf),
        ]),
        "caller convert",
    );
    assert!(
        !caller_stderr.contains("FX195CallerOnly"),
        "caller face must satisfy the request without a substitution fact: {caller_stderr}"
    );
    let caller_files = oxml_layout::FontFile::from_dir(&caller_fonts).unwrap();
    let caller_refs = caller_files
        .iter()
        .map(|font| (font.family.as_str(), &*font.data))
        .collect::<Vec<_>>();
    let caller_layout = opened
        .layout_with_fonts_and_bundled_fallback_and_options(&caller_refs, RenderOptions::default())
        .unwrap();
    assert_eq!(
        fs::read(&caller_pdf).unwrap(),
        oxml_pdf::render_to_pdf_checked(&caller_layout.layout).unwrap()
    );

    // A nonempty caller list with the explicit system opt-in follows the
    // system column on all three commands and keeps caller priority.
    let caller_system_pdf = workspace.path.join("caller-system.pdf");
    let caller_system_stderr = assert_success_with_font_diagnostics(
        &cli(&[
            "convert",
            path_text(&input),
            "--to",
            "pdf",
            "--font-dir",
            path_text(&caller_fonts),
            "--system-fonts",
            "--output",
            path_text(&caller_system_pdf),
        ]),
        "caller system convert",
    );
    assert!(
        !caller_system_stderr.contains("FX195CallerOnly"),
        "caller face must satisfy the request without a substitution fact: {caller_system_stderr}"
    );
    let caller_system_layout = opened
        .layout_with_additional_fonts_and_options(&caller_refs, system)
        .unwrap();
    assert_eq!(
        fs::read(&caller_system_pdf).unwrap(),
        oxml_pdf::render_to_pdf_checked(&caller_system_layout.layout).unwrap()
    );

    let caller_system_render = workspace.path.join("caller-system-render");
    let caller_system_render_stderr = assert_success_with_font_diagnostics(
        &cli(&[
            "render",
            path_text(&input),
            "--font-dir",
            path_text(&caller_fonts),
            "--system-fonts",
            "--output-dir",
            path_text(&caller_system_render),
            "--dpi",
            "24",
        ]),
        "caller system render",
    );
    assert_eq!(caller_system_render_stderr, caller_system_stderr);
    assert_eq!(
        fs::read(caller_system_render.join("input_page1.png")).unwrap(),
        opened
            .render_page_to_png_with_fonts_and_options(0, 24.0, &caller_refs, system)
            .unwrap()
            .unwrap()
    );

    let caller_system_layout_json = cli(&[
        "layout",
        path_text(&input),
        "--font-dir",
        path_text(&caller_fonts),
        "--system-fonts",
        "--json",
    ]);
    assert_success(&caller_system_layout_json, "caller system layout");
    let caller_system_layout_json: Value =
        serde_json::from_slice(&caller_system_layout_json.stdout).unwrap();
    assert_eq!(
        caller_system_layout_json["page_count"],
        caller_system_layout.layout.pages.len()
    );

    for (name, caller, system_fonts) in [
        ("bundled-image", false, false),
        ("caller-image", true, false),
        ("system-image", false, true),
        ("caller-system-image", true, true),
    ] {
        let output = workspace.path.join(format!("{name}.png"));
        let mut args = vec![
            "convert",
            path_text(&input),
            "--to",
            "png",
            "--dpi",
            "24",
            "--output",
            path_text(&output),
        ];
        if caller {
            args.extend(["--font-dir", path_text(&caller_fonts)]);
        }
        if system_fonts {
            args.push("--system-fonts");
        }
        assert_success_with_font_diagnostics(&cli(&args), name);
        let options = RenderOptions {
            use_system_fonts: system_fonts,
            ..RenderOptions::default()
        };
        let expected = if caller {
            let layout = if system_fonts {
                opened
                    .layout_with_additional_fonts_and_options(&caller_refs, options)
                    .unwrap()
            } else {
                opened
                    .layout_with_fonts_and_bundled_fallback_and_options(&caller_refs, options)
                    .unwrap()
            };
            oxml_pdf::render_page_to_png(&layout.layout, 0, 24.0).unwrap()
        } else {
            opened
                .render_page_to_png_with_options(0, 24.0, options)
                .unwrap()
                .unwrap()
        };
        assert_eq!(fs::read(output).unwrap(), expected, "{name}");
    }
}

#[test]
fn fx281_cli_chart_tables_and_separate_read_diagnostics() {
    let workspace = TempWorkspace::new("fx281-chart-export");
    let input = workspace.path.join("source.docx");
    let data = rdocx::ChartData {
        categories: vec!["Q1".into(), "Q2".into()],
        series: vec![rdocx::ChartSeries::new("Zeta region", vec![1150.0, 1820.0])],
        ..Default::default()
    };
    let mut document = Document::new();
    document.add_paragraph("Body retained");
    document
        .add_chart(
            rdocx::ChartKind::Bar,
            rdocx::Length::inches(5.0),
            rdocx::Length::inches(3.0),
            &data,
        )
        .unwrap();
    document.save(&input).unwrap();
    let mut package = OpcPackage::open(&input).unwrap();
    let rel = package
        .get_part_rels("/word/document.xml")
        .unwrap()
        .items
        .iter()
        .find(|rel| rel.rel_type == rel_types::CHART)
        .unwrap()
        .clone();
    let part = OpcPackage::resolve_rel_target("/word/document.xml", &rel.target);
    let original = String::from_utf8(package.get_part(&part).unwrap().to_vec()).unwrap();
    let title =
        "<c:title><c:tx><c:rich><a:p><a:r><a:t>Quarter</a:t></a:r></a:p></c:rich></c:tx></c:title>";
    let titled = original.replace("<c:chart>", &format!("<c:chart>{title}"));
    assert_ne!(titled, original);
    package.set_part(&part, titled.as_bytes().to_vec());
    package.save(&input).unwrap();
    for format in ["html", "md"] {
        let output = workspace.path.join(format!("success.{format}"));
        let result = cli(&[
            "convert",
            input.to_str().unwrap(),
            "--to",
            format,
            "--output",
            output.to_str().unwrap(),
        ]);
        assert!(
            result.status.success(),
            "{}",
            String::from_utf8_lossy(&result.stderr)
        );
        let text = fs::read_to_string(output).unwrap().replace("&#32;", " ");
        for token in ["Quarter", "Q1", "Zeta region", "1150"] {
            assert!(text.contains(token), "{text}");
        }
        assert!(!String::from_utf8_lossy(&result.stderr).contains("chart table omitted"));
    }
    package.set_part(&part, br#"<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart/></c:chartSpace>"#.to_vec());
    package.save(&input).unwrap();
    for format in ["html", "md"] {
        let output = workspace.path.join(format!("omitted.{format}"));
        let result = cli(&[
            "convert",
            input.to_str().unwrap(),
            "--to",
            format,
            "--output",
            output.to_str().unwrap(),
        ]);
        assert!(
            result.status.success(),
            "{}",
            String::from_utf8_lossy(&result.stderr)
        );
        let text = fs::read_to_string(output).unwrap();
        assert!(!text.contains("Zeta region") && !text.contains("chart table omitted"));
        assert_eq!(
            String::from_utf8_lossy(&result.stderr)
                .matches("chart table omitted:")
                .count(),
            1
        );
    }
}

fn issue432_text_box_options() -> rdocx::TextBoxOptions {
    rdocx::TextBoxOptions {
        width: rdocx::Length::pt(120.0),
        height: rdocx::Length::pt(40.0),
        anchor: rdocx::PictureAnchor {
            horizontal_relative_from: rdocx::DrawingHorizontalRelativeFrom::Column,
            horizontal_offset: rdocx::Length::pt(12.0),
            horizontal_alignment: None,
            vertical_relative_from: rdocx::DrawingVerticalRelativeFrom::Paragraph,
            vertical_offset: rdocx::Length::pt(6.0),
            vertical_alignment: None,
            wrap: rdocx::DrawingWrap::Square,
            distance_top: rdocx::Length::pt(0.0),
            distance_bottom: rdocx::Length::pt(0.0),
            distance_left: rdocx::Length::pt(0.0),
            distance_right: rdocx::Length::pt(0.0),
            relative_height: 1,
            behind_text: false,
        },
        rotation_degrees: 0.0,
        text_direction: rdocx::TextBoxDirection::Horizontal,
        fill_color: None,
    }
}

#[test]
fn issue432_cli_text_and_expected_replacement_agree_without_chart_mutation() {
    for chart in [true, false] {
        let workspace = TempWorkspace::new("issue432-agreement");
        let input = workspace.path.join("input.docx");
        let output = workspace.path.join("output.docx");
        let mut document = Document::new();
        document.add_paragraph("North body");
        let expected = if chart {
            let data = rdocx::ChartData {
                categories: vec!["North".into(), "South".into()],
                series: vec![rdocx::ChartSeries::new("Sales", vec![1.0, 2.0])],
                ..Default::default()
            };
            document
                .add_chart(
                    rdocx::ChartKind::Bar,
                    rdocx::Length::inches(3.0),
                    rdocx::Length::inches(2.0),
                    &data,
                )
                .unwrap();
            1
        } else {
            document.set_header("North header");
            document.set_footer("North footer");
            for kind in [
                rdocx::StoryKind::Body,
                rdocx::StoryKind::Header,
                rdocx::StoryKind::Footer,
            ] {
                let story = document
                    .stories()
                    .unwrap()
                    .into_iter()
                    .find(|story| story.kind() == kind)
                    .unwrap();
                document
                    .add_text_box_to_story(&story, "North textbox", issue432_text_box_options())
                    .unwrap();
            }
            6
        };
        document.save(&input).unwrap();
        let plain = cli(&["text", path_text(&input)]);
        assert_success(&plain, "issue432 text");
        assert_eq!(
            String::from_utf8(plain.stdout)
                .unwrap()
                .matches("North")
                .count(),
            expected
        );
        let json = cli(&["text", path_text(&input), "--json"]);
        assert_success(&json, "issue432 JSON");
        let value: Value = serde_json::from_slice(&json.stdout).unwrap();
        assert_eq!(value["scope"], "all-supported-stories");
        let body_count = value["paragraphs"]
            .as_array()
            .unwrap()
            .iter()
            .map(|paragraph| paragraph["text"].as_str().unwrap().matches("North").count())
            .sum::<usize>();
        let story_count = value["stories"]
            .as_array()
            .unwrap()
            .iter()
            .flat_map(|story| story["items"].as_array().unwrap())
            .map(|item| item["text"].as_str().unwrap().matches("North").count())
            .sum::<usize>();
        assert_eq!(body_count + story_count, expected);
        let replaced = cli(&[
            "replace",
            path_text(&input),
            "-p",
            "North",
            "-v",
            "NORTH",
            "--expect",
            &expected.to_string(),
            "-o",
            path_text(&output),
        ]);
        assert_success(&replaced, "issue432 replace --expect");
        let plain = cli(&["text", path_text(&output)]);
        assert_success(&plain, "issue432 reopened text");
        assert_eq!(
            String::from_utf8(plain.stdout)
                .unwrap()
                .matches("NORTH")
                .count(),
            expected
        );
        assert_eq!(
            Document::open(&output)
                .unwrap()
                .text_report()
                .text
                .matches("NORTH")
                .count(),
            expected
        );
    }
}

fn issue434_revision_text_fixture(path: &Path) {
    write_document(path, &["thirty", "sixty", "Late fees apply."]);
    rewrite_run(path, "thirty", |run| {
        format!(
            r#"<w:del w:id="101" w:author="Fixture" w:date="2026-11-03T00:00:00Z">{}</w:del>"#,
            run.replace("<w:t", "<w:delText")
                .replace("</w:t>", "</w:delText>")
        )
    });
    rewrite_run(path, "sixty", |run| {
        format!(
            r#"<w:ins w:id="102" w:author="Fixture" w:date="2026-11-03T00:00:00Z">{run}</w:ins>"#
        )
    });
    rewrite_run(path, "Late fees apply.", |run| {
        assert!(run.starts_with("<w:r>"));
        run.replacen("<w:r>",r#"<w:r><w:rPr><w:b/><w:rPrChange w:id="103" w:author="Fixture" w:date="2026-11-03T00:00:00Z"><w:rPr><w:i/></w:rPr></w:rPrChange></w:rPr>"#,1)
    });
    assert_eq!(
        Document::open(path)
            .unwrap()
            .story_revisions()
            .unwrap()
            .len(),
        3
    );
}

#[test]
fn issue434_revision_list_exposes_owned_text_without_rewriting_source() {
    let workspace = TempWorkspace::new("issue434-text");
    let input = workspace.path.join("revisions.docx");
    issue434_revision_text_fixture(&input);
    let before = fs::read(&input).unwrap();
    let mut native = Document::open(&input).unwrap();
    let held = native.story_revisions().unwrap();
    assert_eq!(
        held.iter()
            .map(|revision| revision.text())
            .collect::<Vec<_>>(),
        ["thirty", "sixty", "Late fees apply."]
    );
    let saved = workspace.path.join("snapshot-saved.docx");
    native.save(&saved).unwrap();
    assert_eq!(
        Document::open(&saved).unwrap().story_revisions().unwrap(),
        held
    );
    assert_eq!(native.accept_all().unwrap(), 3);
    assert!(native.story_revisions().unwrap().is_empty());
    assert_eq!(
        held.iter()
            .map(|revision| revision.text())
            .collect::<Vec<_>>(),
        ["thirty", "sixty", "Late fees apply."]
    );
    let output = cli(&["revision", "list", path_text(&input), "--json"]);
    assert_success(&output, "revision text JSON");
    let value: Value = serde_json::from_slice(&output.stdout).unwrap();
    let records = value["revisions"].as_array().unwrap();
    assert_eq!(records.len(), 3);
    assert_eq!(
        records
            .iter()
            .map(|r| r["text"].as_str())
            .collect::<Vec<_>>(),
        vec![Some("thirty"), Some("sixty"), Some("Late fees apply.")]
    );
    assert_eq!(fs::read(&input).unwrap(), before);
}

#[test]
fn issue434_revision_kinds_match_python_without_changing_story_labels_or_tsv_columns() {
    let workspace = TempWorkspace::new("issue434-kinds");
    let input = workspace.path.join("revisions.docx");
    issue434_revision_text_fixture(&input);
    let before = fs::read(&input).unwrap();
    let output = cli(&["revision", "list", path_text(&input), "--json"]);
    assert_success(&output, "revision kind JSON");
    let value: Value = serde_json::from_slice(&output.stdout).unwrap();
    let records = value["revisions"].as_array().unwrap();
    assert_eq!(
        records
            .iter()
            .map(|r| r["kind"].as_str().unwrap())
            .collect::<Vec<_>>(),
        vec!["deletion", "insertion", "run_property_change"]
    );
    let output = cli(&["revision", "list", path_text(&input)]);
    assert_success(&output, "human revision list");
    let text = String::from_utf8(output.stdout).unwrap();
    let rows = text
        .lines()
        .map(|line| line.split('\t').collect::<Vec<_>>())
        .collect::<Vec<_>>();
    assert_eq!(rows.len(), 3);
    assert!(rows.iter().all(|row| row.len() == 7 && row[4] == "body"));
    assert_eq!(rows[2][3], "run_property_change");
    assert_eq!(fs::read(&input).unwrap(), before);
}

#[test]
fn issue430_compare_note_creation_listing_and_destination_cleanup() {
    let temp = TempWorkspace::new("issue430-note-lifecycle");
    let old = temp.path.join("old.docx");
    let new = temp.path.join("new.docx");
    let pending = temp.path.join("pending.docx");
    let accepted = temp.path.join("accepted.docx");
    let rejected = temp.path.join("rejected.docx");
    let mut original = Document::new();
    original.add_paragraph("seller");
    original.add_paragraph("payment");
    original.save(&old).unwrap();
    let mut edited = Document::open(&old).unwrap();
    let id = edited.add_footnote("note");
    edited.paragraph_mut(0).unwrap().add_footnote_ref(id);
    edited.save(&new).unwrap();
    compare_record(&old, &new, &pending, &[]);
    let listed = cli(&["revision", "list", path_text(&pending), "--json"]);
    assert_success(&listed, "issue430 list");
    let value: Value = serde_json::from_slice(&listed.stdout).unwrap();
    let records = value["revisions"].as_array().unwrap();
    assert!(records.iter().any(|row| row["story"]["kind"] == "footnote"));
    for (operation, destination, count, present) in [
        ("accept", &accepted, 1, true),
        ("reject", &rejected, 0, false),
    ] {
        let resolved = cli(&[
            "revision",
            operation,
            path_text(&pending),
            "--output",
            path_text(destination),
            "--json",
        ]);
        assert_success(&resolved, "issue430 resolution");
        let value: Value = serde_json::from_slice(&resolved.stdout).unwrap();
        assert_eq!(value["resolved"].as_u64(), Some(records.len() as u64));
        let mut doc = Document::open(destination).unwrap();
        assert_eq!(doc.footnotes().len(), count);
        assert!(doc.text().contains("payment"));
        let package =
            OpcPackage::from_reader(std::io::Cursor::new(doc.to_bytes().unwrap())).unwrap();
        assert_eq!(package.contains_part("/word/footnotes.xml"), present);
        assert!(
            package
                .parts
                .values()
                .all(|xml| !String::from_utf8_lossy(xml).contains("_rdocxCmpNoteF"))
        );
    }
}

// Stored ZIP fixture construction bypasses the serializer's intentional refusal
// so the CLI receives actual damaged source bytes, including correct CRCs.
fn issue435_raw_package_zip(package: &OpcPackage, part: &str, duplicate: bool) -> Vec<u8> {
    let mut entries = vec![
        (
            "[Content_Types].xml".to_owned(),
            package.content_types.to_xml().unwrap(),
        ),
        (
            "_rels/.rels".to_owned(),
            package.package_rels.to_xml().unwrap(),
        ),
    ];
    for (owner, relationships) in &package.part_rels {
        let (directory, file) = owner.trim_start_matches('/').rsplit_once('/').unwrap();
        entries.push((
            format!("{directory}/_rels/{file}.rels"),
            relationships.to_xml().unwrap(),
        ));
    }
    for (name, data) in &package.parts {
        let mut data = data.to_vec();
        if name == part && !duplicate {
            let offset = data
                .windows(b"Issue435 seed".len())
                .position(|text| text == b"Issue435 seed")
                .unwrap();
            data[offset] = 1;
        }
        entries.push((name.trim_start_matches('/').to_owned(), data));
    }
    if duplicate {
        entries.push((
            part.trim_start_matches('/').to_owned(),
            package.get_part(part).unwrap().to_vec(),
        ));
    }
    entries.sort_by(|left, right| left.0.cmp(&right.0));
    let mut output = Vec::new();
    let mut central = Vec::new();
    for (name, data) in &entries {
        let offset = output.len() as u32;
        let mut crc = !0u32;
        for byte in data {
            crc ^= u32::from(*byte);
            for _ in 0..8 {
                crc = (crc >> 1) ^ (0xedb8_8320 & 0u32.wrapping_sub(crc & 1));
            }
        }
        let crc = !crc;
        let size = data.len() as u32;
        let length = name.len() as u16;
        output.extend_from_slice(b"PK\x03\x04");
        for value in [20u16, 0, 0, 0, 0] {
            output.extend_from_slice(&value.to_le_bytes());
        }
        for value in [crc, size, size] {
            output.extend_from_slice(&value.to_le_bytes());
        }
        output.extend_from_slice(&length.to_le_bytes());
        output.extend_from_slice(&0u16.to_le_bytes());
        output.extend_from_slice(name.as_bytes());
        output.extend_from_slice(data);
        central.extend_from_slice(b"PK\x01\x02");
        for value in [20u16, 20, 0, 0, 0, 0] {
            central.extend_from_slice(&value.to_le_bytes());
        }
        for value in [crc, size, size] {
            central.extend_from_slice(&value.to_le_bytes());
        }
        for value in [length, 0, 0, 0, 0] {
            central.extend_from_slice(&value.to_le_bytes());
        }
        central.extend_from_slice(&0u32.to_le_bytes());
        central.extend_from_slice(&offset.to_le_bytes());
        central.extend_from_slice(name.as_bytes());
    }
    let start = output.len() as u32;
    let size = central.len() as u32;
    output.extend_from_slice(&central);
    output.extend_from_slice(b"PK\x05\x06");
    for value in [0u16, 0, entries.len() as u16, entries.len() as u16] {
        output.extend_from_slice(&value.to_le_bytes());
    }
    for value in [size, start] {
        output.extend_from_slice(&value.to_le_bytes());
    }
    output.extend_from_slice(&0u16.to_le_bytes());
    output
}

#[test]
fn issue435_cli_reports_shared_package_faults_and_preserves_input() {
    let temp = TempWorkspace::new("issue435-shared");
    let mut document = Document::new();
    document.add_paragraph("Issue435 seed");
    let source = document.to_bytes().unwrap();
    let package = OpcPackage::from_reader(std::io::Cursor::new(&source)).unwrap();
    for duplicate in [false, true] {
        let bytes = issue435_raw_package_zip(&package, "/word/document.xml", duplicate);
        let input = temp.path.join(if duplicate {
            "duplicate.docx"
        } else {
            "forbidden.docx"
        });
        fs::write(&input, &bytes).unwrap();
        for command in ["validate", "text"] {
            let output = cli(&[command, path_text(&input)]);
            assert!(!output.status.success());
            let message = format!(
                "{}{}",
                String::from_utf8_lossy(&output.stdout),
                String::from_utf8_lossy(&output.stderr)
            );
            assert!(message.contains("word/document.xml"), "{message}");
            assert!(
                message.to_ascii_lowercase().contains(if duplicate {
                    "duplicate"
                } else {
                    "u+0001"
                }),
                "{message}"
            );
            assert_eq!(fs::read(&input).unwrap(), bytes);
        }
    }
    let help = cli(&["validate", "--help"]);
    let help = String::from_utf8(help.stdout).unwrap();
    assert!(help.contains("not a full schema validator"), "{help}");
}

#[test]
fn issue435_cli_subset_and_repeated_bookmarks_match_library_validation() {
    let temp = TempWorkspace::new("issue435-word-subset");
    let mut document = Document::new();
    document.add_paragraph("seed");
    let source = document.to_bytes().unwrap();
    for (body, expected, readable) in [
        ("<w:p><w:bogus/></w:p>", "w:bogus", false),
        (
            "<w:p><w:bookmarkStart w:id='2' w:name='first'/><w:r><w:t>first</w:t></w:r><w:bookmarkEnd w:id='2'/><w:bookmarkStart w:id='2' w:name='second'/><w:r><w:t>second</w:t></w:r><w:bookmarkEnd w:id='2'/></w:p>",
            "bookmark id 2",
            true,
        ),
    ] {
        let mut package = OpcPackage::from_reader(std::io::Cursor::new(&source)).unwrap();
        let xml = format!(
            "<w:document xmlns:w='http://schemas.openxmlformats.org/wordprocessingml/2006/main'><w:body>{body}</w:body></w:document>"
        );
        package.set_part("/word/document.xml", xml.into_bytes());
        let input = temp.path.join("subset.docx");
        package.save(&input).unwrap();
        let before = fs::read(&input).unwrap();
        let report = rdocx::validate_document_file(&input).unwrap();
        let output = cli(&["validate", path_text(&input)]);
        assert!(!output.status.success());
        assert!(!report.is_valid());
        let message = String::from_utf8_lossy(&output.stdout);
        assert!(message.contains(expected), "{message}");
        if readable {
            assert_success(&cli(&["text", path_text(&input)]), "repeated bookmark text");
        }
        assert_eq!(fs::read(&input).unwrap(), before);
    }
}

#[test]
fn issue434_compare_equal_splits_and_word_revision_text() {
    let temp = TempWorkspace::new("issue434-splits");
    let original = temp.path.join("original.docx");
    let edited = temp.path.join("edited.docx");
    write_document(&original, &["invoice thirty days"]);
    let mut split = rdocx::Document::new();
    let mut paragraph = split.add_paragraph("invoi");
    paragraph.add_run("ce thirty days");
    drop(paragraph);
    split.save(&edited).unwrap();
    for granularity in ["run", "word", "character"] {
        let redline = temp.path.join(format!("equal-{granularity}.docx"));
        let record = compare_record(
            &original,
            &edited,
            &redline,
            &["--granularity", granularity],
        );
        assert_eq!(record["main_story_revisions"], 0);
    }
    split
        .paragraph_mut(0)
        .unwrap()
        .run_mut(1)
        .unwrap()
        .set_text("ce sixty days");
    split.save(&edited).unwrap();
    let redline = temp.path.join("changed.docx");
    let record = compare_record(&original, &edited, &redline, &["--granularity", "word"]);
    assert_eq!(record["main_story_revisions"], 2);
    let output = cli(&["revision", "list", path_text(&redline), "--json"]);
    assert_success(&output, "revision list --json");
    let value: Value = serde_json::from_slice(&output.stdout).unwrap();
    let revisions = value
        .as_array()
        .or_else(|| value.get("revisions").and_then(Value::as_array))
        .unwrap();
    assert_eq!(
        revisions
            .iter()
            .map(|r| r["kind"].as_str().unwrap())
            .collect::<Vec<_>>(),
        ["deletion", "insertion"]
    );
    assert_eq!(
        revisions
            .iter()
            .map(|r| r["text"].as_str().unwrap())
            .collect::<Vec<_>>(),
        ["thirty", "sixty"]
    );

    let compact_original = temp.path.join("compact-original.docx");
    let compact_edited = temp.path.join("compact-edited.docx");
    let compact_redline = temp.path.join("compact-redline.docx");
    write_document(&compact_original, &["Pay within thirty days."]);
    write_document(&compact_edited, &["Pay within sixty days."]);
    let original_bytes = fs::read(&compact_original).unwrap();
    let edited_bytes = fs::read(&compact_edited).unwrap();
    let record = compare_record(
        &compact_original,
        &compact_edited,
        &compact_redline,
        &["--granularity", "word"],
    );
    assert_eq!(record["main_story_revisions"], 2);
    let xml = package_part_text(&compact_redline, "/word/document.xml");
    assert_eq!(xml.matches("<w:r>").count(), 4);
    assert_eq!(xml.matches("<w:t").count(), 3);
    assert_eq!(xml.matches("<w:delText").count(), 1);
    let listed = cli(&["revision", "list", path_text(&compact_redline), "--json"]);
    assert_success(&listed, "compact revision list");
    let records: Value = serde_json::from_slice(&listed.stdout).unwrap();
    let records = records
        .as_array()
        .or_else(|| records.get("revisions").and_then(Value::as_array))
        .unwrap();
    assert_eq!(
        records
            .iter()
            .map(|r| (r["kind"].as_str().unwrap(), r["text"].as_str().unwrap()))
            .collect::<Vec<_>>(),
        [("deletion", "thirty"), ("insertion", "sixty")]
    );
    for (action, expected) in [
        ("accept", "Pay within sixty days."),
        ("reject", "Pay within thirty days."),
    ] {
        let output = temp.path.join(format!("compact-{action}.docx"));
        assert_success(
            &cli(&[
                "revision",
                action,
                path_text(&compact_redline),
                "--output",
                path_text(&output),
            ]),
            "compact resolution",
        );
        let reopened = Document::open(&output).unwrap();
        assert!(reopened.revisions().is_empty());
        assert_eq!(reopened.paragraphs()[0].text(), expected);
    }
    assert_eq!(fs::read(&compact_original).unwrap(), original_bytes);
    assert_eq!(fs::read(&compact_edited).unwrap(), edited_bytes);
}

#[test]
fn fx285_reply_shared_source_keeps_atomic_publication() {
    let temp = TempWorkspace::new("fx285-reply");
    let input = if let Some(path) = std::env::var_os("RDOCX_FX285_SHARED_INPUT") {
        PathBuf::from(path)
    } else {
        let path = temp.path.join("source.docx");
        let mut document = Document::new();
        document.add_paragraph("thirty");
        assert_eq!(
            document
                .add_comment_on_text("thirty", 0, "Ada", None, "root", None)
                .unwrap(),
            0
        );
        document.save(&path).unwrap();
        path
    };
    let shared = std::env::var_os("RDOCX_FX285_SHARED_INPUT").is_some();
    let output = if shared {
        PathBuf::from(
            std::env::var_os("RDOCX_FX285_CLI_OUTPUT")
                .expect("shared qualification needs CLI output"),
        )
    } else {
        temp.path.join("reply.docx")
    };
    let source = fs::read(&input).unwrap();
    let result = cli(&[
        "comment",
        "reply",
        path_text(&input),
        "--id",
        "0",
        "--author",
        "Ben",
        "--initials",
        "B",
        "--text",
        "one\ntwo",
        "--date",
        "2026-09-29T10:45:00Z",
        "--output",
        path_text(&output),
        "--json",
    ]);
    assert_success(&result, "shared-source reply");
    let record: Value = serde_json::from_slice(&result.stdout).unwrap();
    assert_eq!(record["comment_id"], 1);
    assert_eq!(record["parent_id"], 0);
    let document = Document::open(&output).unwrap();
    let comments = document.comments();
    assert_eq!(comments.len(), 2);
    assert_eq!(
        (comments[0].id(), comments[0].author(), comments[0].text()),
        (0, Some("Ada"), "root".to_owned())
    );
    assert_eq!(
        (
            comments[1].id(),
            comments[1].parent_id(),
            comments[1].author(),
            comments[1].initials(),
            comments[1].date(),
            comments[1].text()
        ),
        (
            1,
            Some(0),
            Some("Ben"),
            Some("B"),
            Some("2026-09-29T10:45:00Z"),
            "one\ntwo".to_owned()
        )
    );
    assert_eq!(
        comments[1].anchor_text().unwrap().as_deref(),
        Some("thirty")
    );
    let sentinel_path = temp.path.join("refused.docx");
    fs::write(&sentinel_path, b"existing output sentinel").unwrap();
    let rejected = cli(&[
        "comment",
        "reply",
        path_text(&input),
        "--id",
        "999",
        "--author",
        "Ben",
        "--initials",
        "B",
        "--text",
        "one\ntwo",
        "--date",
        "2026-09-29T10:45:00Z",
        "--output",
        path_text(&sentinel_path),
    ]);
    assert_eq!(rejected.status.code(), Some(1));
    assert_eq!(
        String::from_utf8(rejected.stderr).unwrap(),
        "Error: comment id 999 does not exist\n"
    );
    assert!(rejected.stdout.is_empty());
    assert_eq!(
        fs::read(sentinel_path).unwrap(),
        b"existing output sentinel"
    );
    assert_eq!(fs::read(input).unwrap(), source);
}

fn fx309_original_parts() -> [(&'static str, &'static str); 5] {
    [
        (
            "[Content_Types].xml",
            r#"<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/></Types>"#,
        ),
        (
            "_rels/.rels",
            r#"<?xml version="1.0" encoding="utf-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#,
        ),
        (
            "word/_rels/document.xml.rels",
            r#"<?xml version="1.0" encoding="utf-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdH" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/></Relationships>"#,
        ),
        (
            "word/header1.xml",
            r#"<?xml version="1.0" encoding="utf-8"?><w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:r><w:t>Header text</w:t></w:r></w:p></w:hdr>"#,
        ),
        (
            "word/document.xml",
            r#"<?xml version="1.0" encoding="utf-8"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:body><w:p><w:r><w:t>Body text</w:t></w:r></w:p><w:sectPr><w:headerReference w:type="default" r:id="rIdH"/></w:sectPr></w:body></w:document>"#,
        ),
    ]
}

fn fx309_original_input(case: usize) -> Vec<u8> {
    use std::io::Cursor;
    let names = [
        "original-none.docx",
        "original-main.docx",
        "original-header.docx",
    ];
    let input = if let Ok(directory) = std::env::var("RDOCX_FX309_INPUT_DIR") {
        // Local/final configured qualification consumes the frozen exact reporter
        // packages. Their complete five-member bytes are authenticated externally.
        std::fs::read(std::path::Path::new(&directory).join(names[case]))
            .expect("frozen original factory input")
    } else {
        // Self-contained transport derivative, not reporter ZIP byte identity.
        // Public OPC models serialize equivalent content types. The two story
        // parts and parsed relationship sources retain the literal original bytes.
        let mut package = OpcPackage::new();
        for (name, xml) in fx309_original_parts() {
            let mut raw = Vec::new();
            if (case == 1 && name == "word/document.xml")
                || (case == 2 && name == "word/header1.xml")
            {
                raw.extend_from_slice(b"\xef\xbb\xbf");
            }
            raw.extend_from_slice(xml.as_bytes());
            match name {
                "[Content_Types].xml" => {
                    package.content_types = oxml_opc::ContentTypes::from_xml(&raw).unwrap()
                }
                "_rels/.rels" => {
                    package.package_rels = oxml_opc::Relationships::from_xml(&raw).unwrap()
                }
                "word/_rels/document.xml.rels" => package.set_part_rels(
                    "/word/document.xml",
                    oxml_opc::Relationships::from_xml(&raw).unwrap(),
                ),
                _ => package.set_part(&format!("/{name}"), raw),
            }
        }
        let mut output = Cursor::new(Vec::new());
        package.write_to(&mut output).unwrap();
        output.into_inner()
    };
    let package = OpcPackage::from_reader(Cursor::new(&input)).unwrap();
    assert_eq!(package.parts.len(), 2);
    assert!(
        package.contains_part("/word/document.xml") && package.contains_part("/word/header1.xml")
    );
    assert_eq!(package.part_rels.len(), 1);
    assert!(package.get_part_rels("/word/document.xml").is_some());
    // One content-types entry, root .rels, document .rels and exactly two parts.
    // Metadata model equality is deliberate. No raw CT-source accessor is public.
    for (name, xml) in fx309_original_parts() {
        let mut expected = Vec::new();
        if (case == 1 && name == "word/document.xml") || (case == 2 && name == "word/header1.xml") {
            expected.extend_from_slice(b"\xef\xbb\xbf");
        }
        expected.extend_from_slice(xml.as_bytes());
        match name {
            "[Content_Types].xml" => assert_eq!(
                package.content_types,
                oxml_opc::ContentTypes::from_xml(&expected).unwrap()
            ),
            "_rels/.rels" => assert_eq!(package.package_rels.to_xml().unwrap(), expected),
            "word/_rels/document.xml.rels" => assert_eq!(
                package
                    .get_part_rels("/word/document.xml")
                    .unwrap()
                    .to_xml()
                    .unwrap(),
                expected
            ),
            _ => assert_eq!(package.get_part(&format!("/{name}")).unwrap(), expected),
        }
    }
    input
}

#[test]
fn fx309_original_three_bom_selections_keep_cli_text_header() {
    let temp = TempWorkspace::new("fx309-text");
    for case in 0..3 {
        let source = fx309_original_input(case);
        let input = temp.path.join(format!("original-{case}.docx"));
        fs::write(&input, &source).unwrap();
        let output = cli(&["text", input.to_str().unwrap()]);
        assert!(
            output.status.success(),
            "{}",
            String::from_utf8_lossy(&output.stderr)
        );
        let body = String::from_utf8(output.stdout).unwrap();
        assert!(body.contains("Body text") && body.contains("Header text"));
        assert!(
            output.stderr.is_empty(),
            "{}",
            String::from_utf8_lossy(&output.stderr)
        );
        assert_eq!(fs::read(&input).unwrap(), source);
    }
}

#[test]
fn fx309_original_three_bom_selections_keep_cli_markdown_header() {
    let temp = TempWorkspace::new("fx309-markdown");
    for case in 0..3 {
        let source = fx309_original_input(case);
        let input = temp.path.join(format!("original-{case}.docx"));
        let destination = temp.path.join(format!("original-{case}.md"));
        fs::write(&input, &source).unwrap();
        let output = cli(&[
            "convert",
            input.to_str().unwrap(),
            "--to",
            "md",
            "-o",
            destination.to_str().unwrap(),
        ]);
        assert!(
            output.status.success(),
            "{}",
            String::from_utf8_lossy(&output.stderr)
        );
        let body = fs::read_to_string(&destination).unwrap();
        assert!(body.contains("Body text") && body.contains("Header text"));
        assert!(
            output.stderr.is_empty(),
            "{}",
            String::from_utf8_lossy(&output.stderr)
        );
        assert_eq!(fs::read(&input).unwrap(), source);
    }
}

#[test]
fn fx309_all_story_cli_keeps_valid_bom_related_text() {
    let temp = TempWorkspace::new("fx309-all-stories");
    let input = temp.path.join("all-stories.docx");
    write_every_story_fixture(&input);
    let mut package = OpcPackage::open(&input).unwrap();
    let names = package
        .parts
        .keys()
        .filter(|name| {
            name.starts_with("/word/")
                && name.ends_with(".xml")
                && (name.contains("header")
                    || name.contains("footer")
                    || name.contains("footnotes")
                    || name.contains("endnotes"))
        })
        .cloned()
        .collect::<Vec<_>>();
    assert!(!names.is_empty());
    for name in names {
        let mut source = b"\xef\xbb\xbf".to_vec();
        source.extend_from_slice(package.get_part(&name).unwrap());
        package.set_part(&name, source);
    }
    let mut zip = std::io::Cursor::new(Vec::new());
    package.write_to(&mut zip).unwrap();
    let source = zip.into_inner();
    fs::write(&input, &source).unwrap();
    let output = cli(&["text", input.to_str().unwrap()]);
    assert!(
        output.status.success(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    assert!(
        output.stderr.is_empty(),
        "{}",
        String::from_utf8_lossy(&output.stderr)
    );
    let text = String::from_utf8(output.stdout).unwrap();
    for expected in [
        "Body NEEDLE",
        "Header NEEDLE",
        "Footer NEEDLE",
        "Footnote NEEDLE",
        "Endnote NEEDLE",
    ] {
        assert!(text.contains(expected), "missing {expected}: {text}");
    }
    assert_eq!(fs::read(&input).unwrap(), source);
}

const FX287_WORD: &str = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const FX287_DATE: &str = "2026-11-05T00:00:00Z";

fn fx287_cli_input(case: &str) -> Vec<u8> {
    if let Ok(directory) = std::env::var("RDOCX_FX287_INPUT_DIR") {
        // Configured local/final runs use the actual six predecessor ZIPs.
        // The controller authenticates their complete ZIP/member identities.
        return fs::read(Path::new(&directory).join(format!("{case}.docx"))).unwrap();
    }
    // Self-contained public OPC metadata-serialization derivative. It preserves
    // the same literal story/relationship content, not the stdlib ZIP identity.
    let reference = |owner| format!("<w:r><w:footnoteReference w:id=\"{owner}\"/></w:r>");
    let paragraph = |text, owner: Option<i32>| {
        format!(
            "<w:p><w:r><w:t>{text}</w:t></w:r>{}</w:p>",
            owner.map(reference).unwrap_or_default()
        )
    };
    let owner = |id, text| {
        format!(
            "<w:footnote w:id=\"{id}\"><w:p><w:r><w:footnoteRef/><w:t>{text}</w:t></w:r></w:p></w:footnote>"
        )
    };
    let (body, notes) = match case {
        "addition-original" | "addition-edited" => {
            let edited = case == "addition-edited";
            (
                format!(
                    "{}{}{}",
                    paragraph("seller", Some(1)),
                    if edited {
                        paragraph("middle seller", Some(2))
                    } else {
                        String::new()
                    },
                    paragraph("payment", None)
                ),
                format!(
                    "{}{}",
                    owner(1, "original"),
                    if edited {
                        owner(2, "new")
                    } else {
                        String::new()
                    }
                ),
            )
        }
        "pending-two" | "pending-orphan" => {
            let (mut body, mut notes) = (
                format!(
                    r#"<w:p><w:bookmarkStart w:id="80" w:name="_rdocxCmpNoteF7P01B"/><w:bookmarkEnd w:id="80"/><w:ins w:id="1" w:author="A" w:date="{FX287_DATE}">{}</w:ins></w:p><w:p><w:bookmarkStart w:id="82" w:name="_rdocxCmpNoteF8P11B"/><w:bookmarkEnd w:id="82"/><w:ins w:id="10" w:author="B" w:date="{FX287_DATE}">{}</w:ins></w:p>{}"#,
                    reference(5),
                    reference(6),
                    paragraph("payment", None)
                ),
                format!(
                    r#"<w:footnote w:id="5"><w:p><w:pPr><w:rPr><w:ins w:id="2" w:author="A" w:date="{FX287_DATE}"/></w:rPr></w:pPr><w:ins w:id="3" w:author="A" w:date="{FX287_DATE}"><w:bookmarkStart w:id="81" w:name="_rdocxCmpNoteF7P01N"/><w:bookmarkEnd w:id="81"/><w:r><w:footnoteRef/><w:t>A note</w:t></w:r></w:ins></w:p></w:footnote><w:footnote w:id="6"><w:p><w:pPr><w:rPr><w:ins w:id="11" w:author="B" w:date="{FX287_DATE}"/></w:rPr></w:pPr><w:ins w:id="12" w:author="B" w:date="{FX287_DATE}"><w:r><w:footnoteRef/><w:t>B note</w:t></w:r></w:ins></w:p></w:footnote>"#
                ),
            );
            if case == "pending-orphan" {
                let first_end = body.find("</w:p>").unwrap() + "</w:p>".len();
                body.drain(..first_end);
                body = body.replace("_rdocxCmpNoteF8P11B", "_rdocxCmpNoteF8P01B");
                let first_end = notes.find("</w:footnote>").unwrap() + "</w:footnote>".len();
                notes.drain(..first_end);
            }
            (body, notes)
        }
        _ => panic!("closed CLI fixture case"),
    };
    let mut package = OpcPackage::new();
    package.content_types=oxml_opc::ContentTypes::from_xml(br#"<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>"#).unwrap();
    package.package_rels=oxml_opc::Relationships::from_xml(br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"#).unwrap();
    package.set_part_rels("/word/document.xml",oxml_opc::Relationships::from_xml(br#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="noteRel" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>"#).unwrap());
    package.set_part(
        "/word/document.xml",
        format!(
            r#"<w:document xmlns:w="{FX287_WORD}"><w:body>{body}<w:sectPr/></w:body></w:document>"#
        )
        .into_bytes(),
    );
    package.set_part(
        "/word/footnotes.xml",
        format!(r#"<w:footnotes xmlns:w="{FX287_WORD}">{notes}</w:footnotes>"#).into_bytes(),
    );
    let mut zip = std::io::Cursor::new(Vec::new());
    package.write_to(&mut zip).unwrap();
    zip.into_inner()
}

fn fx287_cli_settled(path: &Path, owners: &[i32]) {
    let document = Document::open(path).unwrap();
    assert!(document.story_revisions().unwrap().is_empty());
    let mut actual = document
        .footnotes()
        .into_iter()
        .map(|(id, _)| id)
        .collect::<Vec<_>>();
    actual.sort_unstable();
    assert_eq!(actual, owners);
    let package = OpcPackage::open(path).unwrap();
    for name in ["/word/document.xml", "/word/footnotes.xml"] {
        if let Some(raw) = package.get_part(name) {
            let text = std::str::from_utf8(raw).unwrap();
            assert!(!text.contains("_rdocxCmpNoteF") && !text.contains("_rdocxCmpN1F"));
        }
    }
}

#[test]
fn fx287_cli_forward_versioned_reference_interval_and_destinations() {
    let temp = TempWorkspace::new("fx287-forward");
    let original = fx287_cli_input("addition-original");
    let edited = fx287_cli_input("addition-edited");
    let input = temp.path.join("original.docx");
    let other = temp.path.join("edited.docx");
    let pending = temp.path.join("pending.docx");
    fs::write(&input, &original).unwrap();
    fs::write(&other, &edited).unwrap();
    let out = cli(&[
        "compare",
        path_text(&input),
        path_text(&other),
        "--author",
        "Issue430",
        "--timestamp",
        FX287_DATE,
        "--output",
        path_text(&pending),
        "--json",
    ]);
    assert_success(&out, "forward compare");
    let result: Value = serde_json::from_slice(&out.stdout).unwrap();
    let count = result["revisions"].as_u64().unwrap();
    assert!(count > 0);
    assert_eq!(result["diagnostics"], json!([]));
    let document = Document::open(&pending).unwrap();
    assert_eq!(document.story_revisions().unwrap().len(), count as usize);
    let package = OpcPackage::open(&pending).unwrap();
    let body = std::str::from_utf8(package.get_part("/word/document.xml").unwrap()).unwrap();
    let name = body
        .split("w:name=\"")
        .skip(1)
        .filter_map(|tail| tail.split_once('"').map(|(name, _)| name))
        .filter(|name| name.starts_with("_rdocxCmpN1F") && name.ends_with('B'))
        .collect::<Vec<_>>();
    assert_eq!(name.len(), 1);
    assert!(name[0].ends_with("P11D01O00000002B") && name[0].len() <= 37);
    let start = body.find(&format!("w:name=\"{}\"", name[0])).unwrap();
    let payload_start = start + body[start..].find("/>").unwrap() + 2;
    let rest = &body[payload_start..];
    let end = rest.find("<w:bookmarkEnd").unwrap();
    assert_eq!(&rest[..end], "<w:r><w:footnoteReference w:id=\"2\"/></w:r>");
    let wrapper = body[..start].rfind("<w:ins ").unwrap();
    assert!(!body[wrapper..start].contains("</w:ins>"));
    let note = std::str::from_utf8(package.get_part("/word/footnotes.xml").unwrap()).unwrap();
    assert!(note.contains(&format!("{}N", name[0].strip_suffix('B').unwrap())));
    for (mode, owners) in [("accept", &[1, 2][..]), ("reject", &[1][..])] {
        for selector in ["all", "author", "date"] {
            let output = temp.path.join(format!("{mode}-{selector}.docx"));
            let mut arguments = vec![
                "revision",
                mode,
                path_text(&pending),
                "--output",
                path_text(&output),
                "--json",
            ];
            match selector {
                "all" => {}
                "author" => arguments.extend(["--author", "Issue430"]),
                "date" => arguments.extend(["--start-date", FX287_DATE, "--end-date", FX287_DATE]),
                _ => unreachable!(),
            }
            let out = cli(&arguments);
            assert_success(&out, mode);
            assert_eq!(
                serde_json::from_slice::<Value>(&out.stdout).unwrap()["resolved"],
                count
            );
            fx287_cli_settled(&output, owners);
            assert!(Document::open(&output).unwrap().text().contains("payment"));
        }
    }
    assert_eq!(fs::read(&input).unwrap(), original);
    assert_eq!(fs::read(&other).unwrap(), edited);
}

#[test]
fn fx287_cli_independent_pending_work_and_atomic_partial_selection() {
    let temp = TempWorkspace::new("fx287-lifetime");
    let raw = fx287_cli_input("pending-two");
    let source = temp.path.join("source.docx");
    let after = temp.path.join("after-A.docx");
    let refused = temp.path.join("refused.docx");
    fs::write(&source, &raw).unwrap();
    let out = cli(&[
        "revision",
        "accept",
        path_text(&source),
        "--author",
        "A",
        "--output",
        path_text(&after),
        "--json",
    ]);
    assert_success(&out, "accept A");
    assert_eq!(
        serde_json::from_slice::<Value>(&out.stdout).unwrap()["resolved"],
        3
    );
    let current = fs::read(&after).unwrap();
    let document = Document::from_bytes(&current).unwrap();
    let revisions = document.story_revisions().unwrap();
    assert_eq!(revisions.len(), 3);
    assert!(revisions.iter().all(|revision| revision.author() == "B"));
    let package = OpcPackage::open(&after).unwrap();
    let body = std::str::from_utf8(package.get_part("/word/document.xml").unwrap()).unwrap();
    assert!(body.contains("_rdocxCmpNoteF7P01B") && body.contains("_rdocxCmpNoteF8P11B"));
    fs::write(&refused, b"owned sentinel").unwrap();
    let out = cli(&[
        "revision",
        "reject",
        path_text(&after),
        "--id",
        "11",
        "--output",
        path_text(&refused),
        "--json",
    ]);
    assert_eq!(out.status.code(), Some(1));
    assert!(
        String::from_utf8_lossy(&out.stderr).contains("cannot remove the final paragraph mark")
    );
    assert_eq!(fs::read(&refused).unwrap(), b"owned sentinel");
    assert_eq!(fs::read(&after).unwrap(), current);
    let output = temp.path.join("settled.docx");
    let out = cli(&[
        "revision",
        "accept",
        path_text(&after),
        "--author",
        "B",
        "--output",
        path_text(&output),
        "--json",
    ]);
    assert_success(&out, "accept B");
    assert_eq!(
        serde_json::from_slice::<Value>(&out.stdout).unwrap()["resolved"],
        3
    );
    fx287_cli_settled(&output, &[5, 6]);
    assert_eq!(fs::read(&source).unwrap(), raw);
}

#[test]
fn fx287_cli_numeric_noop_and_date_preserve_immediate_input() {
    let temp = TempWorkspace::new("fx287-selectors");
    let raw = fx287_cli_input("pending-orphan");
    let source = temp.path.join("orphan.docx");
    fs::write(&source, &raw).unwrap();
    let document = Document::open(&source).unwrap();
    assert_eq!(
        document
            .story_revisions()
            .unwrap()
            .iter()
            .map(|item| item.id())
            .collect::<Vec<_>>(),
        [10, 11, 12]
    );
    let noop = temp.path.join("noop.docx");
    // The CLI publishes every successful count through this same ordinary
    // serializer. Establish its no-action domain from the exact raw input,
    // without invoking a revision method or replacing the actual CLI input.
    let original_package = OpcPackage::open(&source).unwrap();
    let mut baseline_document = Document::open(&source).unwrap();
    let baseline_bytes = baseline_document.to_bytes_for_path(&noop).unwrap();
    let baseline_path = temp.path.join("native-publication-baseline.docx");
    fs::write(&baseline_path, &baseline_bytes).unwrap();
    let baseline_package = OpcPackage::open(&baseline_path).unwrap();
    for name in original_package.parts.keys() {
        assert_eq!(
            baseline_package.get_part(name),
            original_package.get_part(name),
            "ordinary publication must retain every original raw payload: {name}"
        );
    }
    assert_eq!(fs::read(&source).unwrap(), raw);
    let out = cli(&[
        "revision",
        "accept",
        path_text(&source),
        "--author",
        "Other",
        "--output",
        path_text(&noop),
        "--json",
    ]);
    assert_success(&out, "no-op Other");
    assert_eq!(
        serde_json::from_slice::<Value>(&out.stdout).unwrap()["resolved"],
        0
    );
    let noop_package = OpcPackage::open(&noop).unwrap();
    assert_eq!(noop_package.parts, baseline_package.parts);
    assert_eq!(
        noop_package.content_types.to_xml().unwrap(),
        baseline_package.content_types.to_xml().unwrap()
    );
    assert_eq!(
        noop_package.package_rels.to_xml().unwrap(),
        baseline_package.package_rels.to_xml().unwrap()
    );
    let mut actual_owners = noop_package.part_rels.keys().collect::<Vec<_>>();
    let mut baseline_owners = baseline_package.part_rels.keys().collect::<Vec<_>>();
    actual_owners.sort();
    baseline_owners.sort();
    assert_eq!(actual_owners, baseline_owners);
    for (owner, relationships) in &baseline_package.part_rels {
        assert_eq!(
            noop_package.get_part_rels(owner).unwrap().to_xml().unwrap(),
            relationships.to_xml().unwrap(),
            "ordinary publication relationships differ at {owner}"
        );
    }
    assert_eq!(fs::read(&source).unwrap(), raw);
    let first = temp.path.join("after-id.docx");
    let out = cli(&[
        "revision",
        "accept",
        path_text(&source),
        "--id",
        "10",
        "--output",
        path_text(&first),
        "--json",
    ]);
    assert_success(&out, "id10 ordinary acceptance");
    assert_eq!(
        serde_json::from_slice::<Value>(&out.stdout).unwrap()["resolved"],
        1
    );
    let first_bytes = fs::read(&first).unwrap();
    let fresh = Document::open(&first).unwrap();
    assert_eq!(
        fresh
            .story_revisions()
            .unwrap()
            .iter()
            .map(|item| item.id())
            .collect::<Vec<_>>(),
        [11, 12]
    );
    let sentinel = temp.path.join("refused.docx");
    fs::write(&sentinel, b"owned sentinel").unwrap();
    let out = cli(&[
        "revision",
        "reject",
        path_text(&first),
        "--id",
        "11",
        "--output",
        path_text(&sentinel),
        "--json",
    ]);
    assert_eq!(out.status.code(), Some(1));
    assert!(
        String::from_utf8_lossy(&out.stderr).contains("cannot remove the final paragraph mark")
    );
    assert_eq!(fs::read(&sentinel).unwrap(), b"owned sentinel");
    assert_eq!(fs::read(&first).unwrap(), first_bytes);
    let final_output = temp.path.join("date-settled.docx");
    let out = cli(&[
        "revision",
        "accept",
        path_text(&first),
        "--start-date",
        FX287_DATE,
        "--end-date",
        FX287_DATE,
        "--output",
        path_text(&final_output),
        "--json",
    ]);
    assert_success(&out, "date remaining2");
    assert_eq!(
        serde_json::from_slice::<Value>(&out.stdout).unwrap()["resolved"],
        2
    );
    fx287_cli_settled(&final_output, &[6]);
    assert_eq!(fs::read(&source).unwrap(), raw);
    // Configured execution consumes the same authenticated Word A bytes as the
    // Native/Python cases. The no-env legacy fallback is explicitly different.
    let legacy_raw = if let Ok(path) = std::env::var("RDOCX_FX287_ACTUAL_A") {
        fs::read(path).unwrap()
    } else {
        fx287_cli_input("pending-orphan")
    };
    let legacy = temp.path.join("legacy-A.docx");
    fs::write(&legacy, &legacy_raw).unwrap();
    let imported = Document::from_bytes(&legacy_raw).unwrap();
    let prior_count = imported.story_revisions().unwrap().len();
    assert!(prior_count > 0);
    let mut owners = imported
        .footnotes()
        .into_iter()
        .map(|(id, _)| id)
        .collect::<Vec<_>>();
    owners.sort_unstable();
    let accepted = temp.path.join("legacy-accepted.docx");
    let out = cli(&[
        "revision",
        "accept",
        path_text(&legacy),
        "--output",
        path_text(&accepted),
        "--json",
    ]);
    assert_success(&out, "legacy safe Accept");
    assert_eq!(
        serde_json::from_slice::<Value>(&out.stdout).unwrap()["resolved"],
        prior_count
    );
    fx287_cli_settled(&accepted, &owners);
    let edited_path = temp.path.join("legacy-edited.docx");
    if std::env::var("RDOCX_FX287_ACTUAL_A").is_ok() {
        let mut edited = Document::from_bytes(&legacy_raw).unwrap();
        assert_eq!(edited.replace_text("payment", "updated payment"), 1);
        edited.save(&edited_path).unwrap();
    } else {
        // Keep the fallback's raw root. Re-serializing it changes the held
        // paragraph's source scope, which is a generic existing-revision
        // refusal unrelated to note custody.
        let mut package = OpcPackage::from_reader(std::io::Cursor::new(&legacy_raw)).unwrap();
        let main = std::str::from_utf8(package.get_part("/word/document.xml").unwrap())
            .unwrap()
            .to_owned();
        assert_eq!(main.matches(">payment<").count(), 1);
        package.set_part(
            "/word/document.xml",
            main.replace(">payment<", ">updated payment<").into_bytes(),
        );
        let mut zip = std::io::Cursor::new(Vec::new());
        package.write_to(&mut zip).unwrap();
        fs::write(&edited_path, zip.into_inner()).unwrap();
    }
    let edited_bytes = fs::read(&edited_path).unwrap();
    let compared = temp.path.join("legacy-compared.docx");
    let out = cli(&[
        "compare",
        path_text(&legacy),
        path_text(&edited_path),
        "--author",
        "Other",
        "--timestamp",
        FX287_DATE,
        "--output",
        path_text(&compared),
        "--json",
    ]);
    assert_success(&out, "legacy unrelated compare");
    assert_eq!(
        serde_json::from_slice::<Value>(&out.stdout).unwrap()["diagnostics"],
        json!([])
    );
    assert!(
        Document::open(&compared)
            .unwrap()
            .text()
            .contains("updated payment")
    );
    assert_eq!(fs::read(&legacy).unwrap(), legacy_raw);
    assert_eq!(fs::read(&edited_path).unwrap(), edited_bytes);
}

#[test]
fn fx303_cli_open_preserves_input_with_opaque_source_and_payload() {
    let temp = TempWorkspace::new("fx303-neutral-open");
    let input = temp.path.join("opaque.docx");
    let mut seed = Document::new();
    seed.add_paragraph("F303 public Word");
    let mut package =
        OpcPackage::from_reader(std::io::Cursor::new(seed.to_bytes().unwrap())).unwrap();
    let original =
        String::from_utf8(package.get_part("/word/document.xml").unwrap().to_vec()).unwrap();
    let opaque = "<x:opaque xmlns:x='urn:fx303' key='raw&amp;value'><![CDATA[μ]]><!--kept--><?pi kept?>&amp;&#65;</x:opaque>";
    package.set_part(
        "/word/document.xml",
        original
            .replacen("</w:p>", &format!("{opaque}</w:p>"), 1)
            .into_bytes(),
    );
    package.set_part("/custom/f303.bin", vec![0x7f; 100_000]);
    package.save(&input).unwrap();
    let before = fs::read(&input).unwrap();
    let output = cli(&["inspect", path_text(&input), "--json"]);
    assert_success(&output, "F303 inspect");
    let value: Value = serde_json::from_slice(&output.stdout).unwrap();
    assert_eq!(value["paragraphs"], 1);
    assert_eq!(value["tables"], 0);
    assert_eq!(fs::read(&input).unwrap(), before);
}

#[test]
fn f302_direct_literal_forward_matches_current_native_on_same_input() {
    let temp = TempWorkspace::new("fx302-current-consumers");
    let input = temp.path.join("input.docx");
    let output = temp.path.join("cli.docx");
    let map = temp.path.join("map.json");
    let source = if let Some(path) = std::env::var_os("RDOCX_FX302_INPUT") {
        fs::read(path).unwrap()
    } else {
        write_document(&input, &["seed"]);
        let mut package = OpcPackage::open(&input).unwrap();
        package.set_part(
            "/word/document.xml",
            concat!(
                "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:body>",
                "<w:p><w:r><w:t> Xq Xz</w:t></w:r></w:p>",
                "<w:p><w:r><w:t>é:é</w:t></w:r></w:p>",
                "<w:p><w:r><w:t>A</w:t></w:r></w:p>",
                "</w:body></w:document>"
            ).as_bytes().to_vec(),
        );
        let mut buffer = std::io::Cursor::new(Vec::new());
        package.write_to(&mut buffer).unwrap();
        buffer.into_inner()
    };
    fs::write(&input, &source).unwrap();
    let mut native = Document::from_bytes(&source).unwrap();
    assert_eq!(
        native
            .paragraphs()
            .iter()
            .map(|paragraph| paragraph.text())
            .collect::<Vec<_>>(),
        [" Xq Xz", "é:é", "A"]
    );
    assert_eq!(
        native
            .try_replace_all_expected(&[
                (" X", "", Some(2)),
                ("é", "太", Some(2)),
                ("A", "AA", Some(1)),
                ("AA", "B", Some(1))
            ])
            .unwrap()
            .unwrap(),
        [2, 2, 1, 1]
    );
    let native_bytes = native.to_bytes().unwrap();
    fs::write(&map, r#"[{"placeholder":" X","value":"","expect":2},{"placeholder":"é","value":"太","expect":2},{"placeholder":"A","value":"AA","expect":1},{"placeholder":"AA","value":"B","expect":1}]"#).unwrap();
    let result = cli(&[
        "replace",
        path_text(&input),
        "--map",
        path_text(&map),
        "--output",
        path_text(&output),
        "--json",
    ]);
    assert_success(&result, "fx302 direct original-input map");
    assert_eq!(json_stdout(&result)["total_count"], 6);
    assert_eq!(fs::read(&input).unwrap(), source);
    let actual = OpcPackage::open(&output).unwrap();
    let reference = OpcPackage::from_reader(std::io::Cursor::new(&native_bytes)).unwrap();
    assert_eq!(actual.parts, reference.parts);
    assert_eq!(
        actual.content_types.to_xml().unwrap(),
        reference.content_types.to_xml().unwrap()
    );
    assert_eq!(
        actual.package_rels.to_xml().unwrap(),
        reference.package_rels.to_xml().unwrap()
    );
    let mut actual_owners = actual.part_rels.keys().collect::<Vec<_>>();
    let mut reference_owners = reference.part_rels.keys().collect::<Vec<_>>();
    actual_owners.sort();
    reference_owners.sort();
    assert_eq!(actual_owners, reference_owners);
    for owner in actual_owners {
        assert_eq!(
            actual.part_rels[owner].to_xml().unwrap(),
            reference.part_rels[owner].to_xml().unwrap()
        );
    }
    assert_eq!(
        Document::open(&output)
            .unwrap()
            .paragraphs()
            .iter()
            .map(|paragraph| paragraph.text())
            .collect::<Vec<_>>(),
        ["qz", "太:太", "B"]
    );
    if let Some(directory) = std::env::var_os("RDOCX_FX302_OUTPUT_DIR") {
        use std::io::Write;
        let directory = PathBuf::from(directory);
        let mut native_output = fs::OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(directory.join("native.docx"))
            .unwrap();
        native_output.write_all(&native_bytes).unwrap();
        let mut cli_output = fs::OpenOptions::new()
            .write(true)
            .create_new(true)
            .open(directory.join("cli.docx"))
            .unwrap();
        cli_output.write_all(&fs::read(&output).unwrap()).unwrap();
    }
}

#[test]
fn fx308_profiles_do_not_cross_ffi() {
    let root = Path::new(env!("CARGO_MANIFEST_DIR")).join("../..");
    let workspace = fs::read_to_string(root.join("Cargo.toml")).unwrap();
    let section = |name: &str| -> Vec<String> {
        let header = format!("[{name}]");
        workspace
            .lines()
            .skip_while(|line| line.trim() != header)
            .skip(1)
            .take_while(|line| !line.trim_start().starts_with('['))
            .map(str::trim)
            .filter(|line| !line.is_empty() && !line.starts_with('#'))
            .map(String::from)
            .collect()
    };
    // Ordinary CLI user errors keep their exit status and message under the
    // unwind-capable test profile, the same Result path release-cli keeps.
    let output = Command::new(env!("CARGO_BIN_EXE_rdocx"))
        .args(["text", "/nonexistent/fx308-missing.docx"])
        .output()
        .unwrap();
    assert!(!output.status.success());
    assert!(!output.stderr.is_empty());
    // Wheels, cdylibs and WASM keep the release profile, which never aborts.
    assert_eq!(
        section("profile.release"),
        [
            "opt-level = 3",
            "lto = \"fat\"",
            "codegen-units = 1",
            "strip = \"symbols\""
        ]
    );
    for pyproject in [
        "crates/rdocx-py/pyproject.toml",
        "crates/rpptx-py/pyproject.toml",
    ] {
        let text = fs::read_to_string(root.join(pyproject)).unwrap();
        assert!(!text.contains("profile"), "{pyproject} keeps release");
    }
    // Only the two standalone CLI binaries select the abort profile.
    assert_eq!(
        section("profile.release-cli"),
        ["inherits = \"release\"", "panic = \"abort\""]
    );
    assert_eq!(
        section("profile.wasm-size"),
        ["inherits = \"release\"", "opt-level = \"s\""]
    );
    assert_eq!(workspace.matches("panic = \"abort\"").count(), 1);
}

#[test]
fn compare_reference_leaves_keep_both_destinations() {
    let temp = TempWorkspace::new("comparison-reference-leaves");
    for owner in ["body", "header"] {
        for (index, before, after) in [
            (0, "A&B", "A+B"),
            (
                1,
                "Smith&Sons pay \"now\", café 😀.",
                "Smith+Sons pay \"later\", café 😀.",
            ),
        ] {
            let original = temp.path.join(format!("original-{owner}-{index}.docx"));
            let edited = temp.path.join(format!("edited-{owner}-{index}.docx"));
            for (path, text) in [(&original, before), (&edited, after)] {
                write_document(
                    path,
                    &[
                        if owner == "body" { text } else { "Anchor" },
                        "unchanged sentinel",
                    ],
                );
                if owner == "header" {
                    let mut document = Document::open(path).unwrap();
                    document.set_header(text);
                    document.save(path).unwrap();
                }
            }
            let part = if owner == "body" {
                "/word/document.xml"
            } else {
                "/word/header1.xml"
            };
            let mut package = OpcPackage::open(&original).unwrap();
            let xml = String::from_utf8(package.get_part(part).unwrap().to_vec()).unwrap();
            assert!(xml.contains("&amp;"));
            package.set_part(
                part,
                xml.replace("&amp;", "&#x26;")
                    .replace('é', "&#233;")
                    .replace('😀', "&#x1F600;")
                    .into_bytes(),
            );
            package.save(&original).unwrap();
            for mode in ["word", "character", "run"] {
                let redline = temp
                    .path
                    .join(format!("redline-{owner}-{index}-{mode}.docx"));
                let record = compare_record(&original, &edited, &redline, &["--granularity", mode]);
                assert!(record["revisions"].as_u64().unwrap() > 0);
                assert!(
                    !Document::open(&redline)
                        .unwrap()
                        .story_revisions()
                        .unwrap()
                        .is_empty()
                );
                for (action, expected, destination) in
                    [("reject", before, &original), ("accept", after, &edited)]
                {
                    let resolved = temp
                        .path
                        .join(format!("{action}-{owner}-{index}-{mode}.docx"));
                    assert_success(
                        &cli(&[
                            "revision",
                            action,
                            path_text(&redline),
                            "--output",
                            path_text(&resolved),
                        ]),
                        action,
                    );
                    let reopened = Document::open(&resolved).unwrap();
                    if owner == "body" {
                        assert_eq!(reopened.text(), format!("{expected}\nunchanged sentinel\n"));
                    } else {
                        assert_eq!(reopened.header_text().unwrap(), expected);
                    }
                    assert!(reopened.story_revisions().unwrap().is_empty());
                    let second = temp
                        .path
                        .join(format!("second-{action}-{owner}-{index}-{mode}.docx"));
                    let repeated =
                        compare_record(&resolved, destination, &second, &["--granularity", mode]);
                    assert_eq!(repeated["revisions"], 0);
                    assert!(
                        Document::open(&second)
                            .unwrap()
                            .story_revisions()
                            .unwrap()
                            .is_empty()
                    );
                }
            }
        }
    }
}

#[test]
fn compare_run_property_presence_survives_cli_resolution() {
    use quick_xml::events::Event;
    use quick_xml::name::{Namespace, ResolveResult};
    use rdocx_oxml::document::{BodyContent, CT_Document};

    let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let temp = TempWorkspace::new("comparison-property-presence");
    let observe = |path: &Path, properties: &str, some: bool, text: &str| {
        let xml = package_part_text(path, "/word/document.xml");
        let model = CT_Document::from_xml(xml.as_bytes()).unwrap();
        let BodyContent::Paragraph(paragraph) = model.body.content[0].as_ref() else {
            panic!("first actual paragraph");
        };
        assert_eq!(paragraph.runs.len(), 1);
        assert_eq!(paragraph.runs[0].properties.is_some(), some);
        assert_eq!(
            paragraph.runs[0]
                .properties
                .as_ref()
                .and_then(|item| item.bold),
            properties.contains("<w:b/>").then_some(true)
        );
        let mut reader = quick_xml::NsReader::from_str(&xml);
        let mut depth = 0;
        let mut paragraph_count = 0;
        let mut actual = Vec::new();
        loop {
            let (namespace, event) = reader.read_resolved_event().unwrap();
            let qualified =
                matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == word.as_bytes());
            match event {
                Event::Start(start) => {
                    if depth == 2 && qualified && start.local_name().as_ref() == b"p" {
                        paragraph_count += 1;
                    }
                    if depth == 4
                        && paragraph_count == 1
                        && qualified
                        && start.local_name().as_ref() == b"rPr"
                    {
                        actual.push(false);
                    }
                    depth += 1;
                }
                Event::Empty(start) => {
                    if depth == 4
                        && paragraph_count == 1
                        && qualified
                        && start.local_name().as_ref() == b"rPr"
                    {
                        actual.push(true);
                    }
                }
                Event::End(_) => depth -= 1,
                Event::Eof => break,
                _ => {}
            }
        }
        assert_eq!(paragraph_count, 2);
        assert_eq!(
            actual,
            if properties.is_empty() {
                Vec::new()
            } else {
                vec![properties.ends_with("/>")]
            }
        );
        assert!(xml.contains(r#"<w:p><w:r><w:rPr></w:rPr><w:t>sentinel</w:t><x:opaque xmlns:x="urn:fx386" x:kept="literal"/></w:r></w:p>"#));
        let reopened = Document::open(path).unwrap();
        assert_eq!(reopened.text(), format!("{text}\nsentinel\n"));
        assert!(reopened.story_revisions().unwrap().is_empty());
    };
    for (case, left, left_some, right, right_some, before, after) in [
        (0, "<w:rPr><w:b/></w:rPr>", true, "", false, "A", "A"),
        (
            1,
            "<w:rPr><w:b/></w:rPr>",
            true,
            "<w:rPr/>",
            false,
            "A",
            "A",
        ),
        (
            2,
            "<w:rPr><w:b/></w:rPr>",
            true,
            "<w:rPr></w:rPr>",
            true,
            "A",
            "A",
        ),
        (3, "", false, "<w:rPr><w:b/></w:rPr>", true, "A", "A"),
        (
            4,
            "<w:rPr/>",
            false,
            "<w:rPr><w:b/></w:rPr>",
            true,
            "A",
            "A",
        ),
        (
            5,
            "<w:rPr></w:rPr>",
            true,
            "<w:rPr><w:b/></w:rPr>",
            true,
            "A",
            "A",
        ),
        (6, "<w:rPr><w:b/></w:rPr>", true, "", false, "A", "B"),
    ] {
        let original = temp.path.join(format!("original-{case}.docx"));
        let edited = temp.path.join(format!("edited-{case}.docx"));
        for (path, properties, text) in [(&original, left, before), (&edited, right, after)] {
            write_document(path, &[text, "sentinel"]);
            let mut package = OpcPackage::open(path).unwrap();
            package.set_part("/word/document.xml", format!(r#"<w:document xmlns:w="{word}"><w:body><w:p><w:r>{properties}<w:t>{text}</w:t></w:r></w:p><w:p><w:r><w:rPr></w:rPr><w:t>sentinel</w:t><x:opaque xmlns:x="urn:fx386" x:kept="literal"/></w:r></w:p></w:body></w:document>"#).into_bytes());
            package.save(path).unwrap();
        }
        observe(&original, left, left_some, before);
        observe(&edited, right, right_some, after);
        for mode in ["run", "word", "character"] {
            let pending = temp.path.join(format!("pending-{case}-{mode}.docx"));
            let record = compare_record(&original, &edited, &pending, &["--granularity", mode]);
            let expected_count = if before == after { 1 } else { 2 };
            assert_eq!(record["revisions"], expected_count);
            assert!(record["diagnostics"].as_array().unwrap().is_empty());
            let list = cli(&["revision", "list", path_text(&pending), "--json"]);
            assert_success(&list, "F386 actual pending revisions");
            let list: Value = serde_json::from_slice(&list.stdout).unwrap();
            assert_eq!(
                list["revisions"].as_array().unwrap().len(),
                expected_count as usize
            );
            for (action, properties, some, text, destination) in [
                ("accept", right, right_some, after, &edited),
                ("reject", left, left_some, before, &original),
            ] {
                let resolved = temp.path.join(format!("{action}-{case}-{mode}.docx"));
                let result = cli(&[
                    "revision",
                    action,
                    path_text(&pending),
                    "--output",
                    path_text(&resolved),
                    "--json",
                ]);
                assert_success(&result, "F386 actual resolution");
                let result: Value = serde_json::from_slice(&result.stdout).unwrap();
                assert_eq!(result["resolved"], expected_count);
                observe(&resolved, properties, some, text);
                let second = temp
                    .path
                    .join(format!("second-{action}-{case}-{mode}.docx"));
                let repeated =
                    compare_record(&resolved, destination, &second, &["--granularity", mode]);
                assert_eq!(repeated["revisions"], 0);
                assert!(repeated["diagnostics"].as_array().unwrap().is_empty());
                observe(&second, properties, some, text);
            }
        }
    }
}

#[test]
fn compare_property_source_refusal_preserves_cli_files() {
    let temp = TempWorkspace::new("comparison-property-refusal");
    let original = temp.path.join("original.docx");
    let edited = temp.path.join("edited.docx");
    let output = temp.path.join("refused.docx");
    for destination in ["", "<w:rPr/>"] {
        for (path, properties) in [
            (
                &original,
                r#"<w:rPr xmlns:x="urn:kept" x:stamp="kept"><w:b/><x:opaque x:kept="literal"/></w:rPr>"#,
            ),
            (&edited, destination),
        ] {
            write_document(path, &["A", "sentinel"]);
            let mut package = OpcPackage::open(path).unwrap();
            package.set_part("/word/document.xml", format!(r#"<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r>{properties}<w:t>A</w:t></w:r></w:p><w:p><w:r><w:t>sentinel</w:t></w:r></w:p></w:body></w:document>"#).into_bytes());
            package.save(path).unwrap();
        }
        let original_bytes = fs::read(&original).unwrap();
        let edited_bytes = fs::read(&edited).unwrap();
        fs::write(&output, b"existing output sentinel").unwrap();
        let result = cli(&[
            "compare",
            path_text(&original),
            path_text(&edited),
            "--author",
            "Reviewer",
            "--timestamp",
            COMPARE_TIMESTAMP,
            "--output",
            path_text(&output),
            "--json",
        ]);
        assert_eq!(result.status.code(), Some(1));
        assert!(
            String::from_utf8_lossy(&result.stderr)
                .contains("run-property destination shape conflicts")
        );
        assert_eq!(fs::read(&original).unwrap(), original_bytes);
        assert_eq!(fs::read(&edited).unwrap(), edited_bytes);
        assert_eq!(fs::read(&output).unwrap(), b"existing output sentinel");
        assert!(
            Document::open(&original)
                .unwrap()
                .story_revisions()
                .unwrap()
                .is_empty()
        );
        assert!(
            Document::open(&edited)
                .unwrap()
                .story_revisions()
                .unwrap()
                .is_empty()
        );
    }
}

#[test]
fn mixed_property_sources_keep_cli_projected_destinations() {
    use quick_xml::events::Event;
    use quick_xml::name::{Namespace, ResolveResult};
    use rdocx_oxml::document::{BodyContent, CT_Document};
    let word = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    let temp = TempWorkspace::new("comparison-mixed-properties");
    let original = temp.path.join("original.docx");
    let edited = temp.path.join("edited.docx");
    let projected = temp.path.join("projected.docx");
    let left =
        r#"<w:rPr xmlns:x="urn:left" x:stamp="left"><w:b/><x:opaque x:kept="left"/></w:rPr>"#;
    let right =
        r#"<w:rPr xmlns:y="urn:right" y:stamp="right"><w:i/><y:opaque y:kept="right"/></w:rPr>"#;
    let target =
        r#"<w:rPr xmlns:x="urn:left" x:stamp="left"><w:i/><x:opaque x:kept="left"/></w:rPr>"#;
    for (path, properties) in [(&original, left), (&edited, right), (&projected, target)] {
        write_document(path, &["A", "sentinel"]);
        let mut package = OpcPackage::open(path).unwrap();
        package.set_part("/word/document.xml", format!(r#"<w:document xmlns:w="{word}"><w:body><w:p><w:r>{properties}<w:t>A</w:t></w:r></w:p><w:p><w:r><w:rPr></w:rPr><w:t>sentinel</w:t><x:opaque xmlns:x="urn:fx386" x:kept="literal"/></w:r></w:p></w:body></w:document>"#).into_bytes());
        package.save(path).unwrap();
    }
    let observe = |path: &Path, pending: bool, accepted: bool| {
        let xml = package_part_text(path, "/word/document.xml");
        let mut reader = quick_xml::NsReader::from_str(&xml);
        let mut depth = 0;
        let mut paragraphs = 0;
        let mut property_start = None;
        let mut property = None;
        let mut current_stamp = 0;
        let mut prior_stamp = 0;
        let mut current_opaque = 0;
        let mut prior_opaque = 0;
        let mut current_bold = 0;
        let mut current_italic = 0;
        let mut prior_bold = 0;
        let mut prior_italic = 0;
        let mut changes = 0;
        loop {
            let before = reader.buffer_position() as usize;
            let (namespace, event) = reader.read_resolved_event().unwrap();
            let uri = match namespace {
                ResolveResult::Bound(Namespace(uri)) => {
                    Some(std::str::from_utf8(uri).unwrap().to_owned())
                }
                _ => None,
            };
            let empty = matches!(event, Event::Empty(_));
            match event {
                Event::Start(start) | Event::Empty(start) => {
                    let local = start.local_name();
                    let local = local.as_ref();
                    if depth == 2 && uri.as_deref() == Some(word) && local == b"p" {
                        paragraphs += 1;
                    }
                    if paragraphs == 1 {
                        if depth == 4 && uri.as_deref() == Some(word) && local == b"rPr" {
                            property_start = Some(before);
                        }
                        if uri.as_deref() == Some(word) && local == b"rPr" && matches!(depth, 4 | 6)
                        {
                            for attribute in start.attributes() {
                                let attribute = attribute.unwrap();
                                let (namespace, local) =
                                    reader.resolver().resolve_attribute(attribute.key);
                                if matches!(namespace, ResolveResult::Bound(Namespace(uri)) if uri == b"urn:left")
                                    && local.as_ref() == b"stamp"
                                {
                                    assert_eq!(
                                        attribute
                                            .decoded_and_normalized_value(
                                                quick_xml::XmlVersion::Implicit1_0,
                                                start.decoder()
                                            )
                                            .unwrap(),
                                        "left"
                                    );
                                    if depth == 4 {
                                        current_stamp += 1;
                                    } else {
                                        prior_stamp += 1;
                                    }
                                }
                            }
                        }
                        if uri.as_deref() == Some("urn:left") && local == b"opaque" {
                            if depth == 5 {
                                current_opaque += 1;
                            } else if depth == 7 {
                                prior_opaque += 1;
                            }
                        }
                        if uri.as_deref() == Some(word) {
                            match (depth, local) {
                                (5, b"b") => current_bold += 1,
                                (5, b"i") => current_italic += 1,
                                (7, b"b") => prior_bold += 1,
                                (7, b"i") => prior_italic += 1,
                                (5, b"rPrChange") => changes += 1,
                                _ => {}
                            }
                        }
                    }
                    if !empty {
                        depth += 1;
                    }
                }
                Event::End(end) => {
                    if depth == 5
                        && paragraphs == 1
                        && uri.as_deref() == Some(word)
                        && end.local_name().as_ref() == b"rPr"
                    {
                        property = Some(property_start.unwrap()..reader.buffer_position() as usize);
                    }
                    depth -= 1;
                }
                Event::Eof => break,
                _ => {}
            }
        }
        assert_eq!(paragraphs, 2);
        assert_eq!(
            (
                current_stamp,
                prior_stamp,
                current_opaque,
                prior_opaque,
                changes
            ),
            (
                1,
                usize::from(pending),
                1,
                usize::from(pending),
                usize::from(pending)
            )
        );
        let italic = pending || accepted;
        assert_eq!(
            (current_bold, current_italic, prior_bold, prior_italic),
            (
                usize::from(!italic),
                usize::from(italic),
                usize::from(pending),
                0
            )
        );
        let property = &xml[property.unwrap()];
        assert!(
            !property.contains("urn:right")
                && !property.contains("y:opaque")
                && !property.contains("y:stamp")
        );
        assert_eq!(
            property.matches(r#"<x:opaque x:kept="left"/>"#).count(),
            if pending { 2 } else { 1 }
        );
        assert!(xml.contains(r#"<w:p><w:r><w:rPr></w:rPr><w:t>sentinel</w:t><x:opaque xmlns:x="urn:fx386" x:kept="literal"/></w:r></w:p>"#));
        let model = CT_Document::from_xml(xml.as_bytes()).unwrap();
        let BodyContent::Paragraph(paragraph) = model.body.content[0].as_ref() else {
            unreachable!()
        };
        let properties = paragraph.runs[0].properties.as_ref().unwrap();
        assert_eq!(properties.bold, (!italic).then_some(true));
        assert_eq!(properties.italic, italic.then_some(true));
        assert_eq!(Document::open(path).unwrap().text(), "A\nsentinel\n");
    };
    let original_bytes = fs::read(&original).unwrap();
    let edited_bytes = fs::read(&edited).unwrap();
    for mode in ["run", "word", "character"] {
        let pending = temp.path.join(format!("pending-{mode}.docx"));
        let record = compare_record(&original, &edited, &pending, &["--granularity", mode]);
        assert_eq!(record["revisions"], 1);
        let diagnostics = record["diagnostics"].as_array().unwrap();
        assert!(!diagnostics.is_empty());
        assert!(
            diagnostics.iter().all(|item| item["message"]
                == "formatting differs and the original formatting was retained")
        );
        assert_eq!(fs::read(&original).unwrap(), original_bytes);
        assert_eq!(fs::read(&edited).unwrap(), edited_bytes);
        observe(&pending, true, true);
        let mut reopened = Document::open(&pending).unwrap();
        let pending_reopen = temp.path.join(format!("pending-reopened-{mode}.docx"));
        reopened.save(&pending_reopen).unwrap();
        observe(&pending_reopen, true, true);
        for (action, accepted, destination) in
            [("accept", true, &projected), ("reject", false, &original)]
        {
            let result = temp.path.join(format!("{action}-{mode}.docx"));
            let response = cli(&[
                "revision",
                action,
                path_text(&pending_reopen),
                "--output",
                path_text(&result),
                "--json",
            ]);
            assert_success(&response, "mixed literal property resolution");
            let value: Value = serde_json::from_slice(&response.stdout).unwrap();
            assert_eq!(value["resolved"], 1);
            observe(&result, false, accepted);
            assert!(
                Document::open(&result)
                    .unwrap()
                    .story_revisions()
                    .unwrap()
                    .is_empty()
            );
            let mut reopened = Document::open(&result).unwrap();
            let saved = temp.path.join(format!("saved-{action}-{mode}.docx"));
            reopened.save(&saved).unwrap();
            observe(&saved, false, accepted);
            let second = temp.path.join(format!("second-{action}-{mode}.docx"));
            let record = compare_record(&saved, destination, &second, &["--granularity", mode]);
            assert_eq!(record["revisions"], 0);
            assert!(record["diagnostics"].as_array().unwrap().is_empty());
            assert!(
                Document::open(&second)
                    .unwrap()
                    .story_revisions()
                    .unwrap()
                    .is_empty()
            );
            observe(&second, false, accepted);
        }
    }
}

fn fx392_cli_input(shape: &str, edited: bool) -> (Vec<u8>, &'static str, Value) {
    let (chunks, expected_hash, expected_graph): (&[&[u8]], &str, &str) =
            match (shape, edited) {
                ("new-after", false) | ("new-before", false) | ("moved-sentence", false) => (
                    &[
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00Ic\xff02\x02\x00\x002\x02\x00\x00\x13\x00\x00\x00[Content_Types].xml",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00\xb8ULB6\x01\x00\x006\x01\x00\x00\x0b\x00\x00\x00_rels/.rels",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdOfficeDocument" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00\xcbc\x10T\xc0\x02\x00\x00\xc0\x02\x00\x00\x11\x00\x00\x00word/document.xml",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>F392 unchanged leading sentinel, amber.</w:t></w:r></w:p><w:p><w:r><w:t xml:space="preserve">F392 sentence A carries its own note</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:t>.</w:t></w:r></w:p><w:p><w:r><w:t>F392 unchanged middle sentinel, cobalt.</w:t></w:r></w:p><w:p><w:r><w:t>F392 unchanged trailing sentinel, jade.</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00\x89\xaa\xf69(\x01\x00\x00(\x01\x00\x00\x1c\x00\x00\x00word/_rels/document.xml.rels",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdFootnotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00bH\xf0\x92\xf0\x01\x00\x00\xf0\x01\x00\x00\x12\x00\x00\x00word/footnotes.xml",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>F392 note A, persistent identity two, apricot.</w:t></w:r></w:p></w:footnote></w:footnotes>"##,
                        b"PK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00Ic\xff02\x02\x00\x002\x02\x00\x00\x13\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81\x00\x00\x00\x00[Content_Types].xmlPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00\xb8ULB6\x01\x00\x006\x01\x00\x00\x0b\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81c\x02\x00\x00_rels/.relsPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00\xcbc\x10T\xc0\x02\x00\x00\xc0\x02\x00\x00\x11\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81\xc2\x03\x00\x00word/document.xmlPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00\x89\xaa\xf69(\x01\x00\x00(\x01\x00\x00\x1c\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81\xb1\x06\x00\x00word/_rels/document.xml.relsPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00bH\xf0\x92\xf0\x01\x00\x00\xf0\x01\x00\x00\x12\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81\x13\x08\x00\x00word/footnotes.xmlPK\x05\x06\x00\x00\x00\x00\x05\x00\x05\x00C\x01\x00\x003\x0a\x00\x00\x00\x00",
                    ],
                    "9899cf246ae7b698a9033c8f42c516891ba93bc6ea832fc1684740745a0ecab7",
                    r##"{"paragraphs":["F392 unchanged leading sentinel, amber.","F392 sentence A carries its own note.","F392 unchanged middle sentinel, cobalt.","F392 unchanged trailing sentinel, jade."],"references":[{"id":2,"paragraph":1,"offset":36,"reference_only_run":true}],"definitions":[[2,"F392 note A, persistent identity two, apricot.",1]],"specials":[[-1,"separator","5dfd50e422f157deaca0a8e6305911909e14814c377adb91ae6095c7478069f0"],[0,"continuationSeparator","aad0b5fb59a3ce6129c6fe4acf7c6019f2dfb0577e456ca210e7df3bcdeb0d6e"]],"relationships":[["rIdFootnotes","footnotes.xml",null,"/word/footnotes.xml"]],"physical_revisions":0,"ranges":0}"##,
                ),
                ("new-after", true) | ("swap", false) => (
                    &[
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00Ic\xff02\x02\x00\x002\x02\x00\x00\x13\x00\x00\x00[Content_Types].xml",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00\xb8ULB6\x01\x00\x006\x01\x00\x00\x0b\x00\x00\x00_rels/.rels",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdOfficeDocument" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00\x0b)\x17\x02[\x03\x00\x00[\x03\x00\x00\x11\x00\x00\x00word/document.xml",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>F392 unchanged leading sentinel, amber.</w:t></w:r></w:p><w:p><w:r><w:t xml:space="preserve">F392 sentence A carries its own note</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:t>.</w:t></w:r></w:p><w:p><w:r><w:t xml:space="preserve">F392 sentence B carries its own note</w:t></w:r><w:r><w:footnoteReference w:id="3"/></w:r><w:r><w:t>.</w:t></w:r></w:p><w:p><w:r><w:t>F392 unchanged middle sentinel, cobalt.</w:t></w:r></w:p><w:p><w:r><w:t>F392 unchanged trailing sentinel, jade.</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00\x89\xaa\xf69(\x01\x00\x00(\x01\x00\x00\x1c\x00\x00\x00word/_rels/document.xml.rels",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdFootnotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00\xe8+\xa5\x1c~\x02\x00\x00~\x02\x00\x00\x12\x00\x00\x00word/footnotes.xml",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>F392 note A, persistent identity two, apricot.</w:t></w:r></w:p></w:footnote><w:footnote w:id="3"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>F392 note B, distinct identity three, blueberry.</w:t></w:r></w:p></w:footnote></w:footnotes>"##,
                        b"PK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00Ic\xff02\x02\x00\x002\x02\x00\x00\x13\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81\x00\x00\x00\x00[Content_Types].xmlPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00\xb8ULB6\x01\x00\x006\x01\x00\x00\x0b\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81c\x02\x00\x00_rels/.relsPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00\x0b)\x17\x02[\x03\x00\x00[\x03\x00\x00\x11\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81\xc2\x03\x00\x00word/document.xmlPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00\x89\xaa\xf69(\x01\x00\x00(\x01\x00\x00\x1c\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81L\x07\x00\x00word/_rels/document.xml.relsPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00\xe8+\xa5\x1c~\x02\x00\x00~\x02\x00\x00\x12\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81\xae\x08\x00\x00word/footnotes.xmlPK\x05\x06\x00\x00\x00\x00\x05\x00\x05\x00C\x01\x00\x00\\\x0b\x00\x00\x00\x00",
                    ],
                    "1fd167a08bf7f6275617a0cd9745d7de5989f1c49e5c8d817f7e2c4fcd8a8350",
                    r##"{"paragraphs":["F392 unchanged leading sentinel, amber.","F392 sentence A carries its own note.","F392 sentence B carries its own note.","F392 unchanged middle sentinel, cobalt.","F392 unchanged trailing sentinel, jade."],"references":[{"id":2,"paragraph":1,"offset":36,"reference_only_run":true},{"id":3,"paragraph":2,"offset":36,"reference_only_run":true}],"definitions":[[2,"F392 note A, persistent identity two, apricot.",1],[3,"F392 note B, distinct identity three, blueberry.",1]],"specials":[[-1,"separator","5dfd50e422f157deaca0a8e6305911909e14814c377adb91ae6095c7478069f0"],[0,"continuationSeparator","aad0b5fb59a3ce6129c6fe4acf7c6019f2dfb0577e456ca210e7df3bcdeb0d6e"]],"relationships":[["rIdFootnotes","footnotes.xml",null,"/word/footnotes.xml"]],"physical_revisions":0,"ranges":0}"##,
                ),
                ("new-before", true) | ("swap", true) => (
                    &[
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00Ic\xff02\x02\x00\x002\x02\x00\x00\x13\x00\x00\x00[Content_Types].xml",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00\xb8ULB6\x01\x00\x006\x01\x00\x00\x0b\x00\x00\x00_rels/.rels",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdOfficeDocument" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00J\x1c\x8d\xc5[\x03\x00\x00[\x03\x00\x00\x11\x00\x00\x00word/document.xml",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>F392 unchanged leading sentinel, amber.</w:t></w:r></w:p><w:p><w:r><w:t xml:space="preserve">F392 sentence B carries its own note</w:t></w:r><w:r><w:footnoteReference w:id="3"/></w:r><w:r><w:t>.</w:t></w:r></w:p><w:p><w:r><w:t xml:space="preserve">F392 sentence A carries its own note</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:t>.</w:t></w:r></w:p><w:p><w:r><w:t>F392 unchanged middle sentinel, cobalt.</w:t></w:r></w:p><w:p><w:r><w:t>F392 unchanged trailing sentinel, jade.</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00\x89\xaa\xf69(\x01\x00\x00(\x01\x00\x00\x1c\x00\x00\x00word/_rels/document.xml.rels",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdFootnotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00\xe8+\xa5\x1c~\x02\x00\x00~\x02\x00\x00\x12\x00\x00\x00word/footnotes.xml",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>F392 note A, persistent identity two, apricot.</w:t></w:r></w:p></w:footnote><w:footnote w:id="3"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>F392 note B, distinct identity three, blueberry.</w:t></w:r></w:p></w:footnote></w:footnotes>"##,
                        b"PK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00Ic\xff02\x02\x00\x002\x02\x00\x00\x13\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81\x00\x00\x00\x00[Content_Types].xmlPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00\xb8ULB6\x01\x00\x006\x01\x00\x00\x0b\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81c\x02\x00\x00_rels/.relsPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00J\x1c\x8d\xc5[\x03\x00\x00[\x03\x00\x00\x11\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81\xc2\x03\x00\x00word/document.xmlPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00\x89\xaa\xf69(\x01\x00\x00(\x01\x00\x00\x1c\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81L\x07\x00\x00word/_rels/document.xml.relsPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00\xe8+\xa5\x1c~\x02\x00\x00~\x02\x00\x00\x12\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81\xae\x08\x00\x00word/footnotes.xmlPK\x05\x06\x00\x00\x00\x00\x05\x00\x05\x00C\x01\x00\x00\\\x0b\x00\x00\x00\x00",
                    ],
                    "287a1edd44b2a1b46396131242bd7d876cbcbf26abb3acedf5b08643d8dd304d",
                    r##"{"paragraphs":["F392 unchanged leading sentinel, amber.","F392 sentence B carries its own note.","F392 sentence A carries its own note.","F392 unchanged middle sentinel, cobalt.","F392 unchanged trailing sentinel, jade."],"references":[{"id":3,"paragraph":1,"offset":36,"reference_only_run":true},{"id":2,"paragraph":2,"offset":36,"reference_only_run":true}],"definitions":[[2,"F392 note A, persistent identity two, apricot.",1],[3,"F392 note B, distinct identity three, blueberry.",1]],"specials":[[-1,"separator","5dfd50e422f157deaca0a8e6305911909e14814c377adb91ae6095c7478069f0"],[0,"continuationSeparator","aad0b5fb59a3ce6129c6fe4acf7c6019f2dfb0577e456ca210e7df3bcdeb0d6e"]],"relationships":[["rIdFootnotes","footnotes.xml",null,"/word/footnotes.xml"]],"physical_revisions":0,"ranges":0}"##,
                ),
                ("moved-sentence", true) => (
                    &[
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00Ic\xff02\x02\x00\x002\x02\x00\x00\x13\x00\x00\x00[Content_Types].xml",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00\xb8ULB6\x01\x00\x006\x01\x00\x00\x0b\x00\x00\x00_rels/.rels",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdOfficeDocument" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00[\xb7\xfd2\xc0\x02\x00\x00\xc0\x02\x00\x00\x11\x00\x00\x00word/document.xml",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>F392 unchanged leading sentinel, amber.</w:t></w:r></w:p><w:p><w:r><w:t>F392 unchanged middle sentinel, cobalt.</w:t></w:r></w:p><w:p><w:r><w:t xml:space="preserve">F392 sentence A carries its own note</w:t></w:r><w:r><w:footnoteReference w:id="2"/></w:r><w:r><w:t>.</w:t></w:r></w:p><w:p><w:r><w:t>F392 unchanged trailing sentinel, jade.</w:t></w:r></w:p><w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr></w:body></w:document>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00\x89\xaa\xf69(\x01\x00\x00(\x01\x00\x00\x1c\x00\x00\x00word/_rels/document.xml.rels",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdFootnotes" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/></Relationships>"##,
                        b"PK\x03\x04\x14\x00\x00\x00\x00\x00\x00\x00!\x00bH\xf0\x92\xf0\x01\x00\x00\xf0\x01\x00\x00\x12\x00\x00\x00word/footnotes.xml",
                        br##"<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote><w:footnote w:id="2"><w:p><w:r><w:footnoteRef/></w:r><w:r><w:t>F392 note A, persistent identity two, apricot.</w:t></w:r></w:p></w:footnote></w:footnotes>"##,
                        b"PK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00Ic\xff02\x02\x00\x002\x02\x00\x00\x13\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81\x00\x00\x00\x00[Content_Types].xmlPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00\xb8ULB6\x01\x00\x006\x01\x00\x00\x0b\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81c\x02\x00\x00_rels/.relsPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00[\xb7\xfd2\xc0\x02\x00\x00\xc0\x02\x00\x00\x11\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81\xc2\x03\x00\x00word/document.xmlPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00\x89\xaa\xf69(\x01\x00\x00(\x01\x00\x00\x1c\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81\xb1\x06\x00\x00word/_rels/document.xml.relsPK\x01\x02\x14\x03\x14\x00\x00\x00\x00\x00\x00\x00!\x00bH\xf0\x92\xf0\x01\x00\x00\xf0\x01\x00\x00\x12\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\x00\xa4\x81\x13\x08\x00\x00word/footnotes.xmlPK\x05\x06\x00\x00\x00\x00\x05\x00\x05\x00C\x01\x00\x003\x0a\x00\x00\x00\x00",
                    ],
                    "602cf149f158b2b0a597c9c1dc2a21fea3fb9d763d082deb0ea5b0559c36657a",
                    r##"{"paragraphs":["F392 unchanged leading sentinel, amber.","F392 unchanged middle sentinel, cobalt.","F392 sentence A carries its own note.","F392 unchanged trailing sentinel, jade."],"references":[{"id":2,"paragraph":2,"offset":36,"reference_only_run":true}],"definitions":[[2,"F392 note A, persistent identity two, apricot.",1]],"specials":[[-1,"separator","5dfd50e422f157deaca0a8e6305911909e14814c377adb91ae6095c7478069f0"],[0,"continuationSeparator","aad0b5fb59a3ce6129c6fe4acf7c6019f2dfb0577e456ca210e7df3bcdeb0d6e"]],"relationships":[["rIdFootnotes","footnotes.xml",null,"/word/footnotes.xml"]],"physical_revisions":0,"ranges":0}"##,
                ),
                _ => panic!("F392 unknown frozen input role"),
            };
    let wire = chunks.concat();
    let mut expected: Value = serde_json::from_str(expected_graph).unwrap();
    for special in expected["specials"].as_array_mut().unwrap() {
        special[2] = special[1].clone();
    }
    (wire, expected_hash, expected)
}

// F392 shared public comparison policy over exact controlled five-member wires.
fn fx392_cli_word_attribute(
    reader: &quick_xml::reader::NsReader<&[u8]>,
    element: &quick_xml::events::BytesStart<'_>,
    name: &[u8],
) -> Option<String> {
    use quick_xml::name::{Namespace, ResolveResult};
    for attribute in element.attributes().with_checks(true) {
        let attribute = attribute.unwrap();
        let (namespace, local) = reader.resolver().resolve_attribute(attribute.key);
        if matches!(namespace, ResolveResult::Bound(Namespace(ns))
            if ns == b"http://schemas.openxmlformats.org/wordprocessingml/2006/main")
            && local.as_ref() == name
        {
            return Some(
                attribute
                    .decoded_and_normalized_value(
                        quick_xml::XmlVersion::Implicit1_0,
                        reader.decoder(),
                    )
                    .unwrap()
                    .into_owned(),
            );
        }
    }
    None
}

fn fx392_cli_graph(wire: &[u8]) -> Value {
    use quick_xml::events::Event;
    use quick_xml::name::{Namespace, ResolveResult};
    use quick_xml::reader::NsReader;
    use rdocx_oxml::document::CT_Document;
    use rdocx_oxml::footnotes::{CT_Footnotes, NoteType};
    use rdocx_oxml::text::RunContent;
    let package = OpcPackage::from_reader(std::io::Cursor::new(wire)).unwrap();
    let main = package.get_part("/word/document.xml").unwrap();
    let model = CT_Document::from_xml(main).unwrap();
    let mut texts = Vec::new();
    let mut references = Vec::new();
    for (index, paragraph) in model.body.paragraphs().enumerate() {
        let mut offset = 0;
        for run in &paragraph.runs {
            for content in &run.content {
                if let RunContent::FootnoteRef { id, .. } = content {
                    references.push(json!({"id":id,"paragraph":index,"offset":offset,
                        "reference_only_run":run.content.len() == 1}));
                }
            }
            offset += run.text().chars().count();
        }
        texts.push(paragraph.text());
    }
    let mut physical_revisions = 0;
    let mut ranges = 0;
    let mut raw_references = 0;
    let mut raw_paragraphs = 0;
    let mut markers = std::collections::BTreeMap::<i32, usize>::new();
    let mut raw_specials = Vec::new();
    for (part, notes) in [("/word/document.xml", false), ("/word/footnotes.xml", true)] {
        let mut reader = NsReader::from_reader(package.get_part(part).unwrap());
        let mut owner = None;
        let mut special: Option<(i32, String, Vec<String>)> = None;
        loop {
            let (namespace, event) = reader.read_resolved_event().unwrap();
            let word = matches!(namespace, ResolveResult::Bound(Namespace(ns))
                if ns == b"http://schemas.openxmlformats.org/wordprocessingml/2006/main");
            let empty = matches!(&event, Event::Empty(_));
            match event {
                Event::Start(element) | Event::Empty(element) if word => {
                    let local = element.local_name();
                    let local = std::str::from_utf8(local.as_ref()).unwrap();
                    physical_revisions += usize::from(matches!(
                        local,
                        "ins"
                            | "del"
                            | "moveFrom"
                            | "moveTo"
                            | "rPrChange"
                            | "pPrChange"
                            | "tblPrChange"
                            | "trPrChange"
                            | "tcPrChange"
                            | "sectPrChange"
                            | "tblGridChange"
                            | "cellIns"
                            | "cellDel"
                            | "cellMerge"
                            | "numberingChange"
                    ));
                    ranges += usize::from(matches!(
                        local,
                        "moveFromRangeStart"
                            | "moveFromRangeEnd"
                            | "moveToRangeStart"
                            | "moveToRangeEnd"
                    ));
                    if let Some((_, _, tokens)) = special.as_mut() {
                        assert!(element.attributes().next().is_none());
                        tokens.push(format!("{}:{local}", if empty { "empty" } else { "start" }));
                    }
                    if !notes {
                        raw_references += usize::from(local == "footnoteReference");
                        raw_paragraphs += usize::from(local == "p");
                    } else if local == "footnote" {
                        let id = fx392_cli_word_attribute(&reader, &element, b"id")
                            .unwrap()
                            .parse::<i32>()
                            .unwrap();
                        let kind = fx392_cli_word_attribute(&reader, &element, b"type")
                            .unwrap_or_else(|| "normal".into());
                        assert!(matches!(
                            kind.as_str(),
                            "normal" | "separator" | "continuationSeparator"
                        ));
                        owner = (kind == "normal").then_some(id);
                        if let Some(id) = owner {
                            assert!(markers.insert(id, 0).is_none());
                        } else {
                            for attribute in element.attributes().with_checks(true) {
                                let attribute = attribute.unwrap();
                                let (namespace, local) =
                                    reader.resolver().resolve_attribute(attribute.key);
                                assert!(
                                    matches!(namespace, ResolveResult::Bound(Namespace(ns))
                                    if ns == b"http://schemas.openxmlformats.org/wordprocessingml/2006/main")
                                        && matches!(local.as_ref(), b"id" | b"type")
                                );
                            }
                            special = Some((id, kind, Vec::new()));
                        }
                    } else if local == "footnoteRef" {
                        *markers
                            .get_mut(&owner.expect("normal marker has actual owner"))
                            .unwrap() += 1;
                    }
                }
                Event::End(element) if word && notes => {
                    if element.local_name().as_ref() == b"footnote" {
                        if let Some((id, kind, tokens)) = special.take() {
                            assert_eq!(
                                tokens.join("|"),
                                format!("start:p|start:r|empty:{kind}|end:r|end:p")
                            );
                            raw_specials.push(json!([id, kind, kind]));
                        }
                        owner = None;
                    } else if let Some((_, _, tokens)) = special.as_mut() {
                        tokens.push(format!(
                            "end:{}",
                            std::str::from_utf8(element.local_name().as_ref()).unwrap()
                        ));
                    }
                }
                Event::Start(_) | Event::Empty(_) if special.is_some() => {
                    panic!("unexpected foreign special payload")
                }
                Event::Text(text) if special.is_some() => {
                    assert!(text.decode().unwrap().trim().is_empty())
                }
                Event::Comment(_) | Event::PI(_) if special.is_some() => {
                    panic!("unexpected special metadata")
                }
                Event::Eof => break,
                _ => {}
            }
        }
    }
    assert_eq!(
        raw_references,
        references.len(),
        "no hidden physical reference"
    );
    assert_eq!(
        raw_paragraphs,
        texts.len(),
        "fixed main direct paragraph roster"
    );
    let notes = CT_Footnotes::from_xml(package.get_part("/word/footnotes.xml").unwrap()).unwrap();
    let mut definitions = Vec::new();
    let mut specials = Vec::new();
    for note in notes.footnotes {
        if note.note_type == NoteType::Normal {
            let text = note.paragraphs.iter().map(|p| p.text()).collect::<String>();
            definitions.push(json!([note.id, text, markers[&note.id]]));
        } else {
            let kind = match note.note_type {
                NoteType::Separator => "separator",
                NoteType::ContinuationSeparator => "continuationSeparator",
                _ => panic!("unexpected special in frozen endpoint"),
            };
            assert!(
                raw_specials
                    .iter()
                    .any(|value| value[0] == note.id && value[1] == kind)
            );
        }
    }
    definitions.sort_by_key(|value| value[0].as_i64());
    specials.append(&mut raw_specials);
    specials.sort_by_key(|value| value[0].as_i64());
    let relationships = package
        .get_part_rels("/word/document.xml")
        .unwrap()
        .items
        .iter()
        .filter(|rel| rel.rel_type == rel_types::FOOTNOTES)
        .map(|rel| {
            json!([
                rel.id,
                rel.target,
                rel.target_mode,
                OpcPackage::resolve_rel_target("/word/document.xml", &rel.target)
            ])
        })
        .collect::<Vec<_>>();
    assert_eq!(relationships.len(), 1);
    assert!(relationships[0][2].is_null());
    json!({"paragraphs":texts,"references":references,"definitions":definitions,"specials":specials,
        "relationships":relationships,"physical_revisions":physical_revisions,"ranges":ranges})
}

#[test]
fn fx392_cli_shared_modes_refusal_and_both_positive_destinations() {
    let modes: &[&[&str]] = &[
        &[],
        &["--granularity", "run"],
        &["--granularity", "word"],
        &["--granularity", "character"],
        &["--ignore-formatting"],
        &["--ignore-whitespace"],
        &["--ignore-fields"],
        &["--ignore-comments"],
        &["--ignore-story", "footnote"],
    ];
    for (mode_index, mode) in modes.iter().enumerate() {
        for shape in ["swap", "moved-sentence", "new-before", "new-after"] {
            let temp = TempWorkspace::new("s961-f392-comparison");
            let original = temp.path.join("original.docx");
            let edited = temp.path.join("edited.docx");
            let output = temp.path.join("output.docx");
            let (old, old_digest, old_graph) = fx392_cli_input(shape, false);
            let (new, new_digest, new_graph) = fx392_cli_input(shape, true);
            // Literal records are source-bound to the frozen hashes. No new hash dependency.
            assert_eq!(fx392_cli_graph(&old), old_graph);
            assert_eq!(fx392_cli_graph(&new), new_graph);
            fs::write(&original, &old).unwrap();
            fs::write(&edited, &new).unwrap();
            assert_eq!(
                fs::read(&original).unwrap(),
                old,
                "whole frozen original {old_digest}"
            );
            assert_eq!(
                fs::read(&edited).unwrap(),
                new,
                "whole frozen edited {new_digest}"
            );
            let error = if mode_index == 8 && matches!(shape, "new-before" | "new-after") {
                Some("ignored footnotes cannot supply reference 3")
            } else if matches!(shape, "swap" | "moved-sentence") {
                Some("comparison cannot safely move an existing footnote reference")
            } else {
                None
            };
            let invoke = || {
                let mut args = vec![
                    "compare",
                    path_text(&original),
                    path_text(&edited),
                    "--author",
                    "F392-cli",
                    "--timestamp",
                    "2026-11-27T00:00:00Z",
                    "--output",
                    path_text(&output),
                    "--json",
                ];
                args.extend_from_slice(mode);
                cli(&args)
            };
            if let Some(expected) = error {
                for sentinel in [false, true] {
                    assert!(!output.exists());
                    if sentinel {
                        fs::write(&output, b"F392 existing nonempty output sentinel").unwrap();
                    }
                    let result = invoke();
                    assert_eq!(result.status.code(), Some(1));
                    let stderr = String::from_utf8(result.stderr).unwrap();
                    assert_eq!(stderr.trim(), format!("Error: {expected}"));
                    assert!(result.stdout.is_empty(), "no successful operation JSON");
                    if sentinel {
                        assert_eq!(
                            fs::read(&output).unwrap(),
                            b"F392 existing nonempty output sentinel"
                        );
                    } else {
                        assert!(!output.exists());
                    }
                    assert_eq!(fs::read(&original).unwrap(), old);
                    assert_eq!(fs::read(&edited).unwrap(), new);
                }
            } else {
                let result = invoke();
                assert_success(&result, "F392 positive comparison");
                let record: Value = serde_json::from_slice(&result.stdout).unwrap();
                assert_eq!(record["scope"], "all-supported-stories");
                assert_eq!(record["diagnostics"], json!([]));
                assert!(record["revisions"].as_u64().unwrap() > 0);
                assert_eq!(
                    record["options"]["granularity"],
                    match mode_index {
                        1 => "run",
                        3 => "character",
                        _ => "word",
                    }
                );
                let listed = cli(&["revision", "list", path_text(&output), "--json"]);
                assert_success(&listed, "F392 positive public list");
                let value: Value = serde_json::from_slice(&listed.stdout).unwrap();
                assert!(!value["revisions"].as_array().unwrap().is_empty());
                for (operation, graph) in [("accept", &new_graph), ("reject", &old_graph)] {
                    let destination = temp.path.join(format!("{operation}.docx"));
                    let resolved = cli(&[
                        "revision",
                        operation,
                        path_text(&output),
                        "--output",
                        path_text(&destination),
                        "--json",
                    ]);
                    assert_success(&resolved, "F392 positive fixed destination");
                    let mut document = Document::open(&destination).unwrap();
                    assert!(document.story_revisions().unwrap().is_empty());
                    assert_eq!(fx392_cli_graph(&fs::read(&destination).unwrap()), *graph);
                    assert_eq!(fx392_cli_graph(&document.to_bytes().unwrap()), *graph);
                }
                assert_eq!(fs::read(&original).unwrap(), old);
                assert_eq!(fs::read(&edited).unwrap(), new);
            }
        }
    }
}

#[test]
fn fx392_cli_ignored_main_keeps_original_graph_and_inputs() {
    for shape in ["swap", "moved-sentence"] {
        let temp = TempWorkspace::new("s961-f392-main-ignore");
        let original = temp.path.join("original.docx");
        let edited = temp.path.join("edited.docx");
        let output = temp.path.join("output.docx");
        let (old, _, expected) = fx392_cli_input(shape, false);
        let (new, _, other) = fx392_cli_input(shape, true);
        assert_eq!(fx392_cli_graph(&old), expected);
        assert_eq!(fx392_cli_graph(&new), other);
        fs::write(&original, &old).unwrap();
        fs::write(&edited, &new).unwrap();
        assert_eq!(fs::read(&original).unwrap(), old);
        assert_eq!(fs::read(&edited).unwrap(), new);
        let result = cli(&[
            "compare",
            path_text(&original),
            path_text(&edited),
            "--author",
            "F392-cli",
            "--timestamp",
            "2026-11-27T00:00:00Z",
            "--ignore-story",
            "body",
            "--output",
            path_text(&output),
            "--json",
        ]);
        assert_success(&result, "F392 ignored main");
        let record: Value = serde_json::from_slice(&result.stdout).unwrap();
        assert_eq!(record["revisions"], 0);
        assert_eq!(record["diagnostics"], json!([]));
        let reopened = Document::open(&output).unwrap();
        assert!(reopened.story_revisions().unwrap().is_empty());
        assert_eq!(fx392_cli_graph(&fs::read(&output).unwrap()), expected);
        assert_eq!(fs::read(&original).unwrap(), old);
        assert_eq!(fs::read(&edited).unwrap(), new);
    }
}
// END F392 shared public comparison policy.

#[test]
fn cli_declared_size_lie_reports_named_invalid_zip_diagnostic() {
    let dir = TempWorkspace::new("fx413b-z2");
    let docx = dir.path.join("z2_lie.docx");
    let pdf = dir.path.join("z2_lie.pdf");

    // Build a valid DOCX, then deflate word/document.xml with a smaller declared uncompressed size.
    let mut seed = Document::new();
    seed.add_paragraph(&"Declared size lie test payload ".repeat(64));
    let mut bytes = seed.to_bytes().unwrap();

    // Find the first local file header and central directory header for word/document.xml
    // and shrink its declared uncompressed size to 8 bytes so zip-rs detects the lie.
    let target = b"word/document.xml";
    let mut patched = 0usize;
    let mut i = 0usize;
    while i + 30 < bytes.len() {
        if &bytes[i..i + 4] == b"PK\x03\x04" {
            let name_len = u16::from_le_bytes([bytes[i + 26], bytes[i + 27]]) as usize;
            if bytes.get(i + 30..i + 30 + name_len) == Some(target.as_slice()) {
                bytes[i + 22..i + 26].copy_from_slice(&8u32.to_le_bytes());
                patched += 1;
            }
        } else if &bytes[i..i + 4] == b"PK\x01\x02" && i + 46 < bytes.len() {
            let name_len = u16::from_le_bytes([bytes[i + 28], bytes[i + 29]]) as usize;
            if bytes.get(i + 46..i + 46 + name_len) == Some(target.as_slice()) {
                bytes[i + 24..i + 28].copy_from_slice(&8u32.to_le_bytes());
                patched += 1;
            }
        }
        i += 1;
    }
    assert!(
        patched >= 2,
        "expected local and central headers for word/document.xml"
    );
    fs::write(&docx, &bytes).unwrap();

    let result = cli(&[
        "convert",
        path_text(&docx),
        "--to",
        "pdf",
        "-o",
        path_text(&pdf),
    ]);
    assert!(!result.status.success(), "declared-size lie must fail");
    let stderr = String::from_utf8_lossy(&result.stderr);
    assert!(
        stderr.contains("invalid ZIP archive") && stderr.contains("exceeds declared size"),
        "expected named invalid-ZIP diagnostic, got: {stderr}"
    );
    assert!(!pdf.exists(), "refused input must not leave a PDF output");
}

#[test]
fn cli_package_read_limits_refuse_oversized_xml_part_early() {
    let dir = TempWorkspace::new("fx413b-b9");
    let docx = dir.path.join("b9_span.docx");
    let pdf = dir.path.join("b9_span.pdf");

    let mut pkg = oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(
        Document::new().to_bytes().unwrap(),
    ))
    .unwrap();
    let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val="1000000"/></w:tcPr><w:p><w:r><w:t>Span</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
  </w:body>
</w:document>"#;
    pkg.set_part("/word/document.xml", xml.as_bytes().to_vec());
    let mut out = Vec::new();
    pkg.write_to(std::io::Cursor::new(&mut out)).unwrap();
    fs::write(&docx, &out).unwrap();

    // Default CLI limits refuse gridSpan=1000000 cleanly before DOM/layout.
    let refused = cli(&[
        "convert",
        path_text(&docx),
        "--to",
        "pdf",
        "-o",
        path_text(&pdf),
    ]);
    assert!(
        !refused.status.success(),
        "CLI_DEFAULT must refuse gridSpan=1000000"
    );
    let stderr = String::from_utf8_lossy(&refused.stderr);
    assert!(
        stderr.contains("input limit exceeded") && stderr.contains("gridSpan"),
        "expected gridSpan limit diagnostic, got: {stderr}"
    );
    assert!(!pdf.exists());

    // Explicit --unbounded opt-out bypasses the CLI admission cap.
    let unbounded = cli(&[
        "--unbounded",
        "convert",
        path_text(&docx),
        "--to",
        "pdf",
        "-o",
        path_text(&pdf),
    ]);
    assert!(
        unbounded.status.success(),
        "explicit --unbounded opt-out must succeed: {}",
        String::from_utf8_lossy(&unbounded.stderr)
    );
    assert!(pdf.exists() && fs::read(&pdf).unwrap().starts_with(b"%PDF-"));
}

#[test]
fn cli_compare_enforces_admission_limits_on_both_operands() {
    let dir = TempWorkspace::new("fx413e-compare-limits");
    let clean = dir.path.join("clean.docx");
    let hostile = dir.path.join("hostile.docx");

    let mut clean_doc = Document::new();
    clean_doc.add_paragraph("Control paragraph.");
    clean_doc.save(&clean).unwrap();

    let mut pkg = oxml_opc::OpcPackage::from_reader(std::io::Cursor::new(
        Document::new().to_bytes().unwrap(),
    ))
    .unwrap();
    let xml = r#"<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:tbl><w:tr><w:tc><w:tcPr><w:gridSpan w:val="1000000"/></w:tcPr><w:p><w:r><w:t>Span</w:t></w:r></w:p></w:tc></w:tr></w:tbl>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>
  </w:body>
</w:document>"#;
    pkg.set_part("/word/document.xml", xml.as_bytes().to_vec());
    let mut out = Vec::new();
    pkg.write_to(std::io::Cursor::new(&mut out)).unwrap();
    fs::write(&hostile, &out).unwrap();

    for (label, first, second) in [
        ("hostile_to_clean", &hostile, &clean),
        ("clean_to_hostile", &clean, &hostile),
    ] {
        let output = dir.path.join(format!("{label}.docx"));
        let refused = cli(&[
            "compare",
            path_text(first),
            path_text(second),
            "--author",
            "Reviewer",
            "--timestamp",
            "2026-12-11T00:00:00Z",
            "-o",
            path_text(&output),
        ]);
        assert!(
            !refused.status.success(),
            "CLI_DEFAULT must refuse {label} compare"
        );
        let stderr = String::from_utf8_lossy(&refused.stderr);
        assert!(
            stderr.contains("input limit exceeded") && stderr.contains("gridSpan"),
            "expected gridSpan limit diagnostic for {label}, got: {stderr}"
        );
        assert!(
            !output.exists(),
            "refused {label} compare must not write output"
        );
    }

    for action in ["accept", "reject"] {
        let output = dir.path.join(format!("rev_{action}.docx"));
        let refused = cli(&[
            "revision",
            action,
            path_text(&hostile),
            "-o",
            path_text(&output),
        ]);
        assert!(
            !refused.status.success(),
            "CLI_DEFAULT must refuse revision {action} on hostile input"
        );
        let stderr = String::from_utf8_lossy(&refused.stderr);
        assert!(
            stderr.contains("input limit exceeded") && stderr.contains("gridSpan"),
            "expected gridSpan limit diagnostic for revision {action}, got: {stderr}"
        );
        assert!(
            !output.exists(),
            "refused revision {action} must not write output"
        );
    }

    let unbounded_out = dir.path.join("unbounded_compare.docx");
    let unbounded = cli(&[
        "--unbounded",
        "compare",
        path_text(&clean),
        path_text(&hostile),
        "--author",
        "Reviewer",
        "--timestamp",
        "2026-12-11T00:00:00Z",
        "-o",
        path_text(&unbounded_out),
    ]);
    assert!(
        unbounded.status.success(),
        "explicit --unbounded opt-out must succeed for compare: {}",
        String::from_utf8_lossy(&unbounded.stderr)
    );
    assert!(unbounded_out.exists());

    // End-to-end CLI --best-effort + revision accept/reject round-trip on mismatched stories.
    let base_hdr = dir.path.join("base_hdr.docx");
    let next_ftr = dir.path.join("next_ftr.docx");
    let redline_be = dir.path.join("redline_be.docx");
    let acc_be = dir.path.join("acc_be.docx");
    let rej_be = dir.path.join("rej_be.docx");

    let mut d_base = Document::new();
    d_base.set_header("Base Header");
    d_base.add_paragraph("Alpha original paragraph.");
    d_base.save(&base_hdr).unwrap();

    let mut d_next = Document::new();
    d_next.set_footer("Next Footer");
    d_next.add_paragraph("Alpha edited paragraph.");
    d_next.add_paragraph("Added second paragraph.");
    d_next.save(&next_ftr).unwrap();

    let strict_fail = cli(&[
        "compare",
        path_text(&base_hdr),
        path_text(&next_ftr),
        "--author",
        "Bench",
        "--timestamp",
        "2026-12-11T00:00:00Z",
        "--granularity",
        "word",
        "-o",
        path_text(&redline_be),
    ]);
    assert!(!strict_fail.status.success());
    assert!(!redline_be.exists());

    let best_effort_ok = cli(&[
        "compare",
        path_text(&base_hdr),
        path_text(&next_ftr),
        "--author",
        "Bench",
        "--timestamp",
        "2026-12-11T00:00:00Z",
        "--granularity",
        "word",
        "--best-effort",
        "-o",
        path_text(&redline_be),
    ]);
    assert!(
        best_effort_ok.status.success(),
        "compare --best-effort must succeed: {}",
        String::from_utf8_lossy(&best_effort_ok.stderr)
    );
    assert!(redline_be.exists());

    let acc_res = cli(&[
        "revision",
        "accept",
        path_text(&redline_be),
        "-o",
        path_text(&acc_be),
    ]);
    assert!(
        acc_res.status.success(),
        "revision accept must succeed: {}",
        String::from_utf8_lossy(&acc_res.stderr)
    );
    let rej_res = cli(&[
        "revision",
        "reject",
        path_text(&redline_be),
        "-o",
        path_text(&rej_be),
    ]);
    assert!(
        rej_res.status.success(),
        "revision reject must succeed: {}",
        String::from_utf8_lossy(&rej_res.stderr)
    );

    let acc_doc = Document::open(&acc_be).unwrap();
    let rej_doc = Document::open(&rej_be).unwrap();
    let acc_text: Vec<String> = acc_doc
        .paragraphs()
        .into_iter()
        .map(|p| p.text())
        .filter(|t| !t.trim().is_empty())
        .collect();
    let rej_text: Vec<String> = rej_doc
        .paragraphs()
        .into_iter()
        .map(|p| p.text())
        .filter(|t| !t.trim().is_empty())
        .collect();
    assert_eq!(
        acc_text,
        vec!["Alpha edited paragraph.", "Added second paragraph."]
    );
    assert_eq!(rej_text, vec!["Alpha original paragraph."]);
}

#[test]
fn fx418_word_thumbnail_grid_generates_contact_sheet() {
    let dir = TempWorkspace::new("fx418-thumbnail");
    let docx_path = dir.path.join("multi.docx");
    let mut doc = Document::new();
    for page in 1..=4 {
        let p = doc.add_paragraph(&format!("Page {page} contact sheet check."));
        if page > 1 {
            p.page_break_before(true);
        }
    }
    doc.save(&docx_path).unwrap();

    // 1. `rdocx thumbnail` direct output file.
    let thumb_out = dir.path.join("contact.png");
    let thumb_res = cli(&[
        "thumbnail",
        path_text(&docx_path),
        "--grid",
        "2x2",
        "--dpi",
        "72",
        "-o",
        path_text(&thumb_out),
    ]);
    assert!(
        thumb_res.status.success(),
        "rdocx thumbnail failed: {}",
        String::from_utf8_lossy(&thumb_res.stderr)
    );
    let png = fs::read(&thumb_out).unwrap();
    assert!(png.starts_with(b"\x89PNG\r\n\x1a\n"));
    let width = u32::from_be_bytes([png[16], png[17], png[18], png[19]]);
    let height = u32::from_be_bytes([png[20], png[21], png[22], png[23]]);
    assert_eq!((width, height), (424, 562));
    assert!(png.len() > 2000);

    // 2. `rdocx render --grid 2x2` produces identical contact sheet in output dir.
    let render_dir = dir.path.join("render_grid");
    let render_res = cli(&[
        "render",
        path_text(&docx_path),
        "--grid",
        "2x2",
        "--dpi",
        "72",
        "-o",
        path_text(&render_dir),
    ]);
    assert!(
        render_res.status.success(),
        "rdocx render --grid failed: {}",
        String::from_utf8_lossy(&render_res.stderr)
    );
    let render_png = fs::read(render_dir.join("multi_grid.png")).unwrap();
    assert_eq!(render_png, png);

    // 3. Invalid --grid or non-PNG --grid refuses cleanly.
    let bad_grid = cli(&[
        "thumbnail",
        path_text(&docx_path),
        "--grid",
        "0x2",
        "-o",
        path_text(&dir.path.join("bad.png")),
    ]);
    assert!(!bad_grid.status.success());

    let bad_format = cli(&[
        "render",
        path_text(&docx_path),
        "--grid",
        "2x2",
        "--format",
        "jpeg",
        "-o",
        path_text(&dir.path.join("bad_fmt")),
    ]);
    assert!(!bad_format.status.success());
}

#[test]
fn convert_fillable_pdf_validates_output_format() {
    let temp = TempWorkspace::new("convert-fillable");
    let input = temp.path.join("source.docx");
    write_document(&input, &["MARKER"]);
    rewrite_run(&input, "MARKER", |_| {
        "<w:sdt><w:sdtPr><w:tag w:val=\"rdocx:signature:review\"/><w:text/></w:sdtPr><w:sdtContent/></w:sdt>".to_owned()
    });
    let output_path = temp.path.join("fillable.pdf");
    let result = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "pdf",
        "--fillable",
        "--output",
        path_text(&output_path),
    ]);
    assert_success(&result, "convert fillable PDF");
    let pdf = fs::read(&output_path).unwrap();
    let document = Document::open(&input).unwrap();
    assert_eq!(
        document.to_fillable_pdf(RenderOptions::default()).unwrap(),
        pdf
    );
    let contains =
        |bytes: &[u8], pattern: &[u8]| bytes.windows(pattern.len()).any(|part| part == pattern);
    assert!(contains(&pdf, b"/FT /Sig"));
    assert!(contains(&pdf, b"/AcroForm"));

    let ordinary = temp.path.join("ordinary.pdf");
    assert_success(
        &cli(&[
            "convert",
            path_text(&input),
            "--to",
            "pdf",
            "-o",
            path_text(&ordinary),
        ]),
        "ordinary PDF",
    );
    assert!(!contains(&fs::read(&ordinary).unwrap(), b"/AcroForm"));

    let font_dir = temp.path.join("fonts");
    fs::create_dir(&font_dir).unwrap();
    fs::write(
        font_dir.join("LiberationSans-Regular.ttf"),
        include_bytes!("../../oxml-layout/fonts/LiberationSans-Regular.ttf"),
    )
    .unwrap();
    let caller = temp.path.join("caller.pdf");
    assert_success(
        &cli(&[
            "convert",
            path_text(&input),
            "--to",
            "pdf",
            "--fillable",
            "--font-dir",
            path_text(&font_dir),
            "-o",
            path_text(&caller),
        ]),
        "caller-font fillable PDF",
    );
    let caller_bytes = fs::read(caller).unwrap();
    assert!(contains(&caller_bytes, b"/FT /Sig"));
    let fonts = oxml_layout::FontFile::from_dir(&font_dir).unwrap();
    let refs = fonts
        .iter()
        .map(|font| (font.family.as_str(), &*font.data))
        .collect::<Vec<_>>();
    assert_eq!(
        document
            .to_fillable_pdf_with_fonts(&refs, RenderOptions::default(), None)
            .unwrap(),
        caller_bytes
    );

    let occupied = temp.path.join("occupied");
    fs::write(&occupied, b"keep existing bytes").unwrap();
    let html = temp.path.join("source.html");
    fs::write(&html, "<p>Source</p>").unwrap();
    for (source, format) in [(&input, "png"), (&html, "docx"), (&html, "pdf")] {
        let result = cli(&[
            "convert",
            path_text(source),
            "--to",
            format,
            "--fillable",
            "--force",
            "--output",
            path_text(&occupied),
        ]);
        assert!(!result.status.success());
        assert!(String::from_utf8_lossy(&result.stderr).contains("--fillable"));
        assert_eq!(fs::read(&occupied).unwrap(), b"keep existing bytes");
    }
    let missing = temp.path.join("missing-fonts");
    let result = cli(&[
        "convert",
        path_text(&input),
        "--to",
        "pdf",
        "--fillable",
        "--force",
        "--font-dir",
        path_text(&missing),
        "--output",
        path_text(&occupied),
    ]);
    assert!(!result.status.success());
    assert_eq!(fs::read(occupied).unwrap(), b"keep existing bytes");
}
