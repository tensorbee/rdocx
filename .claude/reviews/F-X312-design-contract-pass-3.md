# F-X312, design contract, pass 3

**Reviewed**: draft revision 4 `/private/tmp/s961-f312-design-1/F-X312-design.md`, sha256 0177166341ab9e0e60917809ba56cf13cdfda08cb84b878376ac5f147a755ead, against revision 3 `F-X312-design.rev3.md`, sha256 bd2113d90d75efaf4b528bc71b6d3ee8d4e9893bdb8ce3517b40403f07c4054b. Pinned at 49753f76. This is a bounded affected pass.
**Reviewer**: claude independent design reviewer
**Verdict**: 0 defects, 0 smells, 1 nitpick

## Scope of the change

`diff F-X312-design.rev3.md F-X312-design.md` shows exactly two hunks:
- **A3 row (`:178`).** It now names `Relationships::from_xml` through `parse_relationship` as the read path. It separates the literal-read legs (literal tab, LF, CR and CRLF in `Target`) from the reference legs (`&#9;`, `&#x9;`, `&#13;&#10;`). It assigns the byte pin to W4 and the literal-read legs to W5.
- **W5 definition (`:240-250`).** It replaces `decode_and_unescape_value` with `Decoder::decode` followed by `quick_xml::escape::unescape`, and gives the code.

Nothing else changed. The other rows, the test plan, mutants W1 to W4 and W6, HLD impact, risk routing, semver and release family, and the inventory are byte-identical to revision 3.

## Pass 2 and pass 1 disposition

| ID | Status | Evidence |
|---|---|---|
| Pass 2 D1 | Closed | The new W5 really skips attribute value normalization (details below) |
| Pass 1 S1 | Closed | W5 keeps the fixed writer, changes only the reader and now fails only A3's literal-read legs, as `:227` and `:253` declare |

## W5 against locked quick-xml 0.41.0

The lock is `Cargo.lock:1452-1453`. The source read is `~/.cargo/registry/src/index.crates.io-1949cf8c6b5b557f/quick-xml-0.41.0`.

- **No normalization.**
  - `Decoder::decode<'b>(&self, bytes: &'b [u8]) -> Result<Cow<'b, str>, EncodingError>` (`src/encoding.rs:123`). Without the `encoding` feature, which the workspace does not enable (`Cargo.toml:92`), it is `std::str::from_utf8`.
  - `quick_xml::escape::unescape` (`src/escape.rs:222-224`) calls `unescape_with` (`:265-317`). That function finds `&...;` sequences, resolves character references through `parse_number` and predefined entities through `resolve_predefined_entity`, and copies every other byte.
  - It does not touch a literal tab, LF or CR. The raw attribute value is a slice of the reader buffer with no reader-level end-of-line rewrite.
  - The revision 3 API, by contrast, was the deprecated `decode_and_unescape_value`, which delegates to `decoded_and_normalized_value_with` (`src/events/attributes.rs:340-349`).
- **Compiles as written.**
  - `&attribute.value` is `&Cow<'_, [u8]>`, which deref-coerces to the `&[u8]` parameter of `decode`.
  - `.map_err(quick_xml::Error::from)` uses `impl From<EncodingError> for Error` and `impl From<EscapeError> for Error` (`src/errors.rs:250-264`).
  - The `?` then converts `quick_xml::Error` into `OpcError::Xml` through `#[from]` (`crates/oxml-opc/src/error.rs:14`). `parse_relationship` returns the crate `Result` (`crates/oxml-opc/src/relationship.rs:1094`).
  - `unescape(&decoded)` coerces `&Cow<str>` to `&str`. The borrowed temporary lives to the end of the statement, where `.into_owned()` ends the borrow.
  - `decoder` is the existing `Decoder` parameter, and `quick_xml::escape` is a public module already used in the workspace.
- **Fails only A3's literal-read legs.**
  - The fixed writer is kept, so A1 and A2 still see `&#9;`, `&#10;` and `&#13;` in the output. Under `unescape` those references decode to their characters, so A1 item equality and A2's two opened targets pass.
  - A3's byte pin depends only on the writer and passes. A3's reference legs decode `&#9;`, `&#x9;` (`parse_number` accepts the `x` prefix, `src/escape.rs:2349-2362`) and `&#13;&#10;` to their characters and pass.
  - A3's literal-read legs keep the tab, LF or CR instead of a space and fail.
- **Other `oxml-opc` relationship tests.**
  - Pass 2 found no literal or escaped tab, LF or CR in any `Id`, `Type`, `Target` or `TargetMode` value in `crates/oxml-opc/src`.
  - `parse_relationship` also computes values for foreign attributes on a `Relationship` element but keeps only the four keys (`relationship.rs:1100-1112`).
  - The references those tests use on such elements (`&#49;`, `&#69;`, and `&#115;`, `&#x73;`, `&#97;`, `&#65;` on namespace and child attributes, `relationship.rs:1595-1717`, `:1896`, `:2000`, `:2010`) all decode under `unescape` without error.
  - The splice parser at `:992-995` is unchanged by W5.

## Defects

None.

## Smells

None.

## Nitpicks

### N1. The provenance paragraph does not record revision 4

`F-X312-design.md:9` still says "Draft revision 3 answers design contract pass 1" and names `F-X312-design.rev2.md` as the kept predecessor. It does not mention revision 4, contract pass 2 (`.claude/reviews/F-X312-design-contract-pass-2.md`, 1 defect) or the kept `F-X312-design.rev3.md` (sha256 bd2113d9). The W5 bullet at `:240` cites pass 2 D1, so the history is recoverable. Add one sentence to `:9` so the plan's header matches its body.

## Not completed

- No build or test was run. The W5 compile and outcome conclusions come from the locked quick-xml source and the `oxml-opc` source at 49753f76, not from a mutant run.
