# rdocx-html

<p>
  <img src="https://raw.githubusercontent.com/tensorbee/rdocx/main/docs/assets/rdocx-logo.svg" alt="rdocx logo" width="80">
</p>

`rdocx-html` converts assembled WordprocessingML content into portable web
text. It produces complete HTML, embeddable fragments, and Markdown directly
from semantic Word content without running pagination.

## Capabilities

- Complete HTML document output and body-only fragments.
- Markdown conversion from the same semantic input.
- Style, numbering, link, and image projection through `HtmlInput`.
- A flow-output path with no page-layout or fixed-output dependency.
- Semantic tables, lists, hyperlinks, images, fields, and run formatting lower
  through one owned input model for both complete and fragment output.

## Measured footprint and speed

The archive row uses `cargo package --locked --allow-dirty --no-verify` with all 22 local package patches. Compilation and publication verification are separate gates.

| Measurement | Value | Version | Platform | Build mode | Input | Command | Statistic | Measured on |
|---|---|---|---|---|---|---|---|---|
| Crates.io archive: rdocx-html | 63,127 compressed bytes, 303,906 member bytes, 11 members | 0.19.0 | macOS 27.2.1, arm64 | `cargo package --locked --allow-dirty --no-verify` | Tracked `rdocx-html` package inventory | `python3 scripts/readme_doctests.py --record-measurements` | gzip archive bytes, tar member bytes, tar member count | 2026-12-28 |

## Use it when

Use this crate when an application already owns `HtmlInput`. Use the high-level
[`rdocx`](https://docs.rs/rdocx) facade when starting from a DOCX package or
when HTML import is required.

## Relationship

`rdocx` prepares the `HtmlInput` consumed here. This conversion path is
independent of pagination and PDF rendering.

## Example

```rust,no_run
use rdocx_html::{HtmlInput, HtmlOptions, to_html_document, to_markdown};

fn export(input: &HtmlInput) -> (String, String) {
    (
        to_html_document(input, &HtmlOptions::default()),
        to_markdown(input),
    )
}
```

```toml
[dependencies]
rdocx-html = "0.19.0"
```
