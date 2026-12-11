# S96.1 F-X408 Issue 290 and ODT repair microscope pass 2

Verdict: 0 defects, 0 smells, 0 nitpicks.
Manifest: a90b9f02d98c780e80a54d14d301ef9678dd0e6752dc29fd71f8ab9b43e23807.
Source: ee293d868f917a5c8efce21dcc4014656e24a83d1f48d7cbae2f72614f527f59.
Forward: 8a00d99f06eebc6424ddc5f1eb95520f3fdd50025d36a3ff6f4e73aee11040a7.
Independent source microscope: a70ca3a5b59bfd855688899c5b5a1d076434d23c49fa15180d830dcfa7c94edd.
Independent geometry and lexical actual review: e173946500a36308f384527ca9aced962c7d0ad73eb4072e8d1551677ba064c9.
Independent ODT actual review: 135e11660de2dfbdb8cc720891c2aeb098180d750f614de23f2898cb4a9ed2d0.

## Q4048 and Q4049

The Word singleton script path accepts the exact imported canonical page
size and unchanged canonical margin records. The original two Native
cases pass their face size and baseline and nominal height assertions.
The lower geometry control and original F408 margin retention control
also pass. Both original READY marks were observed. The display case
retains its opaque page-size fallback and the existing ODT loss
diagnostic. See `crates/rdocx-layout/src/engine.rs:12357`,
`crates/rdocx-oxml/src/document.rs:11654` and
`crates/rdocx/src/document.rs:80365`.

## Q4058 and Q4059

The ODT export path uses the same canonical geometry check and retains
its separate typed default Letter requirement. The portrait round trip's
exact original geometry tokens and unchanged default loss diagnostics
pass. The actual landscape, 1441-twip left margin and opaque variants
still emit the expected section-loss diagnostic, preserve their DOCX
output and retain diagnostics after reopen. The numbering test preserves
the original shared-definition continuation result in its plain,
override, independent and unused branches. See
`crates/rdocx/src/odt.rs:2056`, `:7635` and `:7744`.

## Scoped evidence

The isolated source and its mode-aware before and after census match.
Two locked offline build commands produced the exact library and
integration test binaries. Four geometry cases and the separate
three-case lexical subgroup passed as owned children. The ODT continuation
ran its two exact cases using the already reviewed library binary.
Both outer waits and all child waits were verified. The original
interrupted workspace outcome remains in its own record. These
observations apply to the listed cases.
