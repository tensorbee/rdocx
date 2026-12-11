# F-X393 remaining tests source pass 2

Affected Q862 byte-fixture correction only. Defects: 0. Structural smells: 0. Nitpicks: 0. No execution or source changes performed.

Authenticated all seven ordinary members and manifest SHA256 `534dc9bae7799f354bee6770c447c384354405ff72453b315c62f0ba20e57927`. Complete forward/inverse diffs reproduce the recorded images. The inverse recovers c249a245 exactly. Fixed template SHA256 is `3fcfb2a1b73313c7f90f8981094a09ceae301997162709c4545003497fb13246`.

At worker `crates/rdocx/src/template.rs:7283`, only the exact opaque glossary input literal's conversion changes from String ownership to as_bytes().to_vec(). This supplies Vec<u8> required by CT_P.extra_xml at canonical `crates/rdocx-oxml/src/text.rs:17327`. Literal contents, raw insertion position, all assertions and other file bytes remain unchanged. The explicit allocation owns test input bytes and adds no product carrier, Source or permission mechanism.

The old nine tests and the 233450-byte product/observer prefix890c2995 remain byte-exact. Pass1 D1 is closed in source. All three new tests remain UNRUN, with no compiled membership, stage, fixed-success or full LOCAL credit inferred. Prior broader qualification limits and final obligations remain. End of affected review.
