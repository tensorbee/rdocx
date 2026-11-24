# F-X386 affected microscope pass 7

Scope: Q847 one-byte splice spelling only. No execution performed.

Defects: 0. Structural smells: 0. Nitpicks: 0.

Authenticated all five ordinary packet members and manifest SHA256 `c1b933947cfbc7af9d5a75d484d8e87b72973cd1de39e83f121eabd650526353`. The unique literal forward replacement and inverse reproduce the complete revision.rs images exactly. Both unified diffs match their respective transformations. Current revision.rs matches fixed SHA256 `b6256e5506ef8026a78d50010d590dc549d7913a72078a6bb5b74dbfc5450c18`, against predecessor `784aad627d9cf00480f24f802bf8bc7ee0c3b914b550e84731b2c859f9408e3e`. Current comparison.rs remains `35e27199c76efec7b2690cd47aab7bc31fbfaa797f25b3281451add46e1b1d8c`.

At worker `crates/rdocx/src/revision.rs:2684`, `[b'/']` becomes `*b"/"`. Both expressions produce the concrete array `[u8; 1]` containing byte 47. The splice range, insertion order, branch, helper return and all other file bytes are unchanged. This introduces no API, behavior, suppression or assertion change.

The original strict Clippy byte_char_slices failure remains historical evidence. Prior Native/public and mutation outcomes bind their pre-repair source receipts. This equivalent spelling preserves source applicability without creating new compiled evidence. Corrected strict lint and narrow self-closing controls remain pending at this review boundary. No full-gate or final acceptance credit is inferred.
