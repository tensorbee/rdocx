# F-X381 Q1645 affected source pass1

Defects:0. Smells:0. Nitpicks:0.

This independently assesses only f407's four-arm Source5 change. I authored Source4's earlier Text/CDATA borrows and template type qualification. I do not recertify those changes. Unchanged inherited assessment retains its existing scope and qualifications.

Authenticated all16 Source5 payloads, manifest e838361891960a68bc0be86c01d7a014799b87b6f12a6a16499e3eb57a92e9df, complete before/after and inverse. Reversing exactly these four arms restores predecessor field ab12a3d46ab2bb48d88c4117ba942fe98a9fe19a204d8c949a617b586ee7f196 from successor76e94c8878d55d66bf60046b91da4ed6646e0086d51a7632bd72db747247c0a0. All7415 current hashes match the after map. Only field.rs changes. Other7414/source354/config30, prior Text/CDATA views, template qualification and all test inputs/assertions remain exact.

At worker crates/rdocx/src/field.rs:10479-10494, Comment, PI, GeneralRef and DocType each borrow the same event payload as explicit &[u8], then copy it once with to_vec. Their tags3/4/5/6 and match order are unchanged. Each borrow ends before the existing buffer.clear at10500. Byte content, owned lifetime and allocation shape remain identical. The locals add no decoding, parsing, slicing, arithmetic, unwrap, panic, helper, trait, generic, public API or Source authority.

The surrounding reader at10450-10503 retains complete expanded Start/End facts, decoded Text, CDATA tag2, ignored declarations and EOF behavior. No namespace, owner-local relationship, opaque envelope, error, return type, admission or budget policy changes. Concrete borrowing resolves the actual type ambiguity without reducing any equivalence or refusal predicate.

Authenticated all49 failed execution2 payloads, manifest83837cb5d1072db035d607045e9a24eb4ba8070b72e082ccff0300d805f8e4c9. Its CHECK reports the preceding Comment E0282 at10479 in lib and libtest. Those are repeated diagnostics for one compiler cause, not semantic cases. They support this bounded correction but do not prove Source5 compiles.

No Cargo, formatter, runtime, target, source/progress or other non-review write occurred. Source5 compilation, six standalone30 and Native51 interim actuals remain pending. Coupled F407/T/S, installed8, work/resource, sensitivities, HLD/scoped/full working/LOCAL and all final riders remain due. No retrospective RED, GREEN or completion credit.

END
