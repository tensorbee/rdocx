# F-X286, mandatory authority extraction investigation, pass 1

Read-only candidate investigation at canonical HEAD `0269ab4134d61a1edf430090e3aa51f5956d0de8`. No product, private overlay, plan, progress, tracker, comparator or fixture changed. No import, compiler, runtime, generator or RSS observation ran.

## Bounded conclusion

No closed extraction using one existing authority owner was found that solves BOTH failures under the unchanged endpoint and behavior contracts. This is not a universal impossibility claim.

The Native endpoint currently consists entirely of the allocation-custody certificate. Moving that complete certificate into mandatory storage preserves its semantics only by retaining the entire declared omitted payload. The binding context is a separable small part of WordPieces, but moving it alone cannot preserve the old block-alignment and publication decision. Moving the block witness too retains the forbidden model root. The two proofs also have different producer clocks and do not currently share an authority owner.

This differs from the earlier Body-fingerprint proposal. No fingerprint is replaced or normalized here. No ordinary publisher, Normal baseline, fallback, mandatory comparison or Source policy is changed. LocalCell and BindingPieces remain unqualified. Combined NativeAll/PythonAll remain held and unexecuted for the combined gate.

## Authority consumed

Approved F286 plan SHA256 `48950b57917360da515b567742890c2aa6e7a7b152e7a5f109e6ce7a39e6a187`, including A286-2/3/6, the25-mode closures, BindingPieces publication contract and boundary caution. The latest seat-return checkpoint preserves the two actual failures and explicitly holds source work.

The prior investigations are retained unchanged:

- `.claude/reviews/F-X286-owned-body-fingerprint-adapter-investigation-pass-1.md`, SHA256 `3abc791ae1e725d74f83467000f429275fe8ad532e5187502aba4af9626ab5ef`.
- `.claude/reviews/F-X286-ordinary-producer-consistency-design-investigation-pass-1.md`, SHA256 `00d720136a9e19f257d48b1ea721cb2477157b5f7615a623020e4c787da44407`.
- `.claude/scratch/S96.1-design-inputs/memory-bridge/local-cell-adapter-source-investigation-1/REPORT.md`, SHA256 `cd8eda1100d52996057a3ba4ea2e838ab947c74d0c87db43717c08b4e4913ee0`.

The existing Owned archive remains `.claude/scratch/S96.1-design-inputs/memory-bridge/owned-companions-1`. Its producer `5eaf7a33bfc8b37337315c51d96242a75bb147aaac838ecbe4f0f631f93d0db5`, actual Native artifact `55523ea0cec3b778830d470df9180819deb57ccf46243c6127f984dfa65424ef` and diagnosis `6201c6549441a5329bd524e9ed47157382cdb86534438a226a461ef93a80b7d0` are reused evidence, not new execution. The28 mandatory Body fingerprint differences and separate LocalCell302-byte output difference remain actual failures. This investigation does not repeat their raw comparisons.

## Native LocalCell: the whole existing endpoint is the certificate

`crates/rdocx/src/document.rs:7893` defines LocalCellSource with actual package key, main-part name, one strong Arc to classified bytes, and ordered root/body declaration snapshots. All five fields participate in `applies` at7926. Classification at7902 additionally requires the actual producer's owner-free result. There is no separate optional derived model, memoized scan or writer result inside this type that could be omitted while preserving a smaller current certificate.

The minimal semantic obligations exposed by those fields are:

| Obligation | Why a current mandatory value alone is insufficient |
|---|---|
| Earlier classified allocation | Package lookup gives the current Arc, not the previously classified Arc. Same-byte replacement must decline. |
| Actual stored key and selected main name | The certificate checks the stored key, not merely a fresh case-equivalent lookup. Fresh selection cannot establish that the earlier selection survived. |
| Earlier ordered root/body declarations | Current declaration vectors cannot prove equality to an earlier producer snapshot. Root/body changes can occur while the stored bytes remain unchanged. |
| Producer-established owner-free eligibility | Re-reading current bytes is a new classification of the current state, not the original capability. It can change callback admission and error order. |

These are supported distinctions, not speculative threat models. The ordinary regression `crates/rdocx/src/document.rs:93040` requires Some after construction/clone, None after same-byte allocation replacement, None after declaration change, and Some after actual save/reopen. Native candidate admission at40058 resolves the actual table index before the certificate, invokes the callback only on success and checks actual candidate limits. Commit at40105 asserts that same capability. A fresh current-byte proof, epoch guessed from revision state, address hash or unconditional direct route changes that contract.

Current package storage at `crates/oxml-opc/src/package.rs:69` holds current part Arcs. `set_part` at566 replaces one without retaining a previous allocation epoch. Its trusted-baseline flag is read provenance, not a per-part custody record. Document's current declaration fields at `crates/rdocx/src/document.rs:8018` and blocked flag do not supply the missing earlier snapshots.

### Concrete production and lifetime seams

The actual existing certificate owner is already one Document field, not a history chain:

- New package: document.rs25042, after real plain-local classification.
- Actual read/open:27697, after actual namespace/owner classification.
- Main source installation:17101, after installation of the actual parsed source and declarations.
- Actual flush/publication:30180, after establishing the newly emitted owner-free state.
- Staged clone:25213 clones the certificate, sharing its byte Arc and cloning its names/declaration vectors.
- In-place direct commit:40105 keeps the certificate while changing the typed table. Layout invalidation at27771 does not clear or mint it.

The current private Source16 constructor at private document.rs7985 suppresses this complete owner for LocalCell, and clone at26083 suppresses carry. Restoring it in a new mandatory field would therefore restore the declared endpoint, including its key and strong root. Calling it an authority instead of a cache does not prove actual omission.

The byte Arc has an important lifetime effect. Each certificate contributes a real strong handle to the selected allocation. After package replacement, its old allocation may remain alive until certificate replacement or Document drop. A staged clone has its own certificate handle. Moving that SAME handle without cloning could preserve this effect, but then LocalCell still retains its entire current payload. Replacing it with Weak, a pointer-only identity, fresh lookup or a new shared wrapper does not preserve the same strong-owner behavior and needs separate proof. Other optional Parsed/writer roots cannot serve as the mandatory owner because NativeAll omits those too.

Thus no nonempty residual optional LocalCell payload has been identified after extracting the authority. Under the current registry, source-only reclassification would contradict actual constructor/key/carry absence, not qualify it.

## BindingPieces: context extraction is possible but insufficient

`crates/rdocx-py/src/document.rs:5550` stores context, block records and related-part records together. Context itself is a distinct value and could mechanically move, once, to mandatory binding state without moving block/part payloads. It is the existing `BodyItemContext` type, not a new cache family. But this is only a partial factoring candidate, not a closed repair.

BodyItemContext is a part name, five complete namespace/writer vectors and a blocked flag at `crates/rdocx/src/document.rs:1881`. Its producer at36415 includes model extra namespaces/root attributes as well as opened root/body declarations and effective bindings. Its documented `read_facts_compatible` at1898 deliberately is NOT source/opening identity. General assemble uses that compatibility at binding document.rs5604, whereas local cell publication requires exact equality at11700. Both distinctions must survive.

A mechanically explicit factoring signature could be:

```rust
fn assemble(
    &self,
    document: &rdocx::Document,
    previous_context: Option<&rdocx::BodyItemContext>,
) -> (
    Self,
    Option<rdocx::BodyItemContext>,
    Option<(Vec<WordOwnerAddress>, WordIndexProjections)>,
);
```

This illustrates moving the existing context ownership out of WordPieces, not an approved callable. Current early source/duplicate-part failures return `self.clone()` at5582/5591, so the extracted owner must retain the old context in those branches. Successful assembly replaces it with the actual current context. Default/reset must preserve None. Cache-only block clearing must leave it present. A new call that always installs current context would lose the actual changed-context discriminator.

Required transfer seams would include PreparedWordRevision at4772, prepare/commit at11565/11569, pending installation at11581, authority initialization at12413, property adoption at12162, and direct splice/update at5745. These are existing ownership transfers, not permission to introduce an additional retained context copy. Private clone/reopen at Source16 binding document.rs15042 constructs a fresh facade from the real Native result, with its normal scope initialization. It does not carry old binding RevisionStates/context into the new facade.

### The unresolved block witness

Even with the one context value extracted, local admission still needs pieces count, the selected old model's `aligned_block` equality and owners availability at binding document.rs11692. `WordBlockPiece.block` at5537 is a strong Arc to a complete earlier BodyContent model. `aligned_block` at5556 compares that model to the current actual block. `qualified_block` also checks actual by-value reuse and Field exclusions. It is not a root-namespace guard alone.

Mandatory WordReadFacts at4451 contain only None, paragraph text or row/cell paragraph counts. Owner/index/scope state does not contain a complete old table, properties, opaque content or all model-equality inputs. It cannot independently answer this old-model equality question. Native DocumentModel's opening-clone token is also not that witness: it concerns a whole actual opening, disappears on mutable access and may already be absent when a post-edit piece is built. CloneModelProof is itself omitted by the appropriate parent modes. It cannot be borrowed as hidden mandatory authority.

Retaining an extracted Arc to `piece.block`, a copy of its complete model or the old derived owners would keep the very optional payload that BindingPieces must omit. A replacement alignment generation/key not already maintained by mandatory producers is new surrogate history. A fresh current model cannot answer whether it equals the removed old model. Always falling back can change publication/scopes/errors and is not a closed substitute.

The retained Source6 context-change operation directly replaces Native inner while keeping binding state at the same serial, and its cache-negative operation clears blocks while leaving context. These actual controls are at private binding document.rs20559 and20569. They distinguish the clocks and cache states. They cannot be removed or rewritten because one context value was made mandatory.

### Representation remains a separate obligation

WordPieces.inventory creates the intentional checked-lookup Body representation at binding document.rs5783. Full owner construction at5997 uses physical Native snapshots. Extracting context does not itself route omission through the same actual inventory producer, nor reproduce its failed-eligibility branch. Native public fingerprint Eq/Hash and stale checks remain observable at `crates/rdocx/src/document.rs:1248` and31011.

A common real inventory producer over freshly read transient facts might be further technical design input, but must preserve all actual readers, failure classification, relationship checks, scopes and publication selection. It is not established by retaining context, and no such rewrite is selected here. Reusing the existing debug unfingerprinted comparison would simply waive the raw contract and remains prohibited.

## Why the two guards cannot currently share one existing owner

LocalCellSource proves earlier classified byte allocation and ordered declarations. BodyItemContext proves the binding publication's writer/read environment, and aligned_block proves an earlier complete model value. They need not be minted or invalidated together. Typed local edits deliberately retain the Native certificate while changing the model. Direct Native replacement can update its certificate/context while leaving the binding's old context and piece witness in place. A generic generation or shared current-root lookup collapses these source-supported distinctions.

Nor is BodyItemContext already an opaque source-capability carrier: it is publicly exported with Clone/Debug/Eq and a documented read-facts relation. LocalCellSource is private. Combining them would require a concrete representation and cross-crate access design, without changing those public relations or adding roots. Reusing an existing type name is not proof that the new semantics preserve that contract.

## Footprint, history and precise stopping point

If a future ordinary factoring merely moves an existing owner, accounting must count the same real allocation once and every actual edge separately. Native byte payload shared with the package is not a second byte allocation, but its extra strong handle and retained old allocation are real. Certificate key/name and both declaration-vector/String capacities are real owned memory. Binding context owns all five vector/String sets. Moving inline fields can change padding and staging lifetimes, so no exact layout or RSS equality follows from this report.

Moving one latest context rather than appending versions could be structurally bounded, but that is not executed N/4N, last-owner or destructor proof. Keeping optional model roots can remain a bounded cache and STILL violate true omission. A new mandatory owner must not keep a hidden optional child reachable. Existing strong/Weak/no-added-Weak/COW, held-root, clone/reopen and drop-order controls remain mandatory and separate from deciding RSS. No observer or new root may be added to those deciding checkpoints.

The exact current blocker is not an unanswered user budget preference. A closed amendment would need either a genuine residual optional LocalCell payload after authority separation, or an explicit reviewed revision of that endpoint's meaning. The former has not been identified, and the latter changes the unchanged25-endpoint absence contract. Binding additionally needs an exact non-model authority for the old alignment/availability decision, or a separately proved ordinary producer mechanism that preserves every required outcome without that witness. Neither exists in the inspected mandatory state.

Therefore no product implementation or private adapter is recommended from this pass. No additional fixture, runtime campaign, Normal rewrite, favorable fallback or automatic protocol waiver is requested. Original31-field comparison, raw mandatory IDs/bytes, all25 closures, BindingPieces, ordinary/private calibration, N/4N and three-pair RSS protocols/budgets remain unchanged. The actual28 and302-byte failures remain, with combined modes held rather than called executed failures. Root retains all contract adoption, source-seat and status authority.

## Exact current source pins

| Canonical file | SHA256 |
|---|---|
| crates/rdocx/src/document.rs | `b08fbfb2e3768adf9c1cf8e4a6e5e2911fc5a7226724f5cc9a9a3bf5ed7e3be8` |
| crates/rdocx-py/src/document.rs | `c2979bd93d7e8deeaa0c48a2da0b8ccf6e4883f69f997d060f088aeeb618e5d9` |
| crates/oxml-opc/src/package.rs | `886e30764dafd53ce1bb821de310ee7c3b44954fd25d7934d5f81b9866dba43d` |
| crates/oxml-py-support/src/lib.rs | `96e9810aba46ea243de03a3e79058bd3402520f625418da9d702254646edf19c` |

Canonical citations above refer to those exact files. Private citations refer only to the held export `/Users/atulsharma/Documents/projects/tensorbee/rdocx-s961-f-x286-codex/.claude/scratch/f-x286-private-mechanics/source`.

Source16 manifest `05c50e1638cda8ed3a2751e69aece0fc59fd1dfbf147f4f609e52d77f2b010f1` matches all4,419 actual held files. Actual patch SHA256 is `3acda926e244010db15dede6f74b112c1bb2bd056130e55d9a583bebceff8cf4`. The private Native document hash is `2a632b788ba9f3242b5985f8207569c11e61d4bb1d4cb8b9fc02bbd4f39df8aa`, and private binding document hash is `2999ac3ade17b89fb0c6fd6985447e3d05ce64420bf383ec531ac2b17e0af300`. Current canonical owner hashes equal those consumed by the preceding ordinary investigation despite later unrelated commits. No applicability to an unbuilt future source is claimed.
