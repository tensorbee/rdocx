# F-X405 Q1804 warning census contract review, pass 2

Verdict: 0 defects, 0 smells, 0 nitpicks. Q-S961-INT-1811 is resolved in the prospective documentary successor.

This is a narrowly affected independent review of Root's post-pass1 errata. Read HANDOVER first, then the complete corrected proposal and PINS. Authenticated all three members of `.claude/scratch/F-X405-Q1811-warning-census-errata1-20261201/MANIFEST.json`, SHA-256 `80cadb55666cc7629627cd337cf8b30f56e2d5f6f7e2dbb7412ff34eeb1a7fcb`, and every direct input pin. The corrected proposal is9292 bytes, SHA-256 `1e8b2465a89414d412849da773ef50cde7db98e002de4e6cc248eabb523192d1`.

Independent byte/line comparison finds only the two intended replacements, at corrected PROPOSAL.md:11 and PROPOSAL.md:40. They accurately identify pinned Source9 `crates/rdocx-oxml/src/ruby.rs:160` as the distinct production CT_RubyPr::from_raw helper and preserve its real production caller at `crates/rdocx-oxml/src/ruby.rs:464`. Neither statement counts it as a CT_Ruby facade caller or a documentation mention.

All eleven original Q1804 members remain byte-exact against original manifest `3eb374178500d253d7bf7b00fff4208fe81b5f1344303fabdfb633763fdab269`. The191-source immutable input census,13 private no-caller deletions, three named test-only facade dispositions, retained production cores, existing-file scope and separate Q1810 DocPart frontier are unchanged. In particular the22 actual CT_Ruby test calls and its proposed cfg(test) disposition remain exact, while CT_RubyPr and production from_raw_with_texts remain ordinary.

The substantive bounded cleanup/scope and DocPart factual assessments in pass1 retain their applicability through unchanged authenticated inputs. This pass corrects only Q1811's documentary classification. It supplies no new API, DocPart mechanism, source grant, compiler or runtime evidence, strict-warning result, provider completion or whole F405 acceptance. Actual current-source rebind, implementation, affected verification and all previously retained work/HLD/LOCAL/final obligations remain due.

Defects: 0. Smells: 0. Nitpicks: 0.

END. Only this review report was written. No source, progress, canonical plan, Cargo, runtime, target or corrective action was performed.
