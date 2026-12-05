# F387 Q2578 dedicated SDT fixture affected source review

Verdict: 0 defects, 0 smells, 0 nitpicks.

Root independently reviewed the shared-helper-only diff, actual source admission and sealed before/after preservation. All39 manifest members authenticate and actual worker Text equals the afterimage. This is affected review, not full implementation or provider qualification.

The old single-Run SDT fixture is preserved explicitly at `crates/rdocx-oxml/src/text.rs:74630`. Ordinary and observed parsing must agree in model and serialized XML. The retained control must contain the one original physical Run, no materialized Field and exact original Run bytes. These assertions distinguish preservation from reconstructed child authority.

The supported positive uses separate actual Begin, instruction, Separate, cached text and End Runs. This matches the existing pure-Begin admission in `crates/rdocx-oxml/src/content_control.rs:3860`. That function returns without projecting a Field when no pure Begin exists at :3864. No product parser or admission rule changed. The helper retains all existing actual owner-count, producer-slot, source, tape and negative assertions after selecting this supported fixture. Other fixture strings do not enter the exact SDT replacement condition.

Correctness, regression discrimination, contract boundaries and structural checks yield no additional affected findings. Production remains byte-exact. All39 individual bodies remain exact while the shared helper changes intentionally. The current Text SHA256 is `f17323dc02fa255db5c176cfe4aae6567b71655c8b63f686934127b3b1922547`.

The proposed cases have not compiled or run on this source. B wrapper ownership and C scanner completion remain unresolved, and no GREEN, full39, provider or final acceptance is awarded. Only this report was changed. Review ENDED.
