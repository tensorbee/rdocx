# S97, archive measurement follow-up, pass 1

**Reviewed**: The working README and measurement table diff at canonical HEAD `1170c2830725e458710fee6e61b608905e99d6b5`.
**Verdict**: 0 defects, 0 smells, 0 nitpicks.

## Defects

None. The five updated archive tuples exactly match the observations from the integrated README gate. I independently applied the repository's `archive_measurement` to the five retained `.crate` files, which returned the same values. The date and platform agree with the measurement host, macOS 27.2.1 on arm64 on 2026-12-17. `/private/tmp/rdocx-s97-integrated-gate.ipupFd/readme-doctests.log:1`, `scripts/readme_doctests.py:375`, `scripts/readme_doctests.py:395`, `scripts/readme_doctests.py:402`, `scripts/readme_doctests.py:1304`.

| Package | Compressed bytes | Member bytes | Members | README |
|---|---:|---:|---:|---|
| oxml-pdf | 166,908 | 772,204 | 14 | `crates/oxml-pdf/README.md:24` |
| rdocx | 6,134,644 | 66,377,027 | 37 | `README.md:44` |
| rdocx-cli | 149,556 | 732,197 | 8 | `crates/rdocx-cli/README.md:51` |
| rdocx-layout | 569,796 | 3,099,316 | 15 | `crates/rdocx-layout/README.md:23` |
| rdocx-oxml | 1,649,123 | 10,196,504 | 32 | `crates/rdocx-oxml/README.md:22` |

## Smells

None.

## Nitpicks

None.

## Evidence and pending checks

The Python syntax tree is identical outside the three measurement dictionaries. The five archive member counts, five README row byte lengths, 10 MiB archive size bound and 64-byte compression tolerance are unchanged. No Cargo command ran during this review. The integrated README retry still needs to confirm the rebuilt archives carry the updated README bytes and meet the existing compression tolerance. `scripts/readme_doctests.py:402`, `scripts/readme_doctests.py:1349`, `scripts/readme_doctests.py:1384`.
