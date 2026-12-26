# Roadmap

> Owns: Coarse directional sequencing (`Now` / `Next` / `Later`) and milestone decision gates. Update when: top priorities or release milestones shift.

Coarse outcomes only — tactical tasks live in GitHub Issues, active feature plans in `docs/plans/`, and risks/debt in [docs/RISKS.md](RISKS.md).

## Now

- Cut `v0.14.0` release with the completed OOXML security/resource hardening ([ADR 0001](adr/0001-untrusted-ooxml-resource-and-xml-limits.md)), numeric/date/PyArrow fidelity fixes, real `messy-xlsx[formulas]` integration ([ADR 0002](adr/0002-optional-formulas-backend-policy.md)), direct `xlrd` fallback (pandas 4.0 ready), PEP 561 downstream typing, and hardened CI matrix.

## Next

- Consolidate the 8 duplicate `.xlsx` fixtures in `tests/samples_messy/` & `tests/generated_messy/` into deterministic in-code perturbation builders.
- Incrementally pay down the 3 remaining `C901` complexity exemptions (`structure_analyzer.py`, `csv_handler.py`, `workbook.py`) and audit unused pre-1.0 config fields before `1.0.0`.
- Evaluate migrating public docs (`docs/site/`) from `mkdocs-material` to Zensical ahead of the May 2027 EOL horizon.

## Later

*(Not committed — coding agents must **not** implement `Later` items proactively without promotion to `Now`.)*

- Optional configurable cell-grid cap (`SheetConfig.max_cells`) if downstream workloads legitimately exceed the `25_000_000`-cell single-sheet default.
- Multilingual / non-ASCII header-scoring weights in `StructureAnalyzer`.
- Stable `1.0.0` public API freeze.

## Decision Gates

- **`0.14.x` → `1.0.0` readiness:** Zero open `Critical`/`High` risks in [docs/RISKS.md](RISKS.md), all CI matrix legs (`test`, `test-core`, `lint`, `security`, `docs`, `build` + PEP 561 wheel mypy) green, and deprecation decisions finalized for unused pre-1.0 config fields.
