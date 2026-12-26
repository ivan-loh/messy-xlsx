# Development

> Owns: Local environment, prerequisites, extended commands, agent command safety, and repo gotchas. Update when: runtime versions, env vars, commands, or local workflows change.

## Stack Summary

- Primary language: `Python (>=3.11)`
- Default branch: `main`
- Supported CI Python matrix: `3.11`, `3.12`, `3.13`, `3.14` across `ubuntu-latest`, `macos-latest`, `windows-latest`
- Core runtime dependencies: `defusedxml>=0.7.1`, `numpy>=2.4.0`, `openpyxl>=3.1.5`, `pandas>=3.0.0`, `pyarrow>=23.0`, `python-calamine>=0.10.0`
- Optional extras: `formulas` (`formulas>=1.3.4`), `xls` (`xlrd>=2.0.2`), `all`, `dev` (`pytest`, `pytest-cov`, `pytest-benchmark`, `hypothesis`, `xlwt`, `ruff`, `mypy`, `pre-commit`), `docs` (`mkdocs>=1.6,<2`, `mkdocs-material`, `mkdocstrings[python]`)

## Prerequisites

- Python `3.11+` (recommended: `3.12` via `uv` or `venv`)
- `pip` or `uv` for editable installation:
  - Standard dev + optional extras: `make install` (`pip install -e ".[dev,all]"`)
  - With docs & CI security/build tools: `pip install -e ".[dev,all,docs]" bandit pip-audit build twine`
- Zero external services (no DB, Docker, or cloud credentials required).

## Commands

Canonical daily commands (`Install`, `Run`, `Test`, `Lint / Format`, `Build / Verify`) live in [AGENTS.md](../AGENTS.md#commands). Extended verification commands:

| Task | Command | Notes |
| --- | --- | --- |
| Harness check | `make harness` (`sh scripts/check-harness.sh`) | Structural & setup gate (`--strict` fails on setup warnings) |
| Fast contract gate | `make test-contracts` | Inner-loop target (`-m contract --benchmark-disable`, ~10s) |
| Targeted test (single file/case) | `pytest tests/<path>::<test> --import-mode=importlib -q --tb=short --benchmark-disable` | Inner-loop target `<10s` |
| Fast non-slow suite | `make test-fast` | Excludes `@pytest.mark.slow` |
| Full test + coverage | `make test` | Enforces `--benchmark-disable --cov-branch --cov-fail-under=75` |
| Hypothesis deep run | `HYPOTHESIS_PROFILE=nightly pytest tests/ -k "hypothesis or properties" --import-mode=importlib --benchmark-disable` | Runs 250 examples/property (CI profile uses deterministic 40 examples) |
| Typecheck | `make typecheck` | Runs strict `mypy src/messy_xlsx/` (scoped overrides in `pyproject.toml`) |
| Security checks | `bandit -r src/messy_xlsx/ -c pyproject.toml --severity-level medium && pip-audit` | Mirrors CI `security` job |
| Docs strict build | `make docs-build` (`mkdocs build --strict`) | Requires `.[docs]` extra; builds `docs/site/` |
| Release parity vs baseline | `make test-release-parity` | Compares committed `.xlsx` fixtures against baseline release |
| Build & artifact verify | `python -m build && twine check dist/* && make test-artifacts && python tests/package_smoke.py --allow-editable` | Enforces exact wheel/sdist allowlist (install built wheel in a fresh venv to run `package_smoke.py` without `--allow-editable`) |
| Benchmarks | `make benchmark` | Runs `tests/test_performance/` with `--benchmark-only` |
| Full pre-PR verify | `make ci && make docs-build && make harness` | Superset gate before PR handoff |

## Inner-Loop & Tool Legibility

- Iterate with targeted `pytest ... --benchmark-disable` + `make lint` + `make typecheck` (`<15s`), then run `make ci && make docs-build && make harness` before handoff.
- **Never mask exit codes:** Do not pipe test or verify commands through `head`/`tail`/`grep` without `set -o pipefail`; use `pytest -q --tb=short -x` instead.

## Agent Command Safety

- **Safe (run autonomously):** Read-only inspection, `sh scripts/check-harness.sh`, targeted/full pytest, `ruff`, `mypy`, `bandit`, `pip-audit`, `mkdocs build --strict`, local wheel/sdist build + artifact/smoke checks.
- **Restricted (ask before running):** Adding/upgrading dependencies (verify legitimacy & license), git history rewrites, commits/pushes to `main`, tagging releases, PyPI publishes, PR merges.
- **Blocking / interactive (never run inline):** `make docs` (`mkdocs serve` live-reload server) or interactive prompts.

## Environment Rules

- Automated tests run **100% offline** with zero required environment variables or secrets.
- Optional test tuning env vars: `HYPOTHESIS_PROFILE` (`dev` | `ci` | `nightly`).
- Never commit `.env`, credentials, or confidential/real-world spreadsheets.

## Non-Obvious Landmines / Gotchas

- **MkDocs vs Harness `docs/` layout:** Public MkDocs pages live in `docs/site/` (`docs_dir: docs/site` in `mkdocs.yml`) to prevent a macOS/Windows case-folding collision between `docs/index.md` and `docs/INDEX.md` and to keep internal harness docs out of `mkdocs build --strict`.
- **Strict wheel/sdist allowlist (`tests/test_release_artifacts.py` + `hatch_build.py`):** Packaging tests enforce an exact byte-for-byte file list. `pyproject.toml` pins `license-files = ["LICENSE"]` and sdist `include = ["/src", "/CHANGELOG.md"]`. Do not place non-`.py` files (other than `py.typed`) inside `src/messy_xlsx/`.
- **`.gitignore` spreadsheet invariant:** `tests/test_release_artifacts.py` fails if any `.gitignore` line names a literal spreadsheet filename (`.xlsx`/`.xls`/`.csv`/etc. without `*`).
- **Pre-commit large-file limit:** `.pre-commit-config.yaml` enforces `--maxkb=500`; do not stage `uv.lock` or large binary workbooks.
- **Pandas 3 `StringDtype`:** `pandas>=3.0.0` defaults string Series to `StringDtype`, not `object`. Tests asserting `object`-dtype behavior must pass `dtype=object` explicitly.
