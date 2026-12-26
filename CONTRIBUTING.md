# Contributing

> Owns: Branch/merge workflow, AI-assisted contribution accountability, and reviewer convergence norms. Update when: branch strategy, AI contribution rules, or review expectations change.

## Branch & Merge Basics

- Branch off `main` with short-lived, single-purpose branches.
- Run the required checks defined in [docs/TESTING.md](docs/TESTING.md) (`make ci`, `make docs-build`, and `sh scripts/check-harness.sh`) before opening a PR.
- Use [.github/PULL_REQUEST_TEMPLATE.md](.github/PULL_REQUEST_TEMPLATE.md) for every PR so validation evidence and risk callouts stay consistent.

## Contribution Flow

1. Start from a clear issue or an approved plan (`docs/plans/<YYYY-MM-DD>-<slug>.md` for Medium/Large changes per [AGENTS.md](AGENTS.md)).
2. Keep changes focused and update affected owning docs (including `docs/site/` user docs and `CHANGELOG.md` for user-visible changes) in the same PR.
3. Keep all test fixtures synthetic and PII-free; never add individual spreadsheet filenames to `.gitignore` (`tests/test_release_artifacts.py` enforces this).
4. Attach exact validation commands and observed outcomes in the PR description.
5. Request review from owners listed in `.github/CODEOWNERS` (when enabled).

## AI-Assisted Contributions & HITL Protected Zones

- **Humans own every merged line:** Never open unreviewed or uncomprehended AI-generated code for collaborators.
- **Ship proof, not prose:** Link the producing issue/plan and attach real command outputs; never weaken or silence tests, types, or linters without explicit justification.
- **Protected zones & dependency vetting:** Follow the dependency anti-slopsquatting and mandatory human-review rules (`/.github/`, `/scripts/check-harness.sh`, `**/AGENTS.md`, `**/CLAUDE.md`, `/SECURITY.md`, `/docs/SECURITY.md`, `/pyproject.toml`, `/hatch_build.py`) defined in [docs/SECURITY.md](docs/SECURITY.md) and `.github/CODEOWNERS`.

## Reviewer Convergence Norms

- **Bias to merge** once invariants, security boundaries, and validation proof hold.
- **Block on high-severity defects only** (correctness, security, silent data corruption, major maintainability); prefix non-blocking suggestions with `nit:`.
- **Converge in 1–2 rounds:** Implementers address each comment by choosing one of **fix**, **defer** (logged in [docs/RISKS.md](docs/RISKS.md) or an issue), or **push back** with rationale. Escalate recurring architectural disagreements to a `Proposed` ADR in [docs/DECISIONS.md](docs/DECISIONS.md).
