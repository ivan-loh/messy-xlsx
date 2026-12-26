# AGENTS

## Commands

Canonical daily commands (`docs/DEVELOPMENT.md` links here):

- Install: `make install` *(add `pip install -e ".[docs]"` for local MkDocs builds)*
- Run: `N/A — Python library (import messy_xlsx; see tests/package_smoke.py)`
- Test: `make test-contracts` *(fast contract gate)* · `make test` *(full suite + coverage)*
- Lint / Format: `make lint` · `make format` · `make typecheck`
- Build / Verify: `make ci && make docs-build && make harness`

## Working Rules

- Never invent commands, checks, release steps, security contacts, or ownership; update owning docs only once verified against live code.
- Run documented safe commands and read-only inspection autonomously (see `docs/DEVELOPMENT.md`); ask before destructive, external-state, or delivery actions (direct pushes to `main`, PR merges, tags, PyPI releases).
- Promote recurring failures to types, lints, tests, or hooks before adding prose rules here; keep `AGENTS.md` <= 100 lines of executable rules only (put rationale in code comments or ADRs).
- Delete stale guidance instead of layering contradictory notes; if two docs disagree, fix the owning doc and align the other in the same change.
- Never bypass hooks (`--no-verify`), disable lint rules, or weaken/skip failing tests to go green (fix the root cause or stop and ask); never edit governance/security guardrails without explicit human approval.
- Keep test fixtures synthetic and PII-free: never commit real customer/employee/ERP data or literal spreadsheet filenames in `.gitignore`.
- Size the workflow to the change — skip plans for trivial and small work:
  - **Trivial** (typos, 1-line tweaks): edit directly; run relevant check.
  - **Small** (1–3 files, localized fix, no contract/schema/security change): reproduce bugs with a failing test first; no plan.
  - **Medium** (ambiguous feature, public API/contract change, or real tradeoffs): copy `docs/plans/TEMPLATE.md` to `docs/plans/<YYYY-MM-DD>-<slug>.md` and get Gate 1 approval before coding.
  - **Large** (cross-cutting architecture, breaking changes, multi-session, or risky release): copy `docs/plans/TEMPLATE.md`, check ADR need, get Gate 1 approval, and execute in reviewable slices.

## Read Before Editing

Open only the matching doc(s):

| Before changing... | Read first |
| --- | --- |
| Product scope, user-facing behavior, or requirements | `docs/PRD.md` |
| System boundaries, components, invariants, or codebase map | `docs/ARCHITECTURE.md` |
| Untrusted input parsing, PII, supply chain, or trust boundaries | `docs/SECURITY.md` |
| Test layers, fixtures, corpus rules, or quality gates | `docs/TESTING.md`, `tests/README.md` |
| Prerequisites, extended commands, command safety, or gotchas | `docs/DEVELOPMENT.md` |
| Major technical/process decisions or PR workflow | `docs/DECISIONS.md`, `CONTRIBUTING.md` |

Full document map: `docs/INDEX.md`.

## Definition of Done

- Run `sh scripts/check-harness.sh` plus the change-matched proof commands from `docs/TESTING.md` and attach exact commands + observed outcomes.
- Owning docs synced in the same change; update `docs/INDEX.md` if durable docs are added, removed, or renamed (not individual `docs/plans/` or `docs/adr/` entries).
- Long-lived decisions meeting `docs/DECISIONS.md` recorded as a `Proposed` ADR in `docs/adr/` (human owner approves final status).
- Medium/Large plan closed out via Gate 2 (durable facts compounded into owning docs; `Status: Shipped`).
- Material risks or hardening shortcuts logged in `docs/RISKS.md` (routine cleanup belongs in issues/PRs).
