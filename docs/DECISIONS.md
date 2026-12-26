# Decisions

> Owns: ADR threshold, status lifecycle, human approval rule, and chronological ADR index. Update when: a new ADR is proposed, accepted, superseded, or deprecated.

## When to Write an ADR

- Write an ADR for hard-to-reverse or high blast-radius choices: backend reader engine switches (`python-calamine` / `openpyxl` / `xlrd`), public API/config contract shifts, optional formula-engine support policy, XML security/resource limit defaults, or Pandas/Arrow minimum version jumps.
- Skip ADRs for easily reversible local refactors, bug fixes, or tactical implementation details.

## Status Model

- `Proposed` — drafted and open for review (coding agents may draft `Proposed` ADRs).
- `Accepted` / `Rejected` / `Superseded` / `Deprecated` — **only a human owner** approves final status transitions (link both directions when superseding).

## Index

- [0001-untrusted-ooxml-resource-and-xml-limits](adr/0001-untrusted-ooxml-resource-and-xml-limits.md) — `Accepted` (2026-12-26)
- [0002-optional-formulas-backend-policy](adr/0002-optional-formulas-backend-policy.md) — `Accepted` (2026-12-26)

## Rules

- Start from [docs/adr/0000-template.md](adr/0000-template.md) and save as `docs/adr/<NNNN>-<short-title>.md`.
- Keep each ADR short and focused on one decision; supersede instead of rewriting history.
- Link accepted ADRs from [docs/ARCHITECTURE.md](ARCHITECTURE.md) or the affected owning doc.
