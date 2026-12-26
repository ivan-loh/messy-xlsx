# Plan: Title

> Copy to `docs/plans/<YYYY-MM-DD>-<slug>.md` for **Medium** or **Large** changes only (skip Trivial/Small per `AGENTS.md`).
> **Anti-Fossil Rule:** Plans are point-in-time records, not living truth. Compound durable facts into owning docs before merge, mark `Status: Shipped` in the shipping PR (or `git rm` if abandoned), confirm untouched `Draft`/`In Progress` plans >30 days old with the owner before deleting, and batch-move `Shipped` plans to `docs/plans/archive/` once >15 accumulate.

- **Status:** `Draft` (`Draft` -> `Approved` -> `In Progress` -> `Shipped` | `Superseded`)
- **Size:** `Medium` | `Large`
- **Owner / Approver:** `@owner`
- **Updated:** `<YYYY-MM-DD>`

## 1. Problem, Scope & Non-Goals

- **Problem:** 1–2 sentences on the user or system problem.
- **In scope:** Concrete deliverables.
- **Non-goals:** Explicitly out of scope to prevent scope creep.

## 2. Acceptance Criteria

- [ ] **AC-1:** Observable, testable outcome
- [ ] **AC-2:** Observable, testable outcome
- [ ] **AC-3:** Observable, testable outcome

## 3. Technical Approach & Affected Areas

- **Approach:** Key design choice, interfaces/data flow, and tradeoffs.
- **Affected areas:** Code paths, docs, and external systems.
- **Security / Ops / ADR impact:** Auth, secrets, PII, migrations, telemetry, and whether an ADR (`docs/DECISIONS.md`) is required — or `None`.

## 4. Non-Breaking Invariants & Rollback

- **Must not break:** Existing contracts, data integrity, or invariants to preserve.
- **Rollback:** Exact revert, feature-flag toggle, or N-1 expand-and-contract safe rollback (avoid destructive down-migrations in production).

> **Gate 1 — Spec & Plan Approval:** Stop here until the owner approves Sections 1–4 (and sets `Status` to `Approved`, or explicitly instructs you to mark it `Approved`). Do not edit implementation code before approval.

## 5. Living Progress, Decisions & Handoff

<!-- Update in place as slices complete; keep entries 1-line and delete obsolete notes. -->

- [ ] Slice 1: `<goal>` — verify: `<command>`
- [ ] Slice 2: `<goal>` — verify: `<command>`
- **Decisions & surprises:** Dated 1-line log of tradeoffs and discoveries; promote long-lived choices to `docs/adr/`.
- **Next handoff:** Single sentence naming the exact next step for a fresh session, or `Complete`.

## 6. Gate 2 — Ship & Compound

- [ ] All ACs verified; exact command + outcome evidence pasted in PR or task summary
- [ ] Durable behavior, architecture, security, and contract/ops changes compounded into owning `docs/*.md` (and `CHANGELOG.md` if user-visible)
- [ ] Long-lived decisions recorded as a `Proposed` ADR in `docs/adr/` per `docs/DECISIONS.md` (if applicable)
- [ ] Material risks or hardening shortcuts logged in `docs/RISKS.md`
- [ ] `Status` flipped to `Shipped` in the shipping PR (or `git rm` this file if abandoned)
