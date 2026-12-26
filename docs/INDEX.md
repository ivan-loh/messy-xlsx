# Documentation Index

> Owns: Complete one-entry-per-file catalog of docs, governance files, and templates. Update when: durable files are added, removed, renamed, or reassigned.

On-demand catalog — routine coding sessions start in [AGENTS.md](../AGENTS.md) and open files listed here only when needed.

| File | Owns |
| --- | --- |
| `README.md` | Human-facing project overview, installation, and quick start (also PyPI landing page) |
| `AGENTS.md` | Canonical agent control plane, daily commands, change-type triggers, and DoD |
| `CLAUDE.md` | 3-line Claude Code `@AGENTS.md` eager import shim |
| `.gitignore` | Baseline secret, confidential-file, OS, Python, test, and local agent exclusions |
| `.gitattributes` | Line-ending rules (`*.sh` LF enforcement and binary markers for Excel files) |
| `LICENSE` | Project license terms (MIT License, Copyright (c) 2026 Ivan) |
| `CONTRIBUTING.md` | Branch/merge workflow, AI accountability, and reviewer convergence |
| `SECURITY.md` | Public vulnerability reporting policy (GitHub Private Vulnerability Reporting) |
| `CHANGELOG.md` | Curated history of notable shipped releases (validated by release workflow) |
| `Makefile` | Local developer targets for install, test tiers, lint, typecheck, docs, and harness |
| `mkdocs.yml` | Public MkDocs documentation site configuration (`docs_dir: docs/site`) |
| `docs/PRD.md` | Product problem, users, scope, prioritized requirements, NFRs, and open questions |
| `docs/ARCHITECTURE.md` | Durable system shape, codebase map, dependency rules, invariants, and failure posture |
| `docs/DEVELOPMENT.md` | Runtime prerequisites, extended commands, agent command safety, and repo gotchas |
| `docs/TESTING.md` | Quality gates, "only the right tests" strategy, change-type proof matrix, and test integrity |
| `docs/SECURITY.md` | Security model, trust boundaries, engineering baselines, and HITL protected zones |
| `docs/DECISIONS.md` | ADR bar, status model, human-approval rule, and ADR index |
| `docs/adr/0000-template.md` | Reusable template for single-decision Architecture Decision Records |
| `docs/RISKS.md` | Active risks, area hardening status, deliberate shortcuts/tech debt, assumptions |
| `docs/ROADMAP.md` | Coarse directional priorities (`Now` / `Next` / `Later`) and decision gates |
| `docs/plans/TEMPLATE.md` | Single living plan template (`docs/plans/<YYYY-MM-DD>-<slug>.md` for Medium/Large work) |
| `docs/site/index.md` | Public MkDocs site landing page |
| `docs/site/getting-started.md` | Public installation, quick-start, and multi-sheet guide |
| `docs/site/configuration.md` | Public `SheetConfig`, enum, and `FormulaConfig` reference |
| `docs/site/api.md` | Public `mkdocstrings` API reference |
| `docs/site/changelog.md` | Public MkDocs changelog wrapper including `CHANGELOG.md` |
| `tests/README.md` | Test corpus, contract suite, release parity, and failure reproduction guide |
| `benchmarks/README.md` | Parsing throughput/memory benchmark methodology and reproduction steps |
| `.github/CODEOWNERS` | Path-based PR review ownership and HITL protected zones |
| `.github/PULL_REQUEST_TEMPLATE.md` | PR summary, review focus, validation evidence, and references |
| `.github/ISSUE_TEMPLATE/*` | Issue chooser config, bug report, and feature request templates |
| `.github/dependabot.yml` | Weekly dependency update policy for pip and GitHub Actions |
| `.github/workflows/test.yml` | CI matrix for lint, typecheck, tests, release parity, security, docs, and package smoke |
| `.github/workflows/publish.yml` | Tag-triggered PyPI Trusted Publishing release workflow |
| `.github/workflows/harness.yml` | CI workflow invoking `scripts/check-harness.sh` |
| `scripts/check-harness.sh` | Mechanical harness check (structural hard-fails; setup warns until bootstrap finishes) |
