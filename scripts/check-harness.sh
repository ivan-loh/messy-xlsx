#!/bin/sh
# Harness mechanical sensor (POSIX sh, zero external dependencies).
# Modes: default (warn setup while BOOTSTRAP.md exists, fail after), --strict, --template.
set -eu

ROOT=$(CDPATH='' cd -- "$(dirname -- "$0")/.." && pwd)
cd -- "$ROOT"

MODE="auto"
for arg in "$@"; do
  case "$arg" in
    --template) MODE="template" ;;
    --strict)   MODE="strict" ;;
    *) printf 'Usage: sh %s [--template|--strict]\n' "$0" >&2; exit 2 ;;
  esac
done
if [ "${IS_TEMPLATE:-}" = "true" ] && [ "$MODE" = "auto" ]; then
  MODE="template"
fi

FAILS=0
WARNS=0
SETUP_SEV="fail"
if [ "$MODE" = "auto" ] && [ -f BOOTSTRAP.md ]; then
  SETUP_SEV="warn"
fi

join_csv() {
  printf '%s\n' "$1" | awk 'NF { if (n++) printf ", "; printf "%s", $0 }'
}

emit() {
  sev="$1"
  msg="$2"
  if [ "${GITHUB_ACTIONS:-}" = "true" ]; then
    esc=$(printf '%s\n' "$msg" | awk '{gsub(/%/, "%25"); gsub(/\r/, "%0D"); if (NR > 1) printf "%%0A"; printf "%s", $0}')
    if [ "$sev" = "fail" ]; then
      FAILS=$((FAILS + 1))
      printf '::error::%s\n' "$esc"
    else
      WARNS=$((WARNS + 1))
      printf '::warning::%s\n' "$esc"
    fi
  else
    if [ "$sev" = "fail" ]; then
      FAILS=$((FAILS + 1))
      printf 'FAIL: %s\n' "$msg"
    else
      WARNS=$((WARNS + 1))
      printf 'WARN: %s\n' "$msg"
    fi
  fi
}

# --- Structural checks (ALWAYS enforced: Day 0, template CI, and forever) ---
if [ ! -f .gitignore ] || ! tr -d '\r' < .gitignore | grep -qE '^[[:space:]]*(/|[*][*]/|[*])?\.env([*])?[[:space:]]*$'; then
  emit fail ".gitignore must exist and ignore .env (add a '.env' rule)."
fi

IN_GIT=0
if command -v git >/dev/null 2>&1 && [ -e .git ] && git rev-parse --is-inside-work-tree >/dev/null 2>&1; then
  IN_GIT=1
  SECRETS=$(git -c core.quotepath=false ls-files \
    | grep -E '(^|/)\.env(\.[^/]+)?$|(^|/)\.dev\.vars$|(^|/)id_(rsa|ed25519|ecdsa|dsa)$|\.(p12|pfx|jks|keystore)$|(^|/)credentials\.json$|(^|/)service-account[^/]*\.json$' \
    | grep -Ev '(^|/)\.env\.(example|sample|template)$' || true)
  if [ -n "$SECRETS" ]; then
    emit fail "Tracked secret/env file(s): $(join_csv "$SECRETS") — untrack with 'git rm --cached' and rotate immediately."
  fi
fi

if [ ! -f AGENTS.md ]; then
  emit fail "AGENTS.md is missing."
else
  LINES=$(awk 'END {print NR + 0}' AGENTS.md)
  if [ "$LINES" -gt 150 ]; then
    emit fail "AGENTS.md is $LINES lines (hard max 150, target <= 100) — move detail into docs/ and register in docs/INDEX.md."
  elif [ "$LINES" -gt 100 ]; then
    emit warn "AGENTS.md is $LINES lines (target <= 100, hard max 150) — trim or move detail into docs/."
  fi
fi

if [ -f CLAUDE.md ]; then
  FIRST_LINE=$(awk 'NR==1 {sub(/\r$/, ""); print; exit}' CLAUDE.md)
  if [ "$FIRST_LINE" != "@AGENTS.md" ]; then
    emit fail "CLAUDE.md line 1 must be '@AGENTS.md' (keeps shared rules canonical in AGENTS.md)."
  fi
fi

if [ ! -f docs/INDEX.md ]; then
  emit fail "docs/INDEX.md is missing."
else
  IDX=$(tr -d '\r' < docs/INDEX.md)
  for f in docs/*.md docs/runbooks/*.md; do
    [ -f "$f" ] || continue
    [ "$f" = "docs/INDEX.md" ] && continue
    REL="${f#docs/}"
    if ! printf '%s\n' "$IDX" | grep -Fq "$f" \
      && ! printf '%s\n' "$IDX" | grep -Fq "($REL)" \
      && ! printf '%s\n' "$IDX" | grep -Fq "(./$REL)"; then
      emit fail "Unindexed doc '$f' — add it to docs/INDEX.md or delete it if unused."
    fi
  done
  # Reverse liveness: ensure non-glob backticked column-1 paths in docs/INDEX.md exist on disk
  INDEXED_PATHS=$(printf '%s\n' "$IDX" | awk -F'|' '/^\|[[:space:]]*`[^`*]+`[[:space:]]*\|/ { p=$2; gsub(/^[[:space:]]*`|`[[:space:]]*$/, "", p); print p }')
  if [ -n "$INDEXED_PATHS" ]; then
    OLD_IFS=$IFS
    IFS='
'
    set -f
    for p in $INDEXED_PATHS; do
      [ -n "$p" ] || continue
      if [ ! -e "$p" ]; then
        emit fail "docs/INDEX.md lists missing path '$p' — remove the stale row or restore the file."
      fi
    done
    set +f
    IFS=$OLD_IFS
  fi
fi

# --- Setup-completion checks (skipped in --template; WARN while BOOTSTRAP.md exists; FAIL after) ---
if [ "$MODE" != "template" ]; then
  if [ -f BOOTSTRAP.md ]; then
    emit "$SETUP_SEV" "BOOTSTRAP.md still present — finish setup and run: git rm BOOTSTRAP.md"
  else
    if [ -f AGENTS.md ] && tr -d '\r' < AGENTS.md | grep -q 'First-time setup:.*BOOTSTRAP\.md'; then
      emit fail "AGENTS.md still has the top BOOTSTRAP.md setup line — remove it now that BOOTSTRAP.md is deleted."
    fi
    if [ -f README.md ] && tr -d '\r' < README.md | grep -qE 'BOOTSTRAP\.md|replace the template'; then
      emit fail "README.md still references BOOTSTRAP.md or template license replacement — clean up stale bootstrap text."
    fi
  fi

  if [ -f README.md ] && tr -d '\r' < README.md | grep -qE 'Delete this banner|This is the `starter-harness-'; then
    emit "$SETUP_SEV" "README.md still contains the template banner — delete the top blockquote."
  fi

  TOKEN_RE='[{][{](PROJECT_NAME|PROJECT_DESCRIPTION|OWNER_NAME|PRIMARY_LANGUAGE|DEFAULT_BRANCH|SECURITY_CONTACT)[}][}]'
  if [ "$IN_GIT" -eq 1 ]; then
    HITS=$(git -c core.quotepath=false grep --untracked -l -I -E "$TOKEN_RE" -- . ':!BOOTSTRAP.md' ':!scripts/check-harness.sh' || true)
  else
    HITS=$(find . \( -name .git -o -name node_modules -o -name .venv -o -name vendor -o -name dist -o -name build \) -prune -o -type f ! -path './BOOTSTRAP.md' ! -path './scripts/check-harness.sh' -exec grep -l -I -E "$TOKEN_RE" {} + 2>/dev/null || true)
  fi
  if [ -n "$HITS" ]; then
    emit "$SETUP_SEV" "Unresolved template tokens in: $(join_csv "$HITS") — replace with real project values."
  fi

  for co in CODEOWNERS .github/CODEOWNERS docs/CODEOWNERS; do
    if [ -f "$co" ] && tr -d '\r' < "$co" | grep -Ev '^[[:space:]]*#' | grep -qE '(^|[[:space:]])@(org/team|owner-handle|maintainer-handle)([[:space:]]|$)'; then
      emit "$SETUP_SEV" "$co has uncommented placeholder handle(s) — replace with real GitHub handles or comment out."
    fi
  done

  if [ -f SECURITY.md ] && tr -d '\r' < SECURITY.md | grep -qE 'Template stub:|replace-me\.example|replace-with-private-channel'; then
    emit "$SETUP_SEV" "SECURITY.md still contains template stub/placeholder contact — configure reporting and remove the stub comment."
  fi

  if [ -f .github/ISSUE_TEMPLATE/config.yml ] && tr -d '\r' < .github/ISSUE_TEMPLATE/config.yml | grep -Ev '^[[:space:]]*#' | grep -q '<owner>/<repo>'; then
    emit "$SETUP_SEV" ".github/ISSUE_TEMPLATE/config.yml has uncommented '<owner>/<repo>' — replace with your repo path."
  fi

  # Warn during bootstrap if LICENSE is still upstream MIT-0 (never hard-fails post-bootstrap so MIT-0 remains usable if chosen intentionally)
  if [ -f BOOTSTRAP.md ] && [ -f LICENSE ] && grep -q 'MIT No Attribution' LICENSE && grep -q 'Ivan Loh' LICENSE; then
    emit warn "LICENSE is still the upstream MIT-0 template license — replace with your license (or git rm LICENSE for proprietary code) if you do not intend MIT-0."
  fi
fi

if [ "$FAILS" -gt 0 ]; then
  printf 'Harness check failed (%d error(s), %d warning(s)).\n' "$FAILS" "$WARNS" >&2
  exit 1
fi
if [ "$WARNS" -gt 0 ]; then
  printf 'Harness check passed with %d warning(s).\n' "$WARNS"
else
  printf 'Harness check passed.\n'
fi
