#!/usr/bin/env bash
# Create public GitHub repo under Artem_Perminov and push all files.
# Requires: GITHUB_TOKEN with repo scope in environment.

set -euo pipefail

REPO_NAME="${1:-management-reporting-task}"
GITHUB_USER="Artem_Perminov"
ROOT="$(cd "$(dirname "$0")/.." && pwd)"

if [[ -z "${GITHUB_TOKEN:-}" ]]; then
  echo "ERROR: Set GITHUB_TOKEN (Personal Access Token with repo scope)."
  echo "  export GITHUB_TOKEN=ghp_..."
  exit 1
fi

cd "$ROOT"

echo "Authenticating gh..."
echo "$GITHUB_TOKEN" | gh auth login --with-token

echo "Creating public repository ${GITHUB_USER}/${REPO_NAME}..."
gh repo create "${GITHUB_USER}/${REPO_NAME}" \
  --public \
  --description "Management reporting test task: July 2026 close, Excel P&L, SQL, API automation spec" \
  --source . \
  --remote origin \
  --push 2>/dev/null || {
  echo "Repo may already exist; adding remote and pushing..."
  git remote remove origin 2>/dev/null || true
  git remote add origin "https://${GITHUB_TOKEN}@github.com/${GITHUB_USER}/${REPO_NAME}.git"
  git push -u origin main
}

echo "Done: https://github.com/${GITHUB_USER}/${REPO_NAME}"
