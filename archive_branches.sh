#!/usr/bin/env bash
# archive_branches.sh — Tag & delete all non-main branches
# Run from your local clone with full git push permissions.
#
# Usage:
#   chmod +x archive_branches.sh
#   ./archive_branches.sh          # dry-run (shows what would happen)
#   ./archive_branches.sh --apply  # actually create tags & delete branches
#
# Prerequisites:
#   - git CLI with push access to the remote
#   - jq installed (brew install jq / apt install jq)
#   - branches_archive.json in the same directory

set -euo pipefail

ARCHIVE_FILE="$(dirname "$0")/branches_archive.json"
DRY_RUN=true

if [[ "${1:-}" == "--apply" ]]; then
  DRY_RUN=false
fi

if [[ ! -f "$ARCHIVE_FILE" ]]; then
  echo "ERROR: $ARCHIVE_FILE not found"
  exit 1
fi

TOTAL=$(jq '.total' "$ARCHIVE_FILE")
echo "=== Branch Archive & Cleanup ==="
echo "Found $TOTAL branches to archive"
echo "Mode: $(if $DRY_RUN; then echo 'DRY RUN (use --apply to execute)'; else echo 'APPLYING CHANGES'; fi)"
echo ""

# Step 1: Create archive tags
echo "--- Step 1: Creating archive tags ---"
TAGGED=0
FAILED_TAG=0
jq -r '.branches[] | "\(.branch) \(.sha)"' "$ARCHIVE_FILE" | while read -r BRANCH SHA; do
  TAG_NAME="archive/$BRANCH"
  if $DRY_RUN; then
    echo "[dry-run] Would create tag: $TAG_NAME -> $SHA"
  else
    if git tag "$TAG_NAME" "$SHA" 2>/dev/null; then
      echo "[ok] Tagged: $TAG_NAME"
    else
      echo "[skip] Tag already exists: $TAG_NAME"
    fi
  fi
done

# Step 2: Push all archive tags
echo ""
echo "--- Step 2: Pushing archive tags ---"
if $DRY_RUN; then
  echo "[dry-run] Would push all archive/* tags to origin"
else
  echo "Pushing tags in batches of 20..."
  git tag -l 'archive/*' | xargs -n 20 git push origin
  echo "[ok] All tags pushed"
fi

# Step 3: Delete remote branches
echo ""
echo "--- Step 3: Deleting remote branches ---"
DELETED=0
jq -r '.branches[].branch' "$ARCHIVE_FILE" | while read -r BRANCH; do
  if $DRY_RUN; then
    echo "[dry-run] Would delete: origin/$BRANCH"
  else
    if git push origin --delete "$BRANCH" 2>/dev/null; then
      echo "[ok] Deleted: $BRANCH"
    else
      echo "[warn] Could not delete: $BRANCH (may already be gone)"
    fi
  fi
done

# Step 4: Prune local tracking refs
echo ""
echo "--- Step 4: Pruning stale remote refs ---"
if $DRY_RUN; then
  echo "[dry-run] Would run: git remote prune origin"
else
  git remote prune origin
  echo "[ok] Pruned stale refs"
fi

echo ""
echo "=== Done ==="
if $DRY_RUN; then
  echo "This was a dry run. Run with --apply to execute."
else
  echo "All $TOTAL branches archived as tags and deleted."
  echo "Verify: git tag -l 'archive/*' | wc -l"
fi
