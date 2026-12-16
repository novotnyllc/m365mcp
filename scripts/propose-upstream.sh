#!/usr/bin/env bash
set -euo pipefail

[[ "$DIGEST" =~ ^[a-f0-9]{64}$ ]]
branch="codex/upstream-$DIGEST"
case "$SCOPES" in
  matched) scope_note='Together, the two permission reports match the reviewed scope union.' ;;
  drift) scope_note='Scope drift detected. CI will block this change until the scope diff is explicitly reviewed and reconciled.' ;;
  *) exit 1 ;;
esac

case "$CATALOG" in
  matched) catalog_note='The tool catalog matches the reviewed policy.' ;;
  drift) catalog_note='Tool catalog drift detected. CI will block this change until the differences are reviewed and reconciled in infra/m365-permissions.json.' ;;
  *) exit 1 ;;
esac

existing=$(gh pr list --state open --base main --head "$branch" --json number --jq 'length')
if [[ "$existing" != 0 ]]; then exit 0; fi

ref="refs/heads/$branch"
remote=$(git ls-remote --refs origin "$ref")
git diff --quiet HEAD -- infra/main.bicep
render() {
  git show HEAD:infra/main.bicep | sed -E "s/^param upstreamDigest string = '[a-f0-9]{64}'$/param upstreamDigest string = '$DIGEST'/"
}
expected=$(render | git hash-object --stdin)
if [[ "$expected" == "$(git rev-parse HEAD:infra/main.bicep)" ]]; then
  echo "Missing upstream pin or digest already current." >&2
  exit 1
fi
if [[ -n "$remote" ]]; then
  # The push can succeed even when PR creation fails. Reuse only a single
  # commit based on main with exactly the intended patch across the whole tree.
  git fetch --no-tags origin "$ref"
  tip=$(git rev-parse FETCH_HEAD)
  changed=$(git diff --no-renames --name-only "$tip^" "$tip")
  entry=$(git ls-tree "$tip" -- infra/main.bicep | cut -f1)
  if [[ "$changed" != 'infra/main.bicep' || "$entry" != "100644 blob $expected" ]] ||
      git rev-parse --verify -q "$tip^2" >/dev/null || ! git merge-base --is-ancestor "$tip^" HEAD ||
      ! git diff --quiet "$tip^" HEAD -- infra/main.bicep; then
    echo "Conflicting upstream branch. Inspect it before retrying." >&2
    exit 1
  fi
else
  git switch -c "$branch"
  render > infra/main.bicep
  git -c user.name='github-actions[bot]' -c user.email='41898282+github-actions[bot]@users.noreply.github.com' \
    commit -m "chore(deps): update upstream container digest" -- infra/main.bicep
  git push origin "HEAD:$ref"
fi
run="$GITHUB_SERVER_URL/$GITHUB_REPOSITORY/actions/runs/$GITHUB_RUN_ID"
gh pr create --base main --head "$branch" --title "chore(deps): update upstream container digest" \
  --body "$scope_note

$catalog_note

Review [the checks]($run) and the pinned image before merging. This proposal changes only the image digest. Regenerate and review infra/m365-effects.json for the candidate digest, even if scopes are unchanged."
