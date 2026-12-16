#!/usr/bin/env bash
set -euo pipefail

# Exercise the real entrypoint and its production dependencies without credentials.
# Only the sidecar's deliberate rejection of missing configuration counts as success.
status=0
output=$(timeout --kill-after=5s 30s docker run --rm --pull never --platform linux/amd64 \
  --network none --read-only --cap-drop ALL --security-opt no-new-privileges \
  --pids-limit 128 --memory 512m --cpus 1 --log-driver none "$1" 2>&1 | head -c 1024) || status=$?
if [[ "$status" != 1 || "$output" != '{"event":"startup_failed"}' ]]; then
  echo "Sidecar did not reject missing configuration as expected (exit $status)." >&2
  exit 1
fi
