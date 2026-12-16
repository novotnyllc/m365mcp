#!/usr/bin/env bash
set -euo pipefail
image=$2
isolated=(--rm --pull never --platform linux/amd64 --network none --read-only --cap-drop ALL
  --security-opt no-new-privileges --pids-limit 128 --memory 512m --cpus 1 --log-driver none)
user=$(docker image inspect --format '{{.Config.User}}' "$image")
case "$1" in
  controller)
    [[ "$user" == node ]]
    status=0
    output=$(timeout 30s docker run "${isolated[@]}" "$image" 2>&1 | head -c 512) || status=$?
    [[ "$status" == 1 && "$output" == "Analysis controller unavailable" ]]
    ;;
  runner)
    [[ "$user" == 65532:65532 ]]
    [[ "$(docker image inspect --format '{{json .Config.Entrypoint}}' "$image")" == '["/runner/idle"]' ]]
    node -e '
      const body=Buffer.from(JSON.stringify({program:"function analyze(inputs) {return {rows: []}}",inputs:{input1:[]}}));
      const header=Buffer.alloc(4);
      header.writeUInt32BE(body.length);
      process.stdout.write(Buffer.concat([header,body]));
    ' | timeout 15s docker run "${isolated[@]}" -i --entrypoint /runner/supervisor "$image" |
      node -e '
        const data=require("node:fs").readFileSync(0);
        const assert=require("node:assert/strict");
        assert.equal(data.readUInt32BE(),data.length-4);
        assert.deepEqual(JSON.parse(data.subarray(4)),{rows:[]});
      '
    ;;
  *) exit 1 ;;
esac
