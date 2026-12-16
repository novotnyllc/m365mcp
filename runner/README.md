# Disposable analysis runner

The broker never executes source. The controller starts `/runner/supervisor` once, as UID 65532, with no arguments, terminal or detached process. The boot process `/runner/idle` only parks. It does not accept requests.

The wire format is one unsigned four-byte big-endian byte count, one UTF-8 JSON object and EOF on each stream. Stdin carries `{program, inputs}` with at most 384 KiB of JSON. Stdout on success carries `{rows}` with at most 8 KiB of JSON. A nonzero exit, a missing status, any stderr, an extra byte or an incomplete frame invalidates the entire result. Never log the streams or retry a lost session.

- Use a synchronous `function analyze(inputs) { return {rows: []} }` of at most 16 KiB. The interpreter parses the approved projections separately as JSON. No module loader, timers, host callbacks, filesystem or network APIs are registered. The interpreter never services asynchronous jobs.
- `inputs` is at most 256 KiB. Each consecutive alias from `input1` through `input4` contains zero to 100 records of one type, either `{day, isRead}` or `{day, isCancelled}`, with UTC calendar dates and booleans.
- Return up to 31 plain rows with distinct real `YYYY-MM-DD` dates and integer `unread` and `meetings` counts from zero to 400. Only these three fields are accepted. The broker must independently validate the result against the requested dates and projection bounds and calculate coverage. The runner never receives the grant, dates of the requested window or continuation handles.
- The worker has a 64 MiB QuickJS heap, a 512 KiB interpreter stack limit and a one-second CPU limit. Linux also caps address space at 128 MiB per process. The supervisor enforces a five-second wall deadline including stdin, kills a stalled worker or one whose output pipe breaks, and validates the aggregate after a clean exit. A transport loss may be invisible to the guest. The controller must delete the sandbox and reconcile uncertain deletion independently.

## Offline checks and image build

From the repository root, fetch the locked crates once. Run the tests on Linux or macOS with Rust 1.100 and a C compiler. The image build uses the pinned Alpine toolchain, runs the tests without network access and requires static executables.

```sh
cargo fetch --locked --manifest-path runner/Cargo.toml
cargo test --release --frozen --manifest-path runner/Cargo.toml
docker build --platform linux/amd64 -t m365-runner:ci runner
```

For a local synthetic smoke check, send one frame to the packaged executable. Expect exit zero and exactly the bytes for a length of 11 followed by `{"rows":[]}`.

```sh
node -e 'const b=Buffer.from(JSON.stringify({program:"function analyze(){return {rows:[]}}",inputs:{input1:[]}}));const h=Buffer.alloc(4);h.writeUInt32BE(b.length);process.stdout.write(Buffer.concat([h,b]))' |
  docker run --rm -i --pull=never --network none --read-only --cap-drop ALL --entrypoint /runner/supervisor m365-runner:ci |
  od -An -tx1
```

## Registering a release

An authorized release must attest the reviewed Linux image digest. [Azure builds a private disk image from a remote OCI image](https://sandboxes.azure.com/docs/sandboxes/disk-images) in the dedicated sandbox group. Use the attested digest reference as the registry source and wait for Ready. Keep the returned disk ID, group, source digest and associated provenance together. Require the controller to verify the mapping before launch. Use only the approved disk ID in the sandbox create request.

Check that boot uses `/runner/idle` with no arguments and that exec can run `/runner/supervisor` unprivileged. If the service cannot import the minimal filesystem or verify the approved source, leave analysis unavailable. Do not substitute a stock disk, inject a binary at startup or snapshot a used sandbox.
