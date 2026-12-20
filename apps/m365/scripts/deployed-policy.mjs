// Offline only. Neither the input nor a parse error belongs on a terminal.
async function run() {
  const [action, ...extra] = process.argv.slice(2);
  if (extra.length || !["pack", "verify"].includes(action) || process.stdin.isTTY ||
    (action === "pack" && process.stdout.isTTY)) throw Error();
  const chunks = [];
  let size = 0;
  for await (const chunk of process.stdin) {
    size += chunk.length;
    if (size > 1024 * 1024) throw Error();
    chunks.push(chunk);
  }
  const input = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true }).decode(Buffer.concat(chunks));
  const { packPolicy, unpackPolicy } = await import("../src/deployed-policy.ts");
  if (action === "pack") return packPolicy(input);
  unpackPolicy(input);
  return "Verified.\n";
}

function fail() {
  process.exitCode = 1;
  process.stderr.write("Policy operation failed.\n");
}

process.stdout.on("error", fail);
try {
  process.stdout.write(await run());
} catch {
  fail();
}
