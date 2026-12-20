// Some RPC values and stubs have explicit disposers. Attempt every release,
// even when the previous one threw. Plain local values have no disposer.
export function disposeRPC(...values: unknown[]) {
  let failed = false;
  for (const value of values) {
    try {
      if (value && (typeof value === "object" || typeof value === "function") && Symbol.dispose in value) {
        const release = value[Symbol.dispose];
        if (typeof release === "function") release.call(value);
      }
    } catch {
      failed = true;
    }
  }
  if (failed) throw Error();
}
