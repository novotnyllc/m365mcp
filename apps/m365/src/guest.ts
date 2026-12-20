import { WorkerEntrypoint } from "cloudflare:workers";
import variant from "@jitl/quickjs-wasmfile-release-sync";
import { newQuickJSWASMModuleFromVariant, newVariant } from "quickjs-emscripten-core";
import quickjs from "./quickjs.wasm";
import { disposeRPC } from "./program-rpc.ts";

// Runs inside QuickJS. Only the interpreter compiles source, as the body of a
// strict async function with no access to this closure. No native host objects
// or callbacks enter the interpreter. The host polls for primitive strings.
const bootstrap = String.raw`source => {
  const { parse, stringify } = JSON;
  const { getPrototypeOf, prototype } = Object;
  const { isArray } = Array;
  const { isFinite } = Number;
  const PromiseClass = Promise;
  const compile = (async () => {}).constructor;
  for (const fn of [function(){}, async function(){}, function*(){}, async function*(){}]) {
    Object.defineProperty(getPrototypeOf(fn), "constructor", { value: undefined, configurable: false, writable: false });
  }
  for (const name of ["eval", "Function", "AsyncFunction", "GeneratorFunction", "AsyncGeneratorFunction"]) {
    if (!delete globalThis[name] || name in globalThis) throw 0;
  }
  const execute = compile("read", '"use strict";\n' + source);

  function encode(value, limit) {
    const text = stringify(value, function (key, item) {
      const type = typeof item;
      if (this[key] !== item || type === "number" && !isFinite(item) ||
          item !== null && type === "object" && !isArray(item) &&
          getPrototypeOf(item) !== prototype && getPrototypeOf(item) !== null ||
          type !== "number" && type !== "boolean" && type !== "string" && type !== "object") throw 0;
      return item;
    });
    if (text.length > limit) throw 0;
    return text;
  }
  const queue = Object.create(null);
  let count = 0, sent = 0, done = 0, failed = false, output;
  function read(op, args, cursor) {
    if (count >= 8 || count - done >= 2) {
      failed = true;
      throw 0;
    }
    const id = count++;
    const input = { op, args, ...(cursor === undefined ? {} : { cursor }) };
    return new PromiseClass(resolve => {
      queue[id] = { text: encode(input, 4096), resolve };
    });
  }
  (async () => {
    try { output = encode(await execute(read), 12288); }
    catch { failed = true; }
  })();
  return page => {
    if (failed) throw 0;
    if (page !== undefined) {
      queue[done++].resolve(parse(page));
      return "";
    }
    if (output !== undefined) {
      if (done !== count) throw 0;
      return output;
    }
    return sent < count ? "?" + queue[sent++].text : "";
  };
}`;

// Burn the isolate before the first await, even if initialization or compilation fails.
let spent = false;
export default class extends WorkerEntrypoint {
  async run(read: (value: string) => Promise<string>, source: string): Promise<string> {
    let fuel: WebAssembly.Global | undefined;
    const calls: Promise<string>[] = [];
    try {
      if (spent) return "";
      spent = true;
      const memory = new WebAssembly.Memory({ initial: 256, maximum: 256 });
      const sync = "default" in variant ? variant.default : variant;
      const engine = await newQuickJSWASMModuleFromVariant(newVariant(sync, {
        wasmMemory: memory,
        emscriptenModule: {
          instantiateWasm(imports, ready) {
            // The pinned binary imports memory and fixed-size date helpers. Disable
            // timers, file descriptors, heap growth, environment and host callbacks.
            const a = imports.a;
            if (!a || a.a !== memory) throw Error();
            let dates = 1024;
            const date = (fn: unknown) => (...args: unknown[]) => {
              if (--dates < 0 || typeof fn !== "function") throw Error();
              return fn(...args);
            };
            const deny = () => { throw Error(); };
            const instance = new WebAssembly.Instance(quickjs, { a: {
              ...Object.fromEntries(Object.keys(a).map(name => [name, deny])),
              a: memory, m: date(a.m), n: date(a.n), p: date(a.p),
              e: () => 0, f: (count: number, size: number) => {
                const words = new Uint32Array(memory.buffer);
                words[count >>> 2] = words[size >>> 2] = 0;
                return 0;
              },
            } });
            const meter = instance.exports.fuel;
            if (!(meter instanceof WebAssembly.Global) || meter.value <= 0n || meter.value > 24000000n) throw Error();
            fuel = meter;
            ready(instance);
            return instance.exports;
          },
        },
      }));
      const runtime = engine.newRuntime({ memoryLimitBytes: 4 * 1024 * 1024, maxStackSizeBytes: 128 * 1024 });
      const vm = runtime.newContext();
      const start = vm.evalCode(bootstrap, "bootstrap.js", { type: "global" });
      if (start.error) throw Error();
      const code = vm.newString(source);
      const step = vm.callFunction(start.value, vm.undefined, code);
      if (step.error) throw Error();
      code.dispose();
      start.dispose();

      const pending: Promise<string | undefined>[] = [];
      for (let turns = 0; turns < 256; turns++) {
        if (runtime.hasPendingJob()) {
          const job = runtime.executePendingJobs(1);
          if (job.error) throw Error();
          job.dispose();
          continue;
        }
        const state = vm.callFunction(step.value, vm.undefined);
        if (state.error || vm.typeof(state.value) !== "string") throw Error();
        const text = vm.getString(state.value);
        state.dispose();
        if (text.startsWith("?")) {
          if (pending.length >= 2 || text.length > 4097) throw Error();
          const call = read(text.slice(1));
          calls.push(call);
          pending.push(call.catch(() => undefined));
        } else if (text.startsWith("{") && pending.length === 0) {
          step.dispose();
          vm.dispose();
          runtime.dispose();
          return text;
        } else {
          const page = await pending.shift();
          if (!page) throw Error();
          const value = vm.newString(page);
          const resume = vm.callFunction(step.value, vm.undefined, value);
          if (resume.error) throw Error();
          resume.dispose();
          value.dispose();
        }
      }
      return "";
    } catch {
      // A trapped module is terminal. Discard the entire instance without
      // re-entering WASM for cleanup. Only the injected debit can set this bit.
      return fuel && fuel.value < 0n ? "fuel" : "";
    } finally {
      disposeRPC(...calls, read);
    }
  }
}
