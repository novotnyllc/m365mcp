import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import test from "node:test";
import b from "binaryen";
import { meterQuickJS } from "./meter-quickjs.mjs";
import { verifyQuickJS } from "./verify-quickjs.mjs";

test("inspect the emitted interpreter independently of its digest", async () => {
  const original = await readFile(new URL(import.meta.resolve("@jitl/quickjs-wasmfile-release-sync/wasm")));
  const bytes = await meterQuickJS(original);
  // Each fixture remains valid WebAssembly. Bypass the production hash gate
  // to make sure the structural checks themselves reject it.
  function reject(edit, reason) {
    const m = b.readBinary(bytes);
    try {
      const first = b.Function.getBody(m.getFunction("0"));
      edit(m, first);
      const changed = m.emitBinary();
      assert(WebAssembly.validate(changed));
      assert.throws(() => verifyQuickJS(changed), reason);
    } finally {
      m.dispose();
    }
  }
  reject((m, first) => b.Block.removeChildAt(first, 0), /Missing prepayment/);
  reject((m, first) => b.Block.insertChildAt(first, 1, m.loop("repeat", m.br("repeat"))), /Missing entry block/);
  reject((m, first) => b.Block.insertChildAt(first, 1, m.block("exit", [m.br("exit")])), /Missing prepayment/);
  reject((m, first) => {
    const call = b.Drop.getValue(b.Block.getChildAt(first, 0));
    b.Call.setOperandAt(call, 0, m.i32.const(1));
  }, /Incorrect debit|Insufficient prepayment/);
  for (const op of ["copy", "fill"]) {
    reject((m, first) => b.Block.insertChildAt(first, 1,
      m.memory[op](m.i32.const(0), m.i32.const(0), m.i32.const(64))), /Missing debit/);
  }
  reject((m, first) => b.Block.insertChildAt(first, 1,
    m.global.set("global$1", m.i64.const(24000000n))), /Fuel access outside debit/);
  reject(m => b.Function.setBody(m.getFunction("1321"), m.local.get(0, b.i32)), /Invalid fuel debit/);
  reject((m, first) => b.Block.insertChildAt(first, 1,
    m.drop(m.memory.grow(m.i32.const(1)))), /Memory growth forbidden/);
  // One-byte module name "a", one-byte field "m", function kind 0.
  const renamed = Buffer.from(bytes);
  const index = renamed.indexOf(Buffer.from([1, 97, 1, 109, 0]));
  assert(index > 0);
  renamed[index + 3] = 120;
  assert(WebAssembly.validate(renamed));
  assert.throws(() => verifyQuickJS(renamed), /Unexpected QuickJS import/);
});
