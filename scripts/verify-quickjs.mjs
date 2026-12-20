import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import { readFileSync } from "node:fs";
import b from "binaryen";

// The workerd import object in release-sync 0.32.0 maps m to localtime, n to
// timezone setup and p to Date.now. The guest substitutes empty environment
// handlers for e/f and denies all other functions, including k (heap growth).
const glue = new URL("./emscripten-module.cloudflare.cjs",
  import.meta.resolve("@jitl/quickjs-wasmfile-release-sync/wasm"));
// Parameter and result types on either side of the colon use Emscripten's
// signature letters. Pin the field names as well as the function signatures.
const imports = Object.entries({
  b: "iiii:", c: "iiii:i", d: "i:i", e: "ii:i", f: "ii:i", g: "iiii:i", h: "iii:i",
  i: "i:i", j: "id:i", k: "i:i", l: ":", m: "ji:", n: "iiii:", o: "ijii:i", p: ":d",
  q: ":", r: "i:", s: "iiiii:i", t: "ii:",
});
const abi = type => b.expandType(type).map(t => {
  if (t === b.i32) return "i";
  if (t === b.i64) return "j";
  if (t === b.f64) return "d";
  throw Error("Unexpected import type");
}).join("");

// Check the emitted helper independently of the pass that constructed it.
const debit = `(block (result i32)
  (global.set $global$1 (i64.sub (global.get $global$1) (i64.extend_i32_u (local.get $0))))
  (if (i64.lt_s (global.get $global$1) (i64.const 0)) (then (unreachable)))
  (local.get $0))`;
const compact = text => text.replace(/\s+/g, " ").replace(/ \)/g, ")").trim();

export function verifyQuickJS(bytes) {
  // Compile for validation and an independent inventory. Never instantiate or run the module.
  const inventory = WebAssembly.Module.imports(new WebAssembly.Module(bytes));
  assert.deepEqual(inventory.map(i => [i.module, i.name, i.kind]),
    [["a", "a", "memory"], ...imports.map(([name]) => ["a", name, "function"])],
    "Unexpected QuickJS import");
  const m = b.readBinary(bytes);
  try {
    assert.equal(createHash("sha256").update(readFileSync(glue)).digest("hex"),
      "7db748e70ba231dafdf8c5173231b27cc3bd50dacba04f1b167e4e8021e1aafe", "Unreviewed workerd glue");
    // The binary declares a 32768-page ceiling. The guest supplies an unshared
    // 256-page maximum, denies k, and the walk below rejects memory.grow.
    assert.deepEqual(m.getMemoryInfo(), { module: "a", base: "a", initial: 256, max: 32768, shared: false, is64: false });
    assert.equal(m.getNumFunctions(), imports.length + 1321 + 1);
    for (const [i, [name, signature]] of imports.entries()) {
      const f = b.getFunctionInfo(m.getFunctionByIndex(i));
      assert.deepEqual([f.module, f.base, abi(f.params) + ":" + abi(f.results)],
        ["a", name, signature], "Unexpected QuickJS import");
    }
    assert.equal(m.getNumGlobals(), 2);
    const fuel = b.getGlobalInfo(m.getGlobalByIndex(1));
    assert.deepEqual([fuel.name, fuel.mutable, fuel.type, b.getExpressionInfo(fuel.init).value],
      ["global$1", true, b.i64, 24000000n]);
    assert.deepEqual(b.getExportInfo(m.getExport("fuel")), { name: "fuel", value: fuel.name, kind: b.ExternalGlobal });
    const charge = b.getFunctionInfo(m.getFunctionByIndex(m.getNumFunctions() - 1));
    assert.deepEqual([charge.params, charge.results], [b.i32, b.i32]);
    assert.equal(compact(b.Expression.toText(charge.body)), compact(debit), "Invalid fuel debit");
    checkBodies(m, charge.name, fuel.name);
  } finally {
    m.dispose();
  }
}

function checkBodies(m, charge, fuel) {
  const counts = { entries: 0, loops: 0, continuations: 0, copy: 0, fill: 0 };
  function argument(ref) {
    assert(ref && b.Expression.getId(ref) === b.CallId && b.Call.getTarget(ref) === charge, "Missing debit");
    return b.Call.getOperandAt(ref, 0);
  }
  function prepayment(ref) {
    assert(ref && b.Expression.getId(ref) === b.DropId, "Missing prepayment");
    const amount = b.getExpressionInfo(argument(b.Drop.getValue(ref)));
    assert(amount.id === b.ConstId && amount.value > 0, "Invalid prepayment");
    return amount.value;
  }

  // Walk forward. At a block exit the following instructions must carry
  // their own prepayment. Return only the work billed to the enclosing region.
  // Binaryen can flatten nested blocks. Carry surplus only forward in the
  // same sequence, never across an entry or back edge.
  function block(children, entry) {
    let paid = entry ? prepayment(children[0]) : 0;
    let cost = entry ? 1 : 0;
    let inherited;
    for (let i = entry ? 1 : 0; i < children.length; i++) {
      const child = children[i];
      cost += visit(child);
      if (b.Expression.getId(child) === b.BlockId && i + 1 < children.length) {
        if (paid) assert(paid >= cost, "Insufficient prepayment");
        else inherited = cost;
        counts.continuations++;
        paid = prepayment(children[++i]) + (paid ? paid - cost : 0);
        cost = 0;
      }
    }
    if (paid) assert.equal(paid, cost, "Incorrect debit");
    return inherited ?? cost;
  }
  function entry(ref) {
    // Two empty functions contain only the debit itself.
    if (ref && b.Expression.getId(ref) === b.DropId) return assert.equal(prepayment(ref), 1);
    assert(ref && b.Expression.getId(ref) === b.BlockId, "Missing entry block");
    block(b.getExpressionInfo(ref).children, true);
  }
  function visit(ref) {
    if (!ref) return 0;
    const id = b.Expression.getId(ref);
    assert.notEqual(id, b.MemoryGrowId, "Memory growth forbidden");
    if ([b.ConstId, b.LocalGetId, b.MemorySizeId, b.NopId, b.UnreachableId].includes(id)) return 1;
    const e = b.getExpressionInfo(ref);
    if (id === b.BlockId) return block(e.children, false);
    if (id === b.LoopId) {
      counts.loops++;
      entry(e.body);
      return 1;
    }
    if (id === b.GlobalGetId || id === b.GlobalSetId) assert.notEqual(e.name, fuel, "Fuel access outside debit");
    if (id === b.MemoryCopyId || id === b.MemoryFillId) {
      counts[id === b.MemoryCopyId ? "copy" : "fill"]++;
      return 1 + visit(e.dest) + visit(e.source ?? e.value) + visit(argument(e.size));
    }
    if (id === b.CallId || id === b.CallIndirectId) {
      assert.notEqual(e.target, charge, "Unexpected debit");
      return e.operands.reduce((n, arg) => n + visit(arg), 1 + (id === b.CallIndirectId ? visit(e.target) : 0));
    }
    assert([b.GlobalGetId, b.GlobalSetId, b.LocalSetId, b.UnaryId, b.BinaryId, b.IfId, b.SelectId, b.DropId,
      b.LoadId, b.StoreId, b.BreakId, b.SwitchId, b.ReturnId].includes(id), "Unexpected instruction");
    return 1 + visit(e.condition) + visit(e.ifTrue) + visit(e.ifFalse) + visit(e.ptr) +
      visit(e.value) + visit(e.left) + visit(e.right);
  }
  for (let i = imports.length; i < m.getNumFunctions() - 1; i++) {
    entry(b.Function.getBody(m.getFunctionByIndex(i)));
    counts.entries++;
  }
  assert.deepEqual(counts, { entries: 1321, loops: 1079, continuations: 4513, copy: 60, fill: 38 });
}
