import assert from "node:assert/strict";
import { createHash } from "node:crypto";
import b from "binaryen";
import { verifyQuickJS } from "./verify-quickjs.mjs";

const hash = bytes => createHash("sha256").update(bytes).digest("hex");

// This pass accepts only the audited release-sync binary, never user modules.
export async function meterQuickJS(bytes) {
  assert.equal(hash(bytes), "105c3bed22d457e43e3d1c3c1c6959fda62a8fe06f0fc8a985303c3a2be72232");
  const m = b.readBinary(bytes);
  const { i32, i64 } = m;
  const { MutableGlobals, BulkMemory, BulkMemoryOpt, SignExt, NontrappingFPToInt } = b.Features;
  m.setFeatures(MutableGlobals | BulkMemory | BulkMemoryOpt | SignExt | NontrappingFPToInt);
  const charge = amount => m.call("charge", [amount], b.i32);
  let functions = 0, loops = 0, bulk = 0;

  // Each function invocation and loop iteration prepays its entire straight-line
  // work. Prepay nested blocks separately so a switch needn't pay for every arm.
  function metered(body) {
    const cost = visit(body);
    return m.block(null, [m.drop(charge(i32.const(cost + 1))), body], b.Expression.getType(body));
  }
  function visit(ref) {
    if (!ref) return 0;
    const id = b.Expression.getId(ref);
    if (id === b.NopId || id === b.UnreachableId || id === b.MemorySizeId) return 1;
    const e = b.getExpressionInfo(ref);
    switch (e.id) {
      case b.BlockId: {
        let cost = 0;
        for (let i = e.children.length - 1; i >= 0; i--) {
          const child = e.children[i];
          if (cost && b.Expression.getId(child) === b.BlockId) {
            // Prepay the continuation only when control actually reaches this label.
            b.Block.insertChildAt(ref, i + 1, m.drop(charge(i32.const(cost))));
            cost = 0;
          }
          cost += visit(child);
        }
        return cost;
      }
      case b.LoopId:
        loops++;
        b.Loop.setBody(ref, metered(e.body));
        return 1;
      case b.MemoryCopyId: case b.MemoryFillId:
        // Pass the actual unsigned byte length through charge() before the bulk operation.
        bulk++;
        (e.id === b.MemoryCopyId ? b.MemoryCopy : b.MemoryFill).setSize(ref, charge(e.size));
        return 1 + visit(e.dest) + visit(e.source ?? e.value) + visit(e.size);
      case b.IfId: case b.SelectId: return 1 + visit(e.condition) + visit(e.ifTrue) + visit(e.ifFalse);
      case b.SwitchId: case b.BreakId: return 1 + visit(e.condition) + visit(e.value);
      case b.CallId: case b.CallIndirectId:
        return e.operands.reduce((n, child) => n + visit(child), 1 + (e.id === b.CallIndirectId ? visit(e.target) : 0));
      case b.LoadId: case b.StoreId: return 1 + visit(e.ptr) + visit(e.value);
      case b.BinaryId: return 1 + visit(e.left) + visit(e.right);
      case b.UnaryId: case b.DropId: case b.ReturnId: case b.LocalSetId: case b.GlobalSetId: return 1 + visit(e.value);
      case b.ConstId: case b.LocalGetId: case b.GlobalGetId: return 1;
      default: throw Error("Unexpected QuickJS instruction " + e.id);
    }
  }
  try {
    for (let i = 0; i < m.getNumFunctions(); i++) {
      const fn = m.getFunctionByIndex(i);
      const body = b.Function.getBody(fn);
      if (!body) continue;
      functions++;
      b.Function.setBody(fn, metered(body));
    }
    assert.deepEqual([functions, loops, bulk], [1321, 1079, 98]);
    m.addGlobal("fuel", b.i64, true, i64.const(24000000n));
    m.addGlobalExport("fuel", "fuel");
    const amount = () => m.local.get(0, b.i32);
    const fuel = () => m.global.get("fuel", b.i64);
    m.addFunction("charge", b.i32, b.i32, [], m.block(null, [
      m.global.set("fuel", i64.sub(fuel(), i64.extend_u(amount()))),
      m.if(i64.lt_s(fuel(), i64.const(0n)), m.unreachable()),
      amount(),
    ], b.i32));
    assert(m.validate());
    const result = m.emitBinary();
    assert.equal(hash(result), "c0334a6e0ec027a03b78c63688ea17630266b60d38b369dbf3d6307a41005dcb");
    verifyQuickJS(result);
    return result;
  } finally {
    m.dispose();
  }
}
