import { expect, test } from "vitest";

// Planning fixtures. Exercise the SDK request and actual lease implementation in
// the controller suite separately, without a subscription or delegated token.
test("reproduce the XS cost scenario and reserve separate cleanup headroom", () => {
  const active = (cpu: number, memory: number) => cpu * 0.000024 + memory * 0.000003;
  const xs = active(0.25, 0.5);
  const total = 2 * xs + active(0.75, 1.5);
  expect(20_000 * xs).toBeCloseTo(0.15, 6);
  expect(20_000 * total).toBeCloseTo(0.75, 6);
  expect(1_000 * (15 + 120) * total).toBeGreaterThan(5);
  // The nominal launch cap alone cannot guarantee the target.
  expect(Math.floor(5 / (135 * total))).toBe(987);
});
