// East US 2 planning assumptions. No free grant. Reserve cleanup separately
// so ordinary requests cannot spend it and a paused deployment can still clean up.
export const timeout = 15_000;
export const allowance = 120;
export const deleteTimeout = 10_000;
export const accountingTimeout = 3_000;
const rate = 0.25 * 0.000024 + 0.5 * 0.000003;
const cooldown = 30;
const cleanup = 31 * 48 * (105 + 105 + cooldown) * rate;
const controller = (timeout + deleteTimeout + 2 * accountingTimeout) / 1000 + cooldown;
const broker = 3 * (timeout / 1000 + 300);
const attempt = (allowance + controller + broker) * rate;
const extras = 0.25;
// Headroom excludes existing work and is capped at the feature target.
// A paused deployment still pays for reconciliation and storage.
export function launchLimit(headroomCents: number) {
  if (!Number.isInteger(headroomCents) || headroomCents > 500) throw Error();
  const remaining = headroomCents / 100 - cleanup - extras;
  if (remaining < 0) throw Error();
  return Math.floor(remaining / attempt);
}
export const monthlyCap = launchLimit(500);
export const cost = {
  estimate:
    "One XS launch for all reads, $" +
    (2 * rate).toFixed(6) +
    " for 2 active seconds at $" +
    rate.toFixed(7) +
    "/s, plus hosts.",
  reservation:
    "One attempt reserves " +
    allowance +
    " XS guest seconds including cleanup. " +
    "Planning allowance with hosts $" +
    attempt.toFixed(6) +
    ". Monthly limits can be lower than " +
    monthlyCap +
    " attempts. Actual billing varies.",
};
