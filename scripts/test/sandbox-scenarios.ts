// Replay these events against the controller's fake clock and offline SDK transport.
// No create retry is allowed, even after the request deadline.
export const lostCreate = [
  { atMs: 0, event: "reserve-last-slot" },
  { atMs: 1, event: "create-no-ack" },
  { atMs: 15_000, event: "deadline" },
  { atMs: 120_000, event: "empty-inventory" },
  { atMs: 120_001, event: "reject-competing-request" },
  { atMs: 121_000, event: "late-arrival" },
  { atMs: 122_000, event: "reconcile-delete" },
  { atMs: 123_000, event: "confirm-absent" },
] as const;

export const transportContract = {
  create: { size: "XS", inspection: "Full", defaultAction: "Deny", exceptions: [] },
  exec: { allocateTerminal: false, runDetached: false },
  delete: { suspend: false, snapshot: false },
} as const;
