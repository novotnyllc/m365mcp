export type EffectGuidance = { consequence: string; reconcile: string; changed: string };

export type EffectReview = {
  title: string;
  fields: readonly { label: string; value: string }[];
  preconditions?: unknown;
  expiresAt?: number;
  // Set only after resolving the real Deleted Items folder in this mailbox.
  removal?: true;
  // Shared resource identity across grants, independent of client references and API version.
  target?: string;
};

export type EffectOutcome = {
  status: "Completed" | "Accepted" | "Rejected" | "Unknown";
  id?: string;
  referenceExpiresAt?: number;
  conflict?: boolean;
};

export type EffectPlan = {
  right: string;
  transportRevision: string;
  args: unknown;
  lock?: string;
  review(): Promise<EffectReview>;
  prepare(approved: EffectReview, bearer: string): () => Promise<EffectOutcome>;
};
