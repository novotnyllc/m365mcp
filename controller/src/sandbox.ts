// A definitive create rejection, or a failed readiness check before exec.
// Any other create error is indeterminate, even when inventory is empty.
export class ConfigurationError extends Error {}

// An acknowledgment or poll contradicts the expected owner. Do not use
// the reported ID for deletion. Reconcile only against a fresh inventory.
export class OwnershipError extends Error {}

export interface Sandbox {
  create(run: string, signal: AbortSignal): Promise<string>;
  run(id: string, run: string, input: Uint8Array, signal: AbortSignal, deadline: number): Promise<Uint8Array>;
  // Must verify absence, including retained state, or throw.
  remove(
    id: string,
    signal: AbortSignal,
    evidence: {
      run: string;
      acknowledged: boolean;
      record(): Promise<void>;
    },
  ): Promise<void>;
  inventory(signal: AbortSignal): Promise<{ id: string; run: string }[]>;
}
