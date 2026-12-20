import type { Right } from './grants.ts';

export function prerequisite(right: Right) {
  return right.mode === undefined && right.requiresEligible === undefined;
}

export function producer(right: Right) {
  return right.effect === 'read' && prerequisite(right);
}

// Start from independently reachable choices. A cycle alone never proves access.
// An eligibility gate (such as a dormant program opt-in) is not a required selection.
export function reachable<T extends Right>(rights: readonly T[], mode: 'eligible' | 'selected'): T[] {
  const available = new Set<string>();
  const reads = new Set<string>();
  const ready = (right: Right) =>
    (mode === 'selected' || !right.requiresEligible || reads.has(right.requiresEligible)) &&
    (!right.requiresRights || right.requiresRights.every(id => available.has(id))) &&
    (!right.requiresAny || right.requiresAny.every(group => group.some(id => reads.has(id))));
  let size;
  do {
    size = available.size;
    for (const right of rights) {
      if (!prerequisite(right) || available.has(right.id) || !ready(right)) continue;
      available.add(right.id);
      if (producer(right)) reads.add(right.id);
    }
  } while (size !== available.size);
  return rights.filter(ready);
}
