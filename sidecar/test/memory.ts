import type { Document, Store, Change } from "../src/store/types.ts";

export class Memory implements Store {
  rows = new Map<string, Document>();
  calls = 0;
  conflict = false;
  async read(pk: string, id: string) {
    this.calls++;
    return this.rows.get(pk + "/" + id);
  }
  async batch(pk: string, changes: Change[]) {
    this.calls++;
    if (this.conflict) {
      this.conflict = false;
      return false;
    }
    for (const change of changes) {
      const existing = this.rows.get(pk + "/" + change.id);
      if (
        change.kind === "create"
          ? existing
          : change.kind === "delete"
            ? !existing
            : !existing || existing._etag !== change.etag
      )
        return false;
    }
    for (const change of changes) {
      const key = pk + "/" + change.id;
      if (change.kind === "delete") this.rows.delete(key);
      else this.rows.set(key, { ...change.doc, _etag: crypto.randomUUID() });
    }
    return true;
  }
  async children(pk: string) {
    return [...this.rows.values()].filter((d) => d.pk === pk && d.id !== "grant").map((d) => d.id);
  }
  async list(tid: string, oid: string) {
    return [...this.rows.values()].filter(
      (d) => d.type === "grant" && d.status === "active" && d.tid === tid && d.oid === oid,
    );
  }
}
