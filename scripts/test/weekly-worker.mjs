import { DurableObject } from "cloudflare:workers";
import { rights } from "@m365mcp/graph/src/mail.ts";
import { MailReader } from "@m365mcp/graph/src/transport.ts";
import { guestModules } from "../../apps/m365/src/guest-modules.ts";
import { programs } from "../../apps/m365/src/loader.ts";
import { mcp } from "../../apps/m365/src/mcp.ts";
import { programRight } from "../../apps/m365/src/program-policy.ts";

const enabled = [...rights, programRight];
const grant = {
  identity: { tid: "synthetic", oid: "test" }, profileId: "pr_synthetic", clientId: "fixture", lineage: "one",
  generation: 1, revision: 1, rev: "r7Yp9dXqN2f5Bv3kL0mZ8AqEv0Gv3x4VNSaJ1GmWzxQ", policyVersion: "v1",
  rights: enabled, eligible: enabled.map(right => ({ ...right, status: "on" })),
  recheck() {},
  async dispatch(id, prepare) {
    if (id !== "mail.read") throw Error();
    return prepare("fixture")();
  },
};

export class Authority extends DurableObject {
  pages = new Map();
  reader = new MailReader(() => ({
    get: (_, id) => this.pages.get(id),
    put: (_, value, expires, recheck) => {
      recheck();
      // Stable fixture handles keep repeated wire token counts reproducible.
      const id = "P6yuFZy_4vMC3gtkk2B3zjSrkXU-wDrsFWSCEYSR_" + JSON.parse(value).seen;
      this.pages.set(id, value);
      return id;
    },
  }), this.ctx.storage.sql);
  runner = programs(this.ctx.storage.sql, this.env, this.reader, guestModules);
  fetch(request) {
    return mcp(request, grant, this.reader, {}, undefined, this.runner);
  }
}

export default { fetch(request, env) { return env.DO.getByName("test").fetch(request); } };
