import { WorkerEntrypoint } from "cloudflare:workers";
import type Verifier from "../verifier/index.ts";

export type Participant = { IDENTITY: OidcTokenBinding; VERIFY: Service<Verifier> };

export default class Observer extends WorkerEntrypoint<Participant, { caller: string }> {
  async witness() {
    if (this.ctx.props?.caller !== "identity-trial") return false;
    try {
      const result = await this.env.VERIFY.fixtureRead(await this.env.IDENTITY.getToken());
      return result.identified === true && result.sampleRead === false;
    } catch {
      return false;
    }
  }
}
