import { WorkerEntrypoint } from "cloudflare:workers";
import { errors } from "jose";
import { gatewayIdentity } from "../../backend/gateway-identity.ts";

type Pins = { ISSUER: string; READER: string; OBSERVER: string };
const incomplete = { identified: false, sampleRead: false };

export default class Verifier extends WorkerEntrypoint<Pins, { gateway: string }> {
  async fixtureRead(assertion: string) {
    const { ISSUER, READER, OBSERVER } = this.env;
    if (this.ctx.props?.gateway !== "scope-ferry" || READER === OBSERVER ||
        ![READER, OBSERVER].every(pin => typeof pin === "string" && /^worker:[\w-]{1,128}$/.test(pin))) return incomplete;
    const verify = (subject: string) => gatewayIdentity(assertion, {
      BACKEND_OIDC_ISSUER: ISSUER, BACKEND_OIDC_SUBJECT: subject,
    });
    try {
      try {
        if (await verify(READER)) return { identified: true, sampleRead: true };
      } catch (error) {
        // Count only a subject mismatch followed by positive proof of the other pinned identity.
        if (error instanceof errors.JWTClaimValidationFailed && error.claim === "sub" && await verify(OBSERVER)) {
          return { identified: true, sampleRead: false };
        }
      }
    } catch {
      // Never send verification errors or claims over RPC.
    }
    return incomplete;
  }
}
