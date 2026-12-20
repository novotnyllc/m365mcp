import { createApplication, type Env } from "./application.ts";
import { deploymentPolicy } from "./deployed-policy.ts";
import { guestModules } from "./guest-modules.ts";
import { release } from "./release-selection.ts";

export const createReleaseApplication = (storage: DurableObjectStorage, env: Env) =>
  createApplication(storage, env, guestModules, release, deploymentPolicy(env.BROKER_POLICY));
