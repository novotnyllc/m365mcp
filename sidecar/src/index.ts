import { installServices } from "./services.ts";
import { parseConfig } from "./config.ts";
import { Entra } from "./entra/oauth-client.ts";
import { resolveTenants } from "./entra/tenant-resolver.ts";
import { createApp, initialize } from "./http/server.ts";
import { cosmosStore } from "./store/cosmos-store.ts";

async function main() {
  const c = parseConfig(process.env);
  const ready = resolveTenants(c).then(async (allowed) => {
    const entra = await Entra.connect(c, allowed);
    const runtime = await initialize(c, cosmosStore(c), allowed, entra);
    installServices(runtime, process.env);
    return runtime;
  });
  const server = createApp(c, ready);
  function close() {
    server.close();
    setTimeout(() => server.closeAllConnections(), 10000).unref();
  }
  process.once("SIGINT", close);
  process.once("SIGTERM", close);
  server.once("error", () => {
    process.exitCode = 1;
    close();
  });
  server.listen(8080, "0.0.0.0");
  try {
    await ready;
  } catch (error) {
    close();
    throw error;
  }
}
main().catch(() => {
  console.error(JSON.stringify({ event: "startup_failed" }));
  process.exitCode = 1;
});
