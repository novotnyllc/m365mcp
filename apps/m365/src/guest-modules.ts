import main from "../dist/guest.mjs";
import quickjs from "../dist/quickjs.wasm";

export function guestModules(): WorkerLoaderWorkerCode["modules"] {
  return { "main.js": main, "quickjs.wasm": quickjs };
}
