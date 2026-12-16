import { createServer } from "node:http";
import { maxRequest } from "../../sidecar/src/analysis-wire.ts";
import { read } from "../../sidecar/src/http/request.ts";
import type { controller } from "./controller.ts";

export function server(handler: ReturnType<typeof controller>) {
  let active = 0;
  const server = createServer(
    { headersTimeout: 5000, requestTimeout: 10000, maxHeaderSize: 8192 },
    async (req, res) => {
      res.setHeader("Cache-Control", "no-store");
      if (req.method === "GET" && req.url === "/healthz") return res.writeHead(200).end();
      const purpose = req.url?.slice(1);
      if (
        req.method !== "POST" ||
        !req.url?.startsWith("/") ||
        (purpose !== "reserve" && purpose !== "launch" && purpose !== "cancel" && purpose !== "reconcile") ||
        req.headersDistinct["x-analysis-signature"]?.length !== 1 ||
        req.headersDistinct["content-type"]?.length !== 1 ||
        !/^[0-9a-f]{64}$/.test(String(req.headers["x-analysis-signature"])) ||
        active >= (purpose === "reconcile" ? 12 : 10)
      )
        return res.writeHead(403, { connection: "close" }).end();
      active++;
      const abort = new AbortController();
      res.once("close", () => abort.abort());
      try {
        const body = await read(req, purpose === "launch" ? maxRequest : 2048, "application/json");
        const result = await handler(
          purpose,
          String(req.headers["x-analysis-signature"]),
          body,
          abort.signal,
        );
        res
          .writeHead(200, { "Content-Type": "application/json", "x-analysis-signature": result.signature })
          .end(result.body);
      } catch {
        res.writeHead(403, { connection: "close" }).end();
      } finally {
        active--;
      }
    },
  );
  server.maxConnections = 32;
  return server;
}
