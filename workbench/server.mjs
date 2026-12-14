import { execFile } from "node:child_process";
import { randomUUID } from "node:crypto";
import { connectionActions, connectionState, RequestError } from "./connections.mjs";
import { readFile } from "node:fs/promises";
import { createServer } from "node:http";
import { join } from "node:path";
import { fileURLToPath } from "node:url";

const root = fileURLToPath(new URL(".", import.meta.url));
const port = Number(process.argv.find(arg => arg.startsWith("--port="))?.slice(7) ?? 8765);
if (!Number.isInteger(port) || port < 1 || port > 65535) throw new Error("Invalid port.");
const host = "127.0.0.1:" + port;
const origin = "http://" + host;
const sessions = new Map();
const staticFiles = new Map([
  ["/workbench/logos/sharepoint.png", "logos/sharepoint.png"],
  ["/workbench/logos/windchill.png", "logos/windchill.png"],
  ["/workbench/logos/polarion.png", "logos/polarion.png"],
  ["/workbench/workbench.css", "workbench.css"],
  ["/workbench/vendor/jszip-classic.js", "vendor/jszip-classic.js"],
  ["/workbench/version-checker.mjs", "version-checker.mjs"],
  ["/workbench/version-xlsx.mjs", "version-xlsx.mjs"],
  ["/organizer.mjs", "organizer.mjs"],
  ["/version-checker.mjs", "version-checker.mjs"],
  ["/version-xlsx.mjs", "version-xlsx.mjs"],
  ["/document-text.mjs", "document-text.mjs"],
  ["/vendor/jszip.mjs", "vendor/jszip.mjs"],
  ["/", "../index.html"], ["/demo", "../index.html"], ["/workbench.mjs", "workbench.mjs"],
  ["/review.mjs", "review.mjs"], ["/workbench.css", "workbench.css"], ["/connection-ui.mjs", "connection-ui.mjs"],
  ["/vendor/pdf.min.mjs", "vendor/pdf.min.mjs"],
  ["/vendor/pdf.worker.min.mjs", "vendor/pdf.worker.min.mjs"],
  ["/vendor/LICENSE", "vendor/LICENSE"]
]);
const mime = new Map([
  ["png", "image/png"],
  ["js", "text/javascript; charset=utf-8"],
  ["html", "text/html; charset=utf-8"], ["mjs", "text/javascript; charset=utf-8"],
  ["css", "text/css; charset=utf-8"]
]);

function json(response, status, value) {
  response.writeHead(status, { "Content-Type": "application/json; charset=utf-8" });
  response.end(JSON.stringify(value));
}

function sessionFor(request, response) {
  const cutoff = Date.now() - 60 * 60 * 1000;
  for (const [id, session] of sessions) if (session.lastSeen < cutoff) sessions.delete(id);
  const id = request.headers.cookie?.match(/(?:^|;\s*)ra_demo=([a-f0-9-]{36})(?:;|$)/)?.[1];
  const known = sessions.get(id);
  if (known) {
    known.lastSeen = Date.now();
    return known;
  }
  const fresh = randomUUID();
  const session = { lastSeen: Date.now(), files: new Map() };
  sessions.set(fresh, session);
  response.setHeader("Set-Cookie", "ra_demo=" + fresh + "; HttpOnly; SameSite=Strict; Path=/");
  return session;
}
async function readJson(request, limit = 150000) {
  const chunks = [];
  let bytes = 0;
  for await (const chunk of request) {
    bytes += chunk.length;
    if (bytes > limit) return null;
    chunks.push(chunk);
  }
  try { return JSON.parse(Buffer.concat(chunks).toString("utf8")); }
  catch { return null; }
}

const server = createServer(async (request, response) => {
  response.setHeader("Cache-Control", "no-store");
  response.setHeader("X-Content-Type-Options", "nosniff");
  response.setHeader("Referrer-Policy", "no-referrer");
  response.setHeader("Content-Security-Policy", "default-src 'none'; script-src 'self' 'unsafe-inline'; style-src 'self' 'unsafe-inline'; worker-src 'self' blob:; connect-src 'self'; img-src 'self' data:; frame-src blob:; frame-ancestors 'none'; base-uri 'none'; form-action 'none'");
  if (request.headers.host !== host) return json(response, 403, { error: "Use the local loopback address." });
  const path = request.url?.split("?")[0];
  if (request.method === "GET" && path === "/api/status") {
    return json(response, 200, connectionState(sessionFor(request, response)));
  }
  if (request.method === "POST" && connectionActions.has(path)) {
    if (request.headers.origin !== origin || !request.headers["content-type"]?.startsWith("application/json")) {
      return json(response, 403, { error: "Use the local demo website to make this request." });
    }
    const session = sessionFor(request, response);
    const input = await readJson(request, path === "/api/openai/organize" ? 11400000 :
      path === "/api/sharepoint/version-workbook" ? 4250000 : undefined);
    if (!input || typeof input !== "object" || Array.isArray(input)) return json(response, 400, { error: "Invalid request." });
    try {
      const result = await connectionActions.get(path)(session, input);
      if (result.pdf) {
        response.writeHead(200, { "Content-Type": "application/pdf", "Content-Length": result.pdf.length });
        return response.end(result.pdf);
      }
      return json(response, 200, result);
    } catch (error) {
      return error instanceof RequestError
        ? json(response, error.status, { error: error.message })
        : json(response, 502, { error: "The service did not return usable data. Your local review is unchanged." });
    }
  }
  if (request.method !== "GET") return json(response, 405, { error: "Method not allowed." });
  const file = staticFiles.get(path) ??
    (/^\/vendor\/(?:cmaps|standard_fonts)\/[\w.-]+\.(?:bcmap|pfb|ttf)$/.test(path ?? "") ? path.slice(1) : null);
  if (!file) return json(response, 404, { error: "Page not found." });
  try {
    const body = await readFile(join(root, file));
    response.writeHead(200, { "Content-Type": mime.get(file.split(".").at(-1)) ?? "application/octet-stream" });
    response.end(body);
  } catch {
    json(response, 404, { error: "File not available." });
  }
});

server.on("error", error => {
  console.error(error.code === "EADDRINUSE" ? "Port " + port + " is already in use. Open " + origin + " if the workbench is already running." : "Could not start the workbench.");
  process.exitCode = 1;
});
server.listen(port, "127.0.0.1", () => {
  console.log("Requirement Assistant workbench: " + origin);
  if (process.argv.includes("--open") && process.platform === "win32") {
    execFile("rundll32.exe", ["url.dll,FileProtocolHandler", origin + "/#step/documents"], () => {});
  }
});
