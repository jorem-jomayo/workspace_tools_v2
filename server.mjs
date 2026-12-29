import { randomBytes, randomUUID } from "node:crypto";
import { spawn } from "node:child_process";
import { createServer } from "node:http";
import { createReadStream, createWriteStream } from "node:fs";
import { mkdtemp, readFile, rm, stat, writeFile } from "node:fs/promises";
import { Transform } from "node:stream";
import { pipeline } from "node:stream/promises";
import os from "node:os";
import path from "node:path";
import { fileURLToPath } from "node:url";
import worker from "./worker.mjs";

const ROOT = path.dirname(fileURLToPath(import.meta.url));
const DEFAULT_PUBLIC_ORIGIN = "https://cfbbqbh6-8001.asse.devtunnels.ms";
const INTERNAL_ACCESS_KEY = randomBytes(32).toString("hex");
const MAX_FIELD_RESULT_UPLOAD_BYTES = 512 * 1024 * 1024;
const FIELD_RESULT_JOB_TTL_MS = 30 * 60 * 1000;
const STATIC_FILES = new Map([
  ["/", ["index.html", "text/html; charset=utf-8"]],
  ["/index.html", ["index.html", "text/html; charset=utf-8"]],
  ["/app.js", ["app.js", "text/javascript; charset=utf-8"]],
  ["/data-tools.js", ["data-tools.js", "text/javascript; charset=utf-8"]],
  ["/field-result-worker.js", ["field-result-worker.js", "text/javascript; charset=utf-8"]],
  ["/demand_letter_template.csv", ["demand_letter_template.csv", "text/csv; charset=utf-8"]],
  ["/dl_assignment_template.csv", ["dl_assignment_template.csv", "text/csv; charset=utf-8"]],
  ["/cmd_id.xlsx", ["cmd_id.xlsx", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"]],
  ["/amounts.csv", ["amounts.csv", "text/csv; charset=utf-8"]],
  ["/email-areas.json", ["email-areas.json", "application/json; charset=utf-8"]]
]);
const MIME_TYPES = new Map([
  [".js", "text/javascript; charset=utf-8"],
  [".svg", "image/svg+xml"],
  [".woff2", "font/woff2"],
  [".txt", "text/plain; charset=utf-8"],
]);

export function parseEnvFile(source) {
  const values = {};
  for (const [index, rawLine] of source.split(/\r?\n/).entries()) {
    const line = rawLine.trim();
    if (!line || line.startsWith("#")) continue;
    const match = line.match(/^([A-Z][A-Z0-9_]*)=(.*)$/);
    if (!match) throw new Error(`Invalid .dev.vars entry at line ${index + 1}.`);
    let value = match[2].trim();
    if ((value.startsWith('"') && value.endsWith('"')) ||
        (value.startsWith("'") && value.endsWith("'"))) {
      value = value.slice(1, -1);
    }
    values[match[1]] = value;
  }
  return values;
}

export async function loadLocalEnv(root = ROOT) {
  try {
    const source = await readFile(path.join(root, ".dev.vars"), "utf8");
    return parseEnvFile(source);
  } catch (error) {
    if (error.code === "ENOENT") return {};
    throw error;
  }
}

function isConfigured(env) {
  const required = [
    "TUNNEL_ACCESS_MODE",
    "LARK_APP_ID",
    "LARK_APP_SECRET",
    "LARK_WIKI_TOKEN",
    "LARK_TABLE_ID",
    "LARK_VIEW_ID"
  ];
  return required.every((name) => {
    const value = String(env[name] || "").trim();
    return value && !/^(?:replace-with|paste_|choose_)/i.test(value);
  }) && env.TUNNEL_ACCESS_MODE === "private";
}

function sendText(response, status, message, headers = {}) {
  response.writeHead(status, {
    "Cache-Control": "no-store",
    "Content-Type": "text/plain; charset=utf-8",
    "X-Content-Type-Options": "nosniff",
    ...headers
  });
  response.end(message);
}

function sendJson(response, status, value) {
  response.writeHead(status, {
    "Cache-Control": "no-store",
    "Content-Type": "application/json; charset=utf-8",
    "X-Content-Type-Options": "nosniff"
  });
  response.end(JSON.stringify(value));
}

async function saveFieldResultUpload(request, targetPath) {
  let bytesWritten = 0;
  const limit = new Transform({
    transform(chunk, encoding, callback) {
      bytesWritten += chunk.length;
      if (bytesWritten > MAX_FIELD_RESULT_UPLOAD_BYTES) {
        const error = new Error("The workbook is larger than the 512 MB upload limit.");
        error.statusCode = 413;
        callback(error);
      } else {
        callback(null, chunk);
      }
    }
  });
  await pipeline(request, limit, createWriteStream(targetPath, { flags: "wx" }));
}

async function runFieldResultProcessor(inputPath, outputDir, bankFilters = []) {
  const python = process.env.PYTHON_EXECUTABLE || "python";
  const scriptPath = path.join(ROOT, "field_result_processor.py");
  const filterPath = path.join(outputDir, "bank-filters.json");
  await writeFile(filterPath, JSON.stringify(bankFilters), { flag: "wx" });
  return new Promise((resolve, reject) => {
    const child = spawn(python, [scriptPath, inputPath, outputDir, filterPath], {
      cwd: ROOT,
      windowsHide: true,
      stdio: ["ignore", "pipe", "pipe"]
    });
    let stdout = "";
    let stderr = "";
    child.stdout.setEncoding("utf8");
    child.stderr.setEncoding("utf8");
    child.stdout.on("data", (chunk) => {
      stdout = `${stdout}${chunk}`.slice(-1024 * 1024);
    });
    child.stderr.on("data", (chunk) => {
      stderr = `${stderr}${chunk}`.slice(-16 * 1024);
    });
    child.once("error", (error) => {
      reject(new Error(`Could not start Python for Field Result processing: ${error.message}`));
    });
    child.once("close", (code) => {
      if (code !== 0) {
        reject(new Error(stderr.trim() || `Field Result processor exited with code ${code}.`));
        return;
      }
      try {
        resolve(JSON.parse(stdout.trim()));
      } catch {
        reject(new Error("Field Result processor returned invalid result metadata."));
      }
    });
  });
}

function runFieldResultBankLister(inputPath) {
  const python = process.env.PYTHON_EXECUTABLE || "python";
  const scriptPath = path.join(ROOT, "field_result_processor.py");
  return new Promise((resolve, reject) => {
    const child = spawn(python, [scriptPath, "--list-banks", inputPath], {
      cwd: ROOT,
      windowsHide: true,
      stdio: ["ignore", "pipe", "pipe"]
    });
    let stdout = "";
    let stderr = "";
    child.stdout.setEncoding("utf8");
    child.stderr.setEncoding("utf8");
    child.stdout.on("data", (chunk) => {
      stdout = `${stdout}${chunk}`.slice(-1024 * 1024);
    });
    child.stderr.on("data", (chunk) => {
      stderr = `${stderr}${chunk}`.slice(-16 * 1024);
    });
    child.once("error", (error) => {
      reject(new Error(`Could not start Python for Field Result bank lookup: ${error.message}`));
    });
    child.once("close", (code) => {
      if (code !== 0) {
        reject(new Error(stderr.trim() || `Field Result bank lookup exited with code ${code}.`));
        return;
      }
      try {
        const banks = JSON.parse(stdout.trim());
        if (!Array.isArray(banks) || banks.some((bank) => typeof bank !== "string")) {
          throw new Error("Field Result bank lookup returned invalid bank names.");
        }
        resolve(banks);
      } catch (error) {
        reject(error instanceof Error ? error : new Error("Field Result bank lookup returned invalid data."));
      }
    });
  });
}

async function cleanupExpiredFieldResultJobs(jobs) {
  const expiredBefore = Date.now() - FIELD_RESULT_JOB_TTL_MS;
  for (const [id, job] of jobs) {
    if (job.lastAccessedAt >= expiredBefore) continue;
    jobs.delete(id);
    clearTimeout(job.cleanupTimer);
    await rm(job.directory, { recursive: true, force: true });
  }
}

async function processFieldResultUpload(request, response, jobs, bankFilters = []) {
  const declaredLength = Number(request.headers["content-length"] || 0);
  if (declaredLength > MAX_FIELD_RESULT_UPLOAD_BYTES) {
    request.resume();
    sendJson(response, 413, { error: "The workbook is larger than the 512 MB upload limit." });
    return;
  }

  const directory = await mkdtemp(path.join(os.tmpdir(), "workspace-field-result-"));
  const inputPath = path.join(directory, "input.xlsx");
  try {
    await saveFieldResultUpload(request, inputPath);
    const result = await runFieldResultProcessor(inputPath, directory, bankFilters);
    await rm(inputPath, { force: true });
    const id = randomUUID();
    const job = {
      directory,
      workbookName: result.workbookName,
      lastAccessedAt: Date.now()
    };
    job.cleanupTimer = setTimeout(() => {
      jobs.delete(id);
      rm(directory, { recursive: true, force: true }).catch(() => {});
    }, FIELD_RESULT_JOB_TTL_MS);
    job.cleanupTimer.unref();
    jobs.set(id, job);
    sendJson(response, 200, { ...result, id });
  } catch (error) {
    await rm(directory, { recursive: true, force: true });
    request.resume();
    sendJson(response, error.statusCode || 400, { error: error.message || "Field Result processing failed." });
  }
}

async function sendFile(response, filePath, contentType, headers = {}) {
  let details;
  try {
    details = await stat(filePath);
  } catch (error) {
    if (error.code !== "ENOENT") throw error;
  }
  if (!details?.isFile()) {
    sendText(response, 404, "Not found.");
    return;
  }
  response.writeHead(200, {
    "Cache-Control": "no-store",
    "Content-Length": details.size,
    "Content-Type": contentType,
    "X-Content-Type-Options": "nosniff",
    ...headers
  });
  await pipeline(createReadStream(filePath), response);
}

async function sendFieldResultDownload(response, jobs, id, kind) {
  const job = jobs.get(id);
  if (!job) {
    sendText(response, 404, "This download has expired. Process the workbook again.");
    return;
  }
  job.lastAccessedAt = Date.now();
  const name = kind === "csv" ? "fieldman.csv" : job.workbookName;
  const type = kind === "csv"
    ? "text/csv; charset=utf-8"
    : "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  await sendFile(response, path.join(job.directory, name), type, {
    "Content-Disposition": `attachment; filename="${name}"`
  });
}

async function handleLarkRequest(response, env, pathname, origin) {
  if (!isConfigured(env)) {
    sendJson(response, 503, { error: "Lark is not configured. Check .dev.vars (TUNNEL_ACCESS_MODE must be private)." });
    return;
  }
  const workerResponse = await worker.fetch(
    new Request(new URL(pathname, origin), {
      headers: { Origin: origin, Authorization: `Bearer ${INTERNAL_ACCESS_KEY}` }
    }),
    { ...env, ALLOWED_ORIGINS: origin, DASHBOARD_ACCESS_KEY: INTERNAL_ACCESS_KEY }
  );
  const headers = Object.fromEntries(workerResponse.headers);
  response.writeHead(workerResponse.status, { ...headers, "X-Content-Type-Options": "nosniff" });
  response.end(Buffer.from(await workerResponse.arrayBuffer()));
}

function resolveAsset(pathname) {
  let decoded;
  try {
    decoded = decodeURIComponent(pathname);
  } catch {
    return null;
  }
  const segments = decoded.split("/").filter(Boolean);
  if (segments.some((part) => part.startsWith(".") || part.includes("\\") || part.includes(":"))) return null;
  const type = MIME_TYPES.get(path.extname(decoded).toLowerCase());
  return type ? [path.join(ROOT, ...segments), type] : null;
}

export function createApp(env) {
  const jobs = new Map();
  const publicOrigin = new URL(env.PUBLIC_APP_ORIGIN || DEFAULT_PUBLIC_ORIGIN).origin;

  const server = createServer(async (request, response) => {
    try {
      const port = server.address().port;
      const localHosts = [`localhost:${port}`, `127.0.0.1:${port}`];
      const host = String(request.headers.host || "").toLowerCase();
      const allowedHosts = [...localHosts, new URL(publicOrigin).host];
      const allowedOrigins = [...localHosts.map((item) => `http://${item}`), publicOrigin];
      const origin = request.headers.origin;
      if (!allowedHosts.includes(host) || (origin && !allowedOrigins.includes(origin))) {
        sendText(response, 403, "Forbidden.");
        return;
      }

      if (env.TUNNEL_ACCESS_MODE !== "private") {
        request.resume();
        sendText(response, 503, "Set TUNNEL_ACCESS_MODE=private in .dev.vars after making the tunnel Private.");
        return;
      }

      const url = new URL(request.url, "http://localhost");
      const { pathname } = url;
      await cleanupExpiredFieldResultJobs(jobs);

      if (pathname === "/api/field-result" && request.method === "POST") {
        await processFieldResultUpload(request, response, jobs, {
          campaign: url.searchParams.get("campaign") || "pif",
          bank: url.searchParams.get("bank") || ""
        });
        return;
      }
      if (request.method !== "GET") {
        sendText(response, 405, "Method not allowed.", { Allow: "GET, POST" });
        return;
      }
      if (request.headers["sec-fetch-site"] === "cross-site" && pathname.startsWith("/api/")) {
        sendText(response, 403, "Forbidden.");
        return;
      }

      const download = pathname.match(/^\/api\/field-result\/([0-9a-f-]{36})\/(workbook|csv)$/);
      if (download) {
        await sendFieldResultDownload(response, jobs, download[1], download[2]);
        return;
      }
      if (pathname === "/api/notifications" || pathname === "/api/export") {
        await handleLarkRequest(response, env, pathname, publicOrigin);
        return;
      }

      const entry = STATIC_FILES.get(pathname);
      const asset = entry ? [path.join(ROOT, entry[0]), entry[1]] : resolveAsset(pathname);
      if (!asset) {
        sendText(response, 404, "Not found.");
        return;
      }
      await sendFile(response, asset[0], asset[1]);
    } catch (error) {
      if (error.code !== "ERR_STREAM_PREMATURE_CLOSE") console.error(error.message);
      if (response.headersSent) response.destroy();
      else sendText(response, 500, "Server error.");
    }
  });

  server.requestTimeout = 30 * 60 * 1000;
  return server;
}

if (process.argv[1] && path.resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const env = await loadLocalEnv();
  const port = Number(env.PORT || process.env.PORT || 8001);
  createApp(env).listen(port, "127.0.0.1", () => {
    console.log(`Workspace Tools running at http://127.0.0.1:${port}`);
  });
}
