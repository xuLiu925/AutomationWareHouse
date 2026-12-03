// FreightPilot 服务端在自己服务器（R730）上的启动器。
// 用 Miniflare（Cloudflare 官方的本地运行时，内核 workerd）原样运行 worker.js，
// KV 存在本机磁盘（state/kv），密钥从同目录的 .env 读（不进 Git）。
//
//   127.0.0.1:8787  服务本体，由 Tailscale Funnel 公开，Cloudflare 转发 Worker 转到这里
//   127.0.0.1:8789  仅本机：KV 导出 / 导入（GET /export，POST /import），备份和迁移用
import { Miniflare } from "miniflare";
import { readFileSync } from "node:fs";
import http from "node:http";
import path from "node:path";
import { fileURLToPath } from "node:url";

const dir = path.dirname(fileURLToPath(import.meta.url));
const STATE = process.env.XLFP_STATE || path.join(dir, "..", "state");
const PORT = Number(process.env.XLFP_PORT || 8787);
const ADMIN_PORT = Number(process.env.XLFP_ADMIN_PORT || 8789);
const SECRET_NAMES = ["GEMINI_API_KEY", "MODEL", "FEISHU_APP_ID", "FEISHU_APP_SECRET", "FEISHU_REDIRECT_URI", "PROXY_SECRET"];

function loadEnv(file) {
  const out = {};
  for (const line of readFileSync(file, "utf8").split(/\r?\n/)) {
    const m = line.match(/^\s*([A-Z_][A-Z0-9_]*)\s*=\s*(.*?)\s*$/);
    if (m) out[m[1]] = m[2].replace(/^(['"])(.*)\1$/, "$2");
  }
  return out;
}

const env = loadEnv(process.env.XLFP_ENV || path.join(dir, ".env"));
if (!env.PROXY_SECRET) {
  console.error(".env 里缺少 PROXY_SECRET，拒绝启动");
  process.exit(1);
}
const bindings = {};
for (const k of SECRET_NAMES) if (env[k]) bindings[k] = env[k];

const mf = new Miniflare({
  modules: [
    { type: "ESModule", path: path.join(dir, "entry.mjs") },
    { type: "ESModule", path: path.join(dir, "worker.js") },
  ],
  modulesRoot: dir,
  compatibilityDate: "2025-01-01",
  kvNamespaces: ["XLFP"],
  kvPersist: path.join(STATE, "kv"),
  bindings,
  host: "127.0.0.1",
  port: PORT,
});
const url = await mf.ready;
console.log(`FreightPilot server on ${url}  state=${STATE}`);
const kv = await mf.getKVNamespace("XLFP");

// ---------------------------------------------------------------- 本机 KV 导出 / 导入
async function exportAll() {
  const out = [];
  let cursor;
  do {
    const r = await kv.list({ cursor, limit: 1000 });
    for (const k of r.keys) {
      const value = await kv.get(k.name);
      if (value === null) continue;
      out.push({ key: k.name, value, ...(k.expiration ? { expiration: k.expiration } : {}),
                 ...(k.metadata ? { metadata: k.metadata } : {}) });
    }
    cursor = r.list_complete ? undefined : r.cursor;
  } while (cursor);
  return out;
}

async function importAll(entries) {
  const now = Math.floor(Date.now() / 1000);
  let put = 0, skipped = 0;
  for (const e of entries) {
    if (typeof e.key !== "string" || typeof e.value !== "string") { skipped++; continue; }
    const opts = {};
    if (e.expiration) {
      if (e.expiration <= now + 60) { skipped++; continue; }      // 已过期 / 马上过期（KV 最短 60 秒）
      opts.expiration = e.expiration;
    }
    if (e.metadata) opts.metadata = e.metadata;
    await kv.put(e.key, e.value, opts);
    put++;
  }
  return { put, skipped };
}

http.createServer(async (req, res) => {
  const send = (code, data) => {
    res.writeHead(code, { "Content-Type": "application/json; charset=utf-8" });
    res.end(JSON.stringify(data));
  };
  try {
    if (req.method === "GET" && req.url === "/export") return send(200, await exportAll());
    if (req.method === "POST" && req.url === "/import") {
      const chunks = [];
      for await (const c of req) chunks.push(c);
      const entries = JSON.parse(Buffer.concat(chunks).toString("utf8"));
      if (!Array.isArray(entries)) return send(400, { error: "需要 JSON 数组" });
      return send(200, await importAll(entries));
    }
    send(404, { error: "not found" });
  } catch (e) {
    send(500, { error: String(e && e.message || e) });
  }
}).listen(ADMIN_PORT, "127.0.0.1", () => console.log(`admin on http://127.0.0.1:${ADMIN_PORT}`));

for (const sig of ["SIGINT", "SIGTERM"])
  process.on(sig, async () => {
    await mf.dispose();
    process.exit(0);
  });
