/**
 * Cloudflare 转发 Worker：地址不变（xlfp.<子域名>.workers.dev），把请求原样转给自己服务器（R730）。
 * 服务本体（开关、AI、产品参数、飞书）和 KV 数据都在 R730 上（server/），这里只转发，不存数据。
 *
 * 绑定（Worker → Settings → Variables and Secrets / Bindings）：
 *   UPSTREAM      Text：R730 的 Funnel 地址，如 https://r730-dev.<tailnet>.ts.net:10000
 *   PROXY_SECRET  Secret：和 R730 上 .env 的 PROXY_SECRET 一样
 *   RELEASES      R2 存储桶（不变）：在线更新包仍放在 R2，build.py --upload 不用改
 *
 * 在线更新（/update/*）：先让 R730 回答 /check（开关关掉 / 连不上时照样拒绝），通过后从 R2 返回。
 * R730 连不上 → 502，程序显示“无法连接服务器”。回退：把 worker.js 粘回来即可（KV 绑定保留着）。
 */
const json = (data, status = 200) =>
  new Response(JSON.stringify(data), {
    status,
    headers: { "Content-Type": "application/json; charset=utf-8" },
  });

const UPDATE_ROUTES = ["/update/latest", "/update/download"];
const DROP = ["host", "cf-connecting-ip", "cf-ipcountry", "cf-ray", "cf-visitor", "cdn-loop", "x-forwarded-for",
              "x-forwarded-proto", "x-real-ip", "x-xlfp-proxy"];

function upstreamHeaders(request, env) {
  const h = new Headers();
  for (const [k, v] of request.headers) if (!DROP.includes(k.toLowerCase())) h.set(k, v);
  h.set("X-XLFP-Proxy", env.PROXY_SECRET);
  return h;
}

async function forward(request, env, path, body) {
  try {
    const res = await fetch(env.UPSTREAM.replace(/\/+$/, "") + path, {
      method: request.method,
      headers: upstreamHeaders(request, env),
      body,
    });
    // fetch 已经解压了 body：不能再带上游的 Content-Encoding，否则运行时会重新压缩，而程序（urllib）不解压
    const headers = new Headers(res.headers);
    for (const k of ["content-encoding", "content-length", "transfer-encoding"]) headers.delete(k);
    return new Response(res.body, { status: res.status, headers });
  } catch (e) {
    return json({ error: "upstream unreachable" }, 502);
  }
}

// 与 worker.js 的 update() 相同：R2 里放 latest.json 和它指向的压缩包
async function update(path, env) {
  if (!env.RELEASES) return json({ version: null, message: "服务器还没有配置在线更新" });
  const obj = await env.RELEASES.get("latest.json");
  if (!obj) return json({ version: null, message: "服务器上还没有发布版本" });
  let latest;
  try {
    latest = JSON.parse(await obj.text());
  } catch {
    return json({ error: "latest.json 格式不对" }, 500);
  }
  if (path === "/update/latest") return json(latest);
  const file = latest.file ? await env.RELEASES.get(latest.file) : null;
  if (!file) return json({ error: `服务器上找不到更新包 ${latest.file || ""}` }, 404);
  return new Response(file.body, {
    headers: { "Content-Type": "application/zip", "X-Version": String(latest.version || "") },
  });
}

export default {
  async fetch(request, env) {
    if (!env.UPSTREAM || !env.PROXY_SECRET) return json({ error: "proxy not configured" }, 502);
    const url = new URL(request.url);
    if (request.method === "POST" && UPDATE_ROUTES.includes(url.pathname)) {
      const gate = await forward(request, env, "/check", "{}");
      if (gate.status !== 200) return gate;
      return update(url.pathname, env);
    }
    const body = ["GET", "HEAD"].includes(request.method) ? undefined : await request.arrayBuffer();
    return forward(request, env, url.pathname + url.search, body);
  },
};
