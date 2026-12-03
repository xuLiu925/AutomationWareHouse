// R730 上的入口：只接受 Cloudflare 转发 Worker（worker/proxy.js）发来的请求，然后交给原来的 worker.js。
// 转发 Worker 每个请求都带 X-XLFP-Proxy 头（值 = .env 里的 PROXY_SECRET），没有或不对就当不存在（404）。
import worker from "./worker.js";

export default {
  async fetch(request, env, ctx) {
    if (!env.PROXY_SECRET || request.headers.get("X-XLFP-Proxy") !== env.PROXY_SECRET)
      return new Response(JSON.stringify({ error: "not found" }), {
        status: 404,
        headers: { "Content-Type": "application/json; charset=utf-8" },
      });
    const headers = new Headers(request.headers);
    headers.delete("X-XLFP-Proxy");
    return worker.fetch(new Request(request, { headers }), env, ctx);
  },
};
