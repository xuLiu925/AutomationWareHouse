# FreightPilot 服务端：自己服务器（R730）+ Cloudflare 转发

程序里的地址不变（`xlfp.<子域名>.workers.dev`），Cloudflare 上的 Worker 只做转发（`worker/proxy.js`），
服务本体和 KV 数据在 R730 上，原样运行 `worker/worker.js`（Miniflare / workerd）。

```
程序 → Cloudflare 转发 Worker（proxy.js，带 X-XLFP-Proxy 密钥）
     → Tailscale Funnel https://r730-dev.<tailnet>.ts.net:10000
     → R730 127.0.0.1:8787（server.mjs → entry.mjs 校验密钥 → worker.js，KV 在 state/kv）
在线更新包仍在 R2：/update/* 由转发 Worker 先问 R730 /check，开关开着才从 R2 返回。
```

R730 停机 / 连不上 → 转发 Worker 返回 502 → 程序显示“无法连接服务器”，和以前连不上 Cloudflare 一样。

## R730 上的目录（`/data/xlfp-server/`）

| 路径 | 内容 |
|---|---|
| `node/` | Node LTS（官方二进制，用户目录安装） |
| `app/` | `server.mjs`、`entry.mjs`、`worker.js`（从仓库复制）、`backup.sh`、`node_modules/`（miniflare） |
| `app/.env` | 密钥（600 权限，不进 Git）：`PROXY_SECRET`、`GEMINI_API_KEY`、`MODEL`、`FEISHU_APP_ID`、`FEISHU_APP_SECRET`、`FEISHU_REDIRECT_URI` |
| `state/kv/` | KV 数据（Miniflare 持久化） |
| `backups/` | 每天 3:00 的 KV 导出 `kv-YYYYMMDD.json.gz`，留 60 天 |

服务：`systemctl --user status|restart xlfp`（`~/.config/systemd/user/xlfp.service`，需要 linger 才能开机自启）。
日志：`journalctl --user -u xlfp`。改了 `.env` 或 `worker.js` 后要 `restart`。

本机管理口 `127.0.0.1:8789`（只在 R730 本机能访问）：
- `curl -s 127.0.0.1:8789/export > kv.json` 导出全部 KV
- `curl -s -X POST --data-binary @kv.json 127.0.0.1:8789/import` 导入（覆盖同名键，已过期的跳过）

日常管理（开关、`ai_daily`、管理员码）以前在 Cloudflare KV 网页里改，现在改 R730 的 KV：
导出 → 改 → 导入只改动的那几条，例如关掉服务：
`curl -s -X POST -d '[{"key":"config","value":"{\"enabled\":false}"}]' 127.0.0.1:8789/import`
（`config` 是整条覆盖，先 export 看现有内容再改。）

## 一次性部署步骤

1. 文件、Node、miniflare、服务、备份 cron：已由开发脚本装好（见上表）。
2. 需要 sudo（本人在 R730 上执行）：
   ```
   sudo loginctl enable-linger jgsupply
   sudo tailscale funnel --bg --https=10000 http://127.0.0.1:8787
   ```
   第二条如提示 Funnel 未开启，按提示的链接在 Tailscale 后台允许这台机器使用 Funnel 后再执行一次。
3. 在 `app/.env` 填密钥（Cloudflare 上的 Secret 读不回来：Gemini Key 去 Google AI Studio 看，飞书 App Secret 去飞书开放平台看），然后 `systemctl --user restart xlfp`。
4. 迁移 KV：本机 `python server/export_cf_kv.py`（token 需要 Workers KV Storage: Read），
   `scp kv_export.json` 到 R730 后用上面的 import 导入，两边都删掉导出文件。
5. Cloudflare 上的 Worker：Settings 加 Text 变量 `UPSTREAM` = Funnel 地址、Secret `PROXY_SECRET` = `.env` 里的值，
   保留 `RELEASES`（R2）和 `XLFP`（KV）绑定；Edit code 粘贴 `worker/proxy.js` → Deploy。
   回退：把 `worker/worker.js` 粘回去（Cloudflare KV 里还是迁移时的旧数据）。
6. 验证：程序“检查更新”、跑一次询价（AI 整理）、产品参数编辑器、对账飞书授权。

## 测试

R730 上用测试端口和临时目录起 `server.mjs`（环境变量 `XLFP_ENV`、`XLFP_STATE`、`XLFP_PORT`、`XLFP_ADMIN_PORT`），
再用 Miniflare 跑 `proxy.js`（带本地 R2 和 `UPSTREAM` 指向测试端口）。
