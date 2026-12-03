"""把 Cloudflare KV（命名空间 xlfp）全部导出成 JSON，迁移到 R730 用（导入：见 server/README.md）。

    python server/export_cf_kv.py [输出文件，默认 kv_export.json] [--namespace-id ID]

需要环境变量 CLOUDFLARE_API_TOKEN（权限 Workers KV Storage: Read）和 CLOUDFLARE_ACCOUNT_ID；
当前进程没有时从 Windows 用户环境变量（注册表）读。导出文件里有管理员码等数据：不要提交、用完删掉。
"""
import json
import os
import sys
import urllib.error
import urllib.parse
import urllib.request

API = "https://api.cloudflare.com/client/v4"


def cf_env(name):
    v = os.environ.get(name, "")
    if not v and sys.platform == "win32":
        import winreg
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, "Environment") as k:
                v = winreg.QueryValueEx(k, name)[0]
        except OSError:
            pass
    if not v:
        raise SystemExit(f"缺少环境变量 {name}")
    return v


def call(token, method, path, body=None, raw=False):
    req = urllib.request.Request(API + path, method=method, headers={"Authorization": f"Bearer {token}"},
                                 data=None if body is None else json.dumps(body).encode())
    if body is not None:
        req.add_header("Content-Type", "application/json")
    try:
        with urllib.request.urlopen(req, timeout=60) as r:
            data = r.read()
    except urllib.error.HTTPError as e:
        raise SystemExit(f"Cloudflare API {method} {path} 失败：HTTP {e.code} {e.read()[:300]!r}"
                         "（token 需要 Workers KV Storage: Read 权限）")
    return data.decode("utf-8") if raw else json.loads(data)


def main():
    args = sys.argv[1:]
    ns_id = None
    if "--namespace-id" in args:
        i = args.index("--namespace-id")
        ns_id = args[i + 1]
        del args[i:i + 2]
    out = args[0] if args else "kv_export.json"
    token, acc = cf_env("CLOUDFLARE_API_TOKEN"), cf_env("CLOUDFLARE_ACCOUNT_ID")
    base = f"/accounts/{acc}/storage/kv/namespaces"
    if not ns_id:
        spaces = call(token, "GET", f"{base}?per_page=100")["result"]
        hits = [s for s in spaces if s.get("title") == "xlfp"]
        if len(hits) != 1:
            raise SystemExit("找不到唯一的 KV 命名空间 xlfp，请用 --namespace-id 指定："
                             + ", ".join(f"{s['title']}={s['id']}" for s in spaces))
        ns_id = hits[0]["id"]

    keys, cursor = [], ""
    while True:
        q = "?limit=1000" + (f"&cursor={urllib.parse.quote(cursor)}" if cursor else "")
        r = call(token, "GET", f"{base}/{ns_id}/keys{q}")
        keys += r["result"]
        cursor = (r.get("result_info") or {}).get("cursor") or ""
        if not cursor:
            break
    print(f"{len(keys)} 个键，读取值……")

    entries = []
    for i, k in enumerate(keys, 1):
        value = call(token, "GET", f"{base}/{ns_id}/values/{urllib.parse.quote(k['name'], safe='')}", raw=True)
        e = {"key": k["name"], "value": value}
        if k.get("expiration"):
            e["expiration"] = k["expiration"]
        if k.get("metadata"):
            e["metadata"] = k["metadata"]
        entries.append(e)
        if i % 50 == 0:
            print(f"  {i}/{len(keys)}")
    with open(out, "w", encoding="utf-8") as f:
        json.dump(entries, f, ensure_ascii=False)
    print(f"已导出 {len(entries)} 条 → {out}")


if __name__ == "__main__":
    main()
