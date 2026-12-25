#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""微信文件附件下载：定位未落盘文件 → 尝试下载 → 落盘校验。

为什么不能直接下载
------------------
数据库里确实存着完整的下载参数（``cdnattachurl`` + ``aeskey`` +
``fileuploadtoken``），但**实测 CDN 直取全部失败**：

    POST https://szminorshort.weixin.qq.com/mmlong?...  → 404
    GET  https://novac2c.cdn.weixin.qq.com/c2c/download → 403 / 400

原因是 CDN 下载需要**微信登录态票据**（随客户端会话下发，不落本地库），
脚本无法构造。这条路需要抓包或 hook 运行时，属于绕过客户端行为，不采用。

因此本模块的定位是：

1. **精确告知** —— 用数据库元数据算出「哪些文件没落盘、还剩几天过期」，
   这是 wx-cli 给不出的信息（它只导出文件名和大小）
2. **尝试下载** —— 对每个未落盘文件尝试一次 CDN 直取；成功即落盘并校验 MD5
   （保留该能力：微信若改变鉴权方式，这条路会自动生效）
3. **引导手动** —— 直取失败时，输出「在微信里点开哪个文件」的清单，
   落盘后重跑即可被 :mod:`attachments` 正常解析

安全边界
--------
- 源数据库**只读**，解密产物只写系统临时目录
- 下载产物写入 ``msg/file/YYYY-MM/``（与微信自身落盘位置一致），
  **不覆盖已有文件**：同名已存在则跳过
- 绝不删除、移动、重命名微信任何文件

用法::

    python3 fetch_files.py --raw RAW.json                 # 只报告，不下载
    python3 fetch_files.py --raw RAW.json --download      # 尝试下载
    python3 fetch_files.py --raw RAW.json --download --max-mb 200

退出码：0 成功 / 1 参数错误 / 2 环境不可用（缺依赖或密钥）
"""
import argparse
import hashlib
import json
import os
import re
import sys
import time
import urllib.error
import urllib.parse
import urllib.request

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import wx_db  # noqa: E402

IS_WIN = sys.platform.startswith("win")

# 与微信自身落盘布局一致：<wxid>/msg/file/YYYY-MM/
def default_out_dir():
    """下载落盘目录：跟随微信 ``msg/file`` 根目录。"""
    env = os.environ.get("WX_FILE_ROOT")
    if env and os.path.isdir(env):
        return env
    try:
        import attachments as _att  # noqa: WPS433
    except Exception:  # noqa: BLE001
        return None
    return None


# ══════════════════════════════════════════════════════════════
# 1. CDN 直取（实测当前不可用，保留尝试能力）
# ══════════════════════════════════════════════════════════════
CDN_ENDPOINTS = [
    ("POST", "https://szminorshort.weixin.qq.com/mmlong"),
    ("GET", "https://szminorshort.weixin.qq.com/mmlong"),
    ("GET", "https://novac2c.cdn.weixin.qq.com/c2c/download"),
]


def try_cdn(rec, timeout=20):
    """尝试从 CDN 直取，返回 ``(数据, 说明)``；失败返回 ``(None, 原因)``。

    已知会因缺登录态票据返回 404 / 403 / 400。这里不做任何鉴权绕过，
    只按公开协议形态请求一次，失败即放弃并如实报告。
    """
    fileid = rec.get("cdnurl") or ""
    aes = rec.get("aeskey") or ""
    md5 = rec.get("md5") or ""
    tot = int(rec.get("大小字节") or 0)
    if not fileid or not aes:
        return None, "数据库缺少 cdnattachurl / aeskey"

    qs = ("a=1&fmd5=%s&fileid=%s&filelen=%d&aeskey=%s&scene=2"
          % (md5, fileid, tot, aes))
    last = ""
    for method, base in CDN_ENDPOINTS:
        if base.endswith("/download"):
            url = base + "?encrypted_query_param=" + urllib.parse.quote(fileid)
        else:
            url = base + "?" + qs
        try:
            req = urllib.request.Request(
                url, data=(b"" if method == "POST" else None), method=method,
                headers={"User-Agent": "MicroMessenger",
                         "Range": "bytes=0-%d" % max(tot + 64, 1024)})
            with urllib.request.urlopen(req, timeout=timeout) as r:
                data = r.read()
            if len(data) < 64:
                last = "HTTP %d 但响应过短（%d 字节）" % (r.status, len(data))
                continue
            return data, "HTTP %d，%d 字节" % (r.status, len(data))
        except urllib.error.HTTPError as e:
            last = "HTTP %d %s" % (e.code, e.reason)
        except Exception as e:  # noqa: BLE001
            last = "%s: %s" % (type(e).__name__, str(e)[:60])
    return None, "CDN 直取失败（%s）—— 需微信登录态票据，脚本无法构造" % last


def decrypt_payload(data, aeskey_hex):
    """按 AES-128-ECB 解密 CDN 载荷；密钥非法返回 ``None``。"""
    try:
        from Crypto.Cipher import AES
        key = bytes.fromhex(aeskey_hex)
    except Exception:  # noqa: BLE001
        return None
    if len(key) not in (16, 24, 32):
        return None
    body = data[:len(data) // 16 * 16]
    if not body:
        return None
    try:
        pt = AES.new(key, AES.MODE_ECB).decrypt(body)
    except Exception:  # noqa: BLE001
        return None
    # 剥 PKCS#7
    pad = pt[-1] if pt else 0
    if 0 < pad <= 16 and pt[-pad:] == bytes([pad]) * pad:
        pt = pt[:-pad]
    return pt


def md5_of(path):
    h = hashlib.md5()
    try:
        with open(path, "rb") as f:
            for chunk in iter(lambda: f.read(1 << 20), b""):
                h.update(chunk)
    except OSError:
        return ""
    return h.hexdigest()


# ══════════════════════════════════════════════════════════════
# 2. 落盘
# ══════════════════════════════════════════════════════════════
RE_UNSAFE = re.compile(r'[\\/:*?"<>|\x00-\x1f]')


def safe_filename(name):
    """去掉路径分隔符与控制字符，保留中文与常见符号。"""
    return RE_UNSAFE.sub("_", name).strip() or "unnamed"


def save_file(out_root, rec, data):
    """写入 ``out_root/YYYY-MM/文件名``；同名已存在则不覆盖。

    返回 ``(路径, 说明)``；失败返回 ``(None, 原因)``。
    """
    ts = rec.get("timestamp") or 0
    month = time.strftime("%Y-%m", time.localtime(ts)) if ts else \
        time.strftime("%Y-%m")
    d = os.path.join(out_root, month)
    try:
        os.makedirs(d, exist_ok=True)
    except OSError as e:
        return None, "创建目录失败：%s" % e

    fn = safe_filename(rec.get("文件名") or "unnamed")
    path = os.path.join(d, fn)
    if os.path.exists(path):
        return None, "同名文件已存在，不覆盖：%s" % os.path.basename(path)
    try:
        with open(path, "wb") as f:
            f.write(data)
    except OSError as e:
        return None, "写入失败：%s" % e
    return path, "已写入"


# ══════════════════════════════════════════════════════════════
# 3. 主流程
# ══════════════════════════════════════════════════════════════
def load_unmatched(raw_path, file_root, max_mb):
    """比对导出消息与本地文件，返回未落盘清单。

    复用 :mod:`attachments` 的归一化与三级匹配，保证「未落盘」判定口径
    与台账完全一致——否则会出现台账说已落盘、这里说没落盘的自相矛盾。
    """
    import attachments as A

    with open(raw_path, encoding="utf-8") as f:
        doc = json.load(f)
    msgs = doc.get("messages") or []
    file_msgs = [m for m in msgs if m.get("appmsg_type") == 6]

    files = A.scan_files(file_root) if file_root else []

    out = []
    for m in file_msgs:
        fn, size_txt, ext = A.parse_msg_filename(m.get("content", ""))
        if not fn:
            continue
        core = A.norm_variants(fn)
        hit, _lvl = A.match_file(core, ext, m.get("timestamp"), files)
        if hit:
            continue
        out.append({
            "文件名": fn,
            "扩展名": ext,
            "消息侧大小": size_txt,
            "日期": (m.get("time") or "")[:10],
            "时间": (m.get("time") or "")[11:],
            "报送人": m.get("sender", ""),
            "timestamp": m.get("timestamp"),
            "local_id": m.get("local_id"),
        })
    return out, doc, len(file_msgs)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--raw", required=True, help="wx history 导出的 JSON")
    ap.add_argument("--download", action="store_true",
                    help="尝试从 CDN 下载未落盘文件（默认只报告）")
    ap.add_argument("--max-mb", type=float, default=200.0,
                    help="单个文件下载大小上限 MB（默认 200）")
    ap.add_argument("--out", default="", help="下载落盘根目录（默认微信 msg/file）")
    ap.add_argument("--json", default="", help="把结果另存为 JSON")
    a = ap.parse_args()

    if not os.path.isfile(a.raw):
        print("[✗] 找不到导出文件：%s" % a.raw, file=sys.stderr)
        return 1

    ok, missing = wx_db.deps_ok()
    if not ok:
        print("[✗] 缺少依赖：%s" % "、".join(missing), file=sys.stderr)
        print("    安装：python3 -m pip install %s" % " ".join(missing),
              file=sys.stderr)
        return 2

    # 定位 msg/file
    sys.path.insert(0, HERE)
    import attachments as A
    file_root, acc = A.locate_root()
    if a.out:
        file_root = a.out
    if not file_root:
        print("[✗] 未找到微信 msg/file 目录，可用 --out 或 WX_FILE_ROOT 指定",
              file=sys.stderr)
        return 2
    print("[✓] 落盘目录：%s" % file_root)

    unmatched, doc, n_file_msgs = load_unmatched(a.raw, file_root, a.max_mb)
    username = doc.get("username") or ""
    print("[✓] 导出文件消息 %d 条，其中未落盘 %d 条"
          % (n_file_msgs, len(unmatched)))

    if not unmatched:
        print("[✓] 本期文件全部已落盘，无需下载")
        if a.json:
            json.dump({"未落盘": [], "已下载": []},
                      open(a.json, "w", encoding="utf-8"),
                      ensure_ascii=False, indent=1)
        return 0

    # 用数据库补齐元数据（过期时间、大小、md5）
    db_meta = {}
    with wx_db.DbPool() as pool:
        if not pool.usable:
            print("[!] 数据库不可用（缺密钥或库目录），只输出消息侧信息")
            print("    密钥文件：%s" % wx_db.keys_path())
        elif not username:
            print("[!] 导出 JSON 缺少 username，无法定位会话表")
        else:
            names = pool.contact_names()
            print("[✓] 会话：%s（%s）"
                  % (names.get(username) or username, username))
            rows = pool.file_messages(username)
            if rows is None:
                print("[!] 数据库中找不到该会话表")
            else:
                for r in rows:
                    db_meta[(r["timestamp"], r["文件名"])] = r
                print("[✓] 数据库文件消息 %d 条，已关联元数据" % len(rows))

    now = time.time()
    for x in unmatched:
        m = db_meta.get((x.get("timestamp"), x["文件名"]))
        if m:
            x["大小字节"] = m["大小字节"]
            x["md5"] = m["md5"]
            x["过期时间戳"] = m["过期时间戳"]
            x["剩余天数"] = wx_db.days_left(m["过期时间戳"], now)
            x["cdnurl"] = m["cdnurl"]
            x["aeskey"] = m["aeskey"]
        else:
            x["大小字节"] = 0
            x["md5"] = ""
            x["过期时间戳"] = 0
            x["剩余天数"] = None
            x["cdnurl"] = ""
            x["aeskey"] = ""

    # ── 报告 ──
    print("")
    print("── 未落盘文件 ──")
    for i, x in enumerate(unmatched, 1):
        left = x["剩余天数"]
        if left is None:
            tag = "过期时间未知"
        elif left < 0:
            tag = "已过期 %.1f 天（服务端已删除，无法再下载）" % abs(left)
        elif left < 3:
            tag = "⚠ 仅剩 %.1f 天" % left
        else:
            tag = "剩 %.1f 天" % left
        size = ("%.1f MB" % (x["大小字节"] / 1048576.0)) if x["大小字节"] \
            else (x["消息侧大小"] or "大小未知")
        print("  %d. %s %s  %s  [%s]"
              % (i, x["日期"], x["时间"], x["文件名"][:52], tag))
        print("     报送人 %s · %s · local_id=%s"
              % (x["报送人"] or "—", size, x["local_id"]))

    # ── 下载 ──
    downloaded, failed = [], []
    if a.download:
        print("")
        print("── 尝试下载 ──")
        for x in unmatched:
            left = x["剩余天数"]
            if left is not None and left < 0:
                failed.append((x, "服务端已过期删除"))
                print("  [跳过] %s —— 已过期" % x["文件名"][:44])
                continue
            mb = x["大小字节"] / 1048576.0 if x["大小字节"] else 0
            if mb > a.max_mb:
                failed.append((x, "超过大小上限 %.0f MB" % a.max_mb))
                print("  [跳过] %s —— %.1f MB 超上限" % (x["文件名"][:44], mb))
                continue
            if not x["cdnurl"]:
                failed.append((x, "数据库缺少下载参数"))
                print("  [跳过] %s —— 无下载参数" % x["文件名"][:44])
                continue

            data, note = try_cdn(x)
            if data is None:
                failed.append((x, note))
                print("  [失败] %s —— %s" % (x["文件名"][:44], note))
                continue

            plain = decrypt_payload(data, x["aeskey"])
            if plain is None:
                failed.append((x, "AES 解密失败"))
                print("  [失败] %s —— 解密失败" % x["文件名"][:44])
                continue

            path, note2 = save_file(file_root, x, plain)
            if not path:
                failed.append((x, note2))
                print("  [失败] %s —— %s" % (x["文件名"][:44], note2))
                continue

            got = md5_of(path)
            if x["md5"] and got and got != x["md5"]:
                failed.append((x, "MD5 不符（期望 %s，实得 %s）"
                               % (x["md5"][:8], got[:8])))
                print("  [失败] %s —— MD5 不符" % x["文件名"][:44])
                continue
            downloaded.append((x, path))
            print("  [成功] %s → %s" % (x["文件名"][:44], path))

    # ── 引导 ──
    still = [x for x, _ in failed] if a.download else unmatched
    if still:
        print("")
        print("── 需在微信中手动打开 ──")
        print("  以下文件脚本无法下载（CDN 需登录态票据），请在微信里点开，")
        print("  落盘后重跑台账即可被正常解析：")
        for x in still:
            left = x["剩余天数"]
            urgent = "（⚠ 仅剩 %.1f 天）" % left if (left or 99) < 3 else ""
            print("    · %s %s  %s%s"
                  % (x["日期"], x["时间"], x["文件名"][:50], urgent))

    if a.json:
        json.dump({
            "未落盘": unmatched,
            "已下载": [{"文件名": x["文件名"], "路径": p} for x, p in downloaded],
            "失败": [{"文件名": x["文件名"], "原因": r} for x, r in failed],
        }, open(a.json, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        print("")
        print("结果已保存：%s" % a.json)

    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\n[!] 已中断")
        sys.exit(130)
