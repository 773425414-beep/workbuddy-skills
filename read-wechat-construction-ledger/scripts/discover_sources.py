#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""列出可用的数据源（微信群聊 / 联系人），供用户选择。

用途：配置台账前，先让用户看到有哪些群聊或联系人可选。
本脚本只读取会话列表，不读取消息正文。

用法：
    python3 discover_sources.py                    # 全部会话（默认 100 条）
    python3 discover_sources.py --type group       # 只看群聊
    python3 discover_sources.py --type private     # 只看联系人
    python3 discover_sources.py --keyword 施工     # 按名称过滤
    python3 discover_sources.py --verify           # 逐个验证能否导出聊天记录
    python3 discover_sources.py --json             # 机器可读输出

输出字段：
    name        可直接用于 `wx history` 的名称（备注名优先）
    kind        group / private / folded（公众号等折叠会话）
    username    微信内部 ID（仅供识别，不用于导出）
    last_time   最近消息时间
    last_sender 最近发言人
    summary     最近消息摘要（可能含敏感内容，--no-summary 可关闭）
    usable      能否导出（仅 --verify 时有值）
"""
import argparse
import json
import shutil
import subprocess
import sys

FOLDED_TYPES = {"folded"}


def find_wx():
    import os
    env = os.environ.get("WX_BIN")
    if env and os.path.isfile(env):
        return env
    hit = shutil.which("wx")
    if hit:
        return hit
    home = os.path.expanduser("~")
    for c in (os.path.join(home, ".local", "bin", "wx"),
              os.path.join(home, ".local", "bin", "wx.exe"),
              os.path.join(os.environ.get("LOCALAPPDATA", ""), "wx-cli", "wx.exe")):
        if c and os.path.isfile(c):
            return c
    return None


def run(cmd, timeout=120):
    try:
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        return p.returncode, p.stdout or "", p.stderr or ""
    except FileNotFoundError:
        return 127, "", "command not found"
    except subprocess.TimeoutExpired:
        return 124, "", "timeout"
    except Exception as e:  # noqa: BLE001
        return 1, "", str(e)


def list_sessions(wx, limit):
    rc, out, err = run([wx, "sessions", "-n", str(limit), "--json"])
    if rc != 0:
        return None, err or out
    try:
        data = json.loads(out)
    except json.JSONDecodeError as e:
        return None, "JSON 解析失败: %s" % e
    return data.get("sessions", []), None


def verify(wx, name, days=3):
    """验证该名称能否导出聊天记录。"""
    import datetime
    today = datetime.date.today()
    since = (today - datetime.timedelta(days=days)).isoformat()
    until = (today + datetime.timedelta(days=1)).isoformat()
    rc, out, err = run([wx, "history", name, "--since", since,
                        "--until", until, "-n", "1", "--json"], timeout=90)
    if rc != 0:
        return False, (err or out).strip().splitlines()[0] if (err or out).strip() else "导出失败"
    try:
        n = len(json.loads(out).get("messages", []))
    except Exception:  # noqa: BLE001
        return False, "返回内容无法解析"
    return True, "%d 条消息（近 %d 天）" % (n, days)


def main():
    ap = argparse.ArgumentParser(description="列出可用于生成台账的微信群聊 / 联系人")
    ap.add_argument("--type", choices=["all", "group", "private"], default="all")
    ap.add_argument("--keyword", default="", help="按名称过滤（子串匹配）")
    ap.add_argument("--limit", type=int, default=100, help="扫描会话数上限")
    ap.add_argument("--verify", action="store_true", help="逐个验证能否导出（较慢）")
    ap.add_argument("--no-summary", action="store_true", help="不输出消息摘要（避免泄露内容）")
    ap.add_argument("--json", action="store_true", help="输出 JSON")
    a = ap.parse_args()

    wx = find_wx()
    if not wx:
        print("[✗] 未找到 wx 命令，请先安装 wx-cli", file=sys.stderr)
        return 4

    sessions, err = list_sessions(wx, a.limit)
    if sessions is None:
        print("[✗] 读取会话列表失败：%s" % err, file=sys.stderr)
        return 5

    rows = []
    for s in sessions:
        kind = "group" if s.get("is_group") else (
            "folded" if s.get("chat_type") in FOLDED_TYPES else "private")
        if a.type != "all":
            if a.type == "group" and kind != "group":
                continue
            if a.type == "private" and kind != "private":
                continue
        name = s.get("chat") or ""
        if a.keyword and a.keyword not in name:
            continue
        row = {
            "name": name,
            "kind": kind,
            "username": s.get("username", ""),
            "last_time": s.get("time", ""),
            "last_sender": s.get("last_sender", ""),
            "unread": s.get("unread", 0),
        }
        if not a.no_summary:
            row["summary"] = (s.get("summary") or "")[:60]
        rows.append(row)

    if a.verify:
        for r in rows:
            ok, detail = verify(wx, r["name"])
            r["usable"] = ok
            r["verify_detail"] = detail

    if a.json:
        print(json.dumps({"total": len(rows), "sources": rows},
                         ensure_ascii=False, indent=2))
        return 0

    if not rows:
        print("未找到符合条件的会话")
        return 0

    groups = [r for r in rows if r["kind"] == "group"]
    privates = [r for r in rows if r["kind"] == "private"]
    folded = [r for r in rows if r["kind"] == "folded"]

    def dump(title, items):
        if not items:
            return
        print("── %s（%d 个）──" % (title, len(items)))
        for i, r in enumerate(items, 1):
            line = "  %2d. %-30s %s" % (i, r["name"][:30], r["last_time"])
            if a.verify:
                line += "  %s" % ("✓ " + r["verify_detail"] if r["usable"]
                                 else "✗ " + r["verify_detail"])
            print(line)
            if not a.no_summary and r.get("summary"):
                print("      %s" % r["summary"])
        print()

    print("共 %d 个会话（群聊 %d / 联系人 %d / 折叠 %d）"
          % (len(rows), len(groups), len(privates), len(folded)))
    print()
    dump("群聊", groups)
    dump("联系人", privates)
    dump("折叠会话（公众号等，通常不用于台账）", folded)

    if not a.verify:
        print("提示：加 --verify 可逐个验证能否导出聊天记录")
    print("提示：配置时把上方的**名称**原样填入 sources[].name")
    return 0


if __name__ == "__main__":
    sys.exit(main())
