#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""交互式配置向导：引导用户选择数据源、确认项目清单，生成 ledger.config.json。

用法：
    python3 setup_wizard.py                    # 生成到当前目录
    python3 setup_wizard.py --out ./config     # 指定输出目录
    python3 setup_wizard.py --non-interactive  # 只列候选源，不写配置

向导会依次询问：
    1. 从哪些群聊 / 联系人提取聊天记录（可多选）
    2. 每个数据源包含哪些项目（自动识别候选 + 人工确认）
    3. 台账标题与统计窗口天数

非交互环境（无 stdin）下会中止并提示应由 AI 助手代为提问收集。
"""
import argparse
import json
import os
import subprocess
import sys

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

import discover_sources as ds          # noqa: E402
import suggest_projects as sp          # noqa: E402


def ask(prompt, default=""):
    """询问并返回用户输入；EOF 时抛 SystemExit。"""
    tip = " [%s]" % default if default else ""
    try:
        v = input("%s%s: " % (prompt, tip)).strip()
    except EOFError:
        print()
        print("[!] 检测到非交互环境（无 stdin）。")
        print("    向导需要交互输入。请改用以下方式之一：")
        print("    ① 在真实终端里运行本脚本")
        print("    ② 让 AI 助手按 SKILL.md 的「必须向用户确认的信息」逐项提问，")
        print("       然后由助手直接写出 ledger.config.json")
        raise SystemExit(3)
    return v or default


def ask_multi(prompt, options, max_n=None):
    """让用户从编号列表中多选。返回选中的名称列表。

    必须明确输入编号：回车不做任何默认选择（源数量可能上百，
    「回车=全选」会误选全部数据源）。
    """
    if not options:
        return []
    print()
    for i, o in enumerate(options, 1):
        print("  %2d. %s" % (i, o))
    print()
    while True:
        raw = ask("%s（输入编号，逗号分隔；q 取消）" % prompt, "")
        if raw.lower() == "q":
            return []
        if not raw:
            print("    [!] 请明确输入编号，多个用逗号分隔（回车不会全选）")
            continue
        picks = []
        bad = False
        for tok in raw.replace("，", ",").split(","):
            tok = tok.strip()
            if not tok:
                continue
            if not tok.isdigit() or not (1 <= int(tok) <= len(options)):
                print("    [!] 无效编号：%s（有效范围 1~%d）" % (tok, len(options)))
                bad = True
                break
            picks.append(options[int(tok) - 1])
        if bad:
            continue
        if max_n and len(picks) > max_n:
            print("    [!] 最多选 %d 个" % max_n)
            continue
        # 去重保序
        seen, out = set(), []
        for p in picks:
            if p not in seen:
                seen.add(p)
                out.append(p)
        return out


def main():
    ap = argparse.ArgumentParser(description="施工台账配置向导")
    ap.add_argument("--out", default=".", help="配置文件输出目录")
    ap.add_argument("--non-interactive", action="store_true",
                    help="只列候选源，不写配置")
    ap.add_argument("--scan-days", type=int, default=30,
                    help="自动识别项目时扫描的天数")
    a = ap.parse_args()

    wx = ds.find_wx()
    if not wx:
        print("[✗] 未找到 wx 命令，请先安装 wx-cli")
        return 4

    print("════════ 施工台账 · 配置向导 ════════")
    print()

    # ── 1. 列候选源 ──
    print("── 第 1 步：选择数据源 ──")
    sessions, err = ds.list_sessions(wx, 200)
    if sessions is None:
        print("[✗] 读取会话列表失败：%s" % err)
        return 5

    rows = []
    for s in sessions:
        kind = "group" if s.get("is_group") else (
            "folded" if s.get("chat_type") == "folded" else "private")
        if kind == "folded":
            continue      # 公众号等折叠会话不用于台账
        rows.append({
            "name": s.get("chat") or "",
            "kind": kind,
            "last_time": s.get("time", ""),
        })
    if not rows:
        print("[✗] 未找到可用会话（微信是否已登录？）")
        return 5

    groups = [r for r in rows if r["kind"] == "group"]
    privates = [r for r in rows if r["kind"] == "private"]
    print("发现群聊 %d 个、联系人 %d 个" % (len(groups), len(privates)))

    labels = ["[群] %s（最近 %s）" % (r["name"], r["last_time"]) for r in groups] + \
             ["[联系人] %s（最近 %s）" % (r["name"], r["last_time"]) for r in privates]
    allrows = groups + privates

    if a.non_interactive:
        print()
        print("候选数据源（把名称填入配置 sources[].name）：")
        for lb in labels:
            print("  %s" % lb)
        print()
        print("下一步：对每个源运行 suggest_projects.py 识别候选项目：")
        print("  python3 %s <源名称> --days %d" % (os.path.join(HERE, "suggest_projects.py"), a.scan_days))
        return 0

    picked_labels = ask_multi("要提取哪些群聊或联系人的聊天记录", labels, max_n=10)
    if not picked_labels:
        print("[!] 未选择任何数据源，已取消")
        return 1

    chosen = []
    for lb in picked_labels:
        idx = labels.index(lb)
        chosen.append(allrows[idx])

    # ── 2. 验证可用性 ──
    print()
    print("── 第 2 步：验证数据源可导出 ──")
    usable = []
    for r in chosen:
        ok, detail = ds.verify(wx, r["name"])
        print("  %s %-28s %s" % ("✓" if ok else "✗", r["name"], detail))
        if ok:
            usable.append(r)
        else:
            print("      提示：到微信里给该群/联系人设置备注名后重试")
    if not usable:
        print("[✗] 所选数据源均无法导出，请先在微信里设置备注名")
        return 5

    # ── 3. 逐源确认项目清单 ──
    print()
    print("── 第 3 步：确认项目清单 ──")
    sources = []
    for r in usable:
        print()
        print("数据源：%s" % r["name"])
        msgs, err = sp.fetch(wx, r["name"], a.scan_days)
        if msgs is None:
            print("  [!] 读取消息失败：%s" % err)
            print("      将跳过项目自动识别，可稍后手工补充")
            sources.append({"name": r["name"], "kind": r["kind"], "projects": {}})
            continue

        cand, n_report = sp.extract(msgs)
        rank = {"high": 0, "mid": 1, "low": 2}
        ordered = sorted(cand.items(),
                         key=lambda kv: (rank[kv[1]["confidence"]], -kv[1]["count"]))[:20]
        print("  近 %d 天 %d 条消息，结构化日报 %d 条"
              % (a.scan_days, len(msgs), n_report))

        if not ordered:
            print("  [!] 未识别到候选项目名，需手工填写")
            projects = {}
        else:
            lab = {"high": "高", "mid": "中", "low": "低"}
            print("  候选项目名（高=段落标题，中=日报首行，低=正文短语需甄别）：")
            opts = []
            for name, v in ordered:
                frag = "（可能是「%s」的片段）" % v["fragment_of"][0] if v.get("fragment_of") else ""
                opts.append("[%s] %s  %d 次%s" % (lab[v["confidence"]], name, v["count"], frag))
            picked = ask_multi("  采用哪些项目", opts)
            projects = {}
            for pk in picked:
                oi = opts.index(pk)
                name, v = ordered[oi]
                # 关键词：项目名本身 + 若有片段父项则补上
                kws = [name]
                projects[name] = kws
            print("  已选 %d 个项目" % len(projects))

        extra = ask("  补充手工项目（格式：项目名|关键词1,关键词2；多个用分号分隔；回车跳过）", "")
        if extra:
            for item in extra.replace("；", ";").split(";"):
                item = item.strip()
                if not item or "|" not in item:
                    continue
                pname, kws = item.split("|", 1)
                projects[pname.strip()] = [k.strip() for k in kws.replace("，", ",").split(",") if k.strip()]
            print("  补充后共 %d 个项目" % len(projects))

        sources.append({"name": r["name"], "kind": r["kind"], "projects": projects})

    # ── 4. 台账标题与窗口 ──
    print()
    print("── 第 4 步：台账标题与统计窗口 ──")
    title = ask("台账标题", "施工台账总表")
    days = ask("统计窗口天数（滚动）", "7")
    try:
        days = max(1, int(days))
    except ValueError:
        days = 7

    cfg = {
        "ledger_title": title,
        "window_days": days,
        "sources": sources,
    }

    outdir = a.out
    os.makedirs(outdir, exist_ok=True)
    path = os.path.join(outdir, "ledger.config.json")
    with open(path, "w", encoding="utf-8") as f:
        json.dump(cfg, f, ensure_ascii=False, indent=2)

    print()
    print("════════ 配置已生成 ════════")
    print("路径：%s" % path)
    print("数据源 %d 个：" % len(sources))
    for s in sources:
        print("  - %s（%d 个项目）" % (s["name"], len(s["projects"])))
    print()
    print("下一步试跑：")
    print("  python3 %s --config %s --out ./台账输出"
          % (os.path.join(HERE, "run_daily.py"), path))
    return 0


if __name__ == "__main__":
    sys.exit(main())
