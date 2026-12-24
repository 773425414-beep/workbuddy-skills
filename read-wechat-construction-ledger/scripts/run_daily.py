#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""施工台账每日生成总控（macOS / Windows / Linux 通用）。

链路：健康检查 → wx 导出群消息 → parse_daily.py 解析 → build_materials.py 出素材
      → buildxlsx.mjs 调 editor_sdk 生成 xlsx（公式门禁 + AIGC 打标）

用法：
    python3 run_daily.py                    # 用配置文件的 window_days（默认 7）
    python3 run_daily.py --days 30          # 指定滚动窗口
    python3 run_daily.py --config my.json   # 指定配置文件
    python3 run_daily.py --out D:\\台账     # 指定输出目录

退出码：
    0 成功 / 2 数据链路失效或未初始化 / 3 微信未运行 / 4 wx-cli 缺失 / 5 其他异常 / 6 构建失败
"""
import argparse
import datetime
import glob
import json
import os
import shutil
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
HOME = os.path.expanduser("~")
IS_WIN = sys.platform.startswith("win")

DEFAULT_CONFIG = {
    "ledger_title": "施工台账总表",
    "window_days": 7,
    "sources": [],
    # 旧版单源写法（向后兼容）
    "group_remark": "",
    "group_name": "",
    "projects": {},
}


def resolve_sources(cfg):
    """把配置归一化为 sources 列表。

    支持两种写法：
      新版  {"sources": [{"name": "...", "kind": "group", "projects": {...}}]}
      旧版  {"group_remark": "...", "projects": {...}}
    """
    srcs = cfg.get("sources") or []
    if srcs:
        return [{
            "name": s.get("name", ""),
            "kind": s.get("kind", "group"),
            "projects": s.get("projects") or {},
        } for s in srcs if s.get("name")]
    if cfg.get("group_remark"):
        return [{
            "name": cfg["group_remark"],
            "kind": "group",
            "projects": cfg.get("projects") or {},
        }]
    return []


# ── 工具 ──────────────────────────────────────────────────────────────
def log(msg=""):
    print(msg, flush=True)


def run(cmd, env=None, timeout=600, cwd=None):
    """执行命令，返回 (returncode, stdout, stderr)。"""
    try:
        p = subprocess.run(cmd, capture_output=True, text=True,
                           timeout=timeout, env=env, cwd=cwd)
        return p.returncode, p.stdout or "", p.stderr or ""
    except FileNotFoundError:
        return 127, "", "command not found: %s" % cmd[0]
    except subprocess.TimeoutExpired:
        return 124, "", "timeout after %ss" % timeout
    except Exception as e:  # noqa: BLE001
        return 1, "", str(e)


def find_wx():
    env = os.environ.get("WX_BIN")
    if env and os.path.isfile(env):
        return env
    hit = shutil.which("wx")
    if hit:
        return hit
    for c in (os.path.join(HOME, ".local", "bin", "wx"),
              os.path.join(HOME, ".local", "bin", "wx.exe"),
              os.path.join(os.environ.get("LOCALAPPDATA", ""), "wx-cli", "wx.exe")):
        if c and os.path.isfile(c):
            return c
    return None


def find_buildxlsx():
    """动态定位 buildxlsx.mjs（版本号目录会变，取最新一个）。"""
    env = os.environ.get("BUILDXLSX")
    if env and os.path.isfile(env):
        return env
    pat = os.path.join(HOME, ".workbuddy", "plugins", "cache", "workbuddy-builtin",
                       "workbuddy-sheetagent", "*", "skills", "workbuddy-sheet-generation",
                       "scripts", "buildxlsx.mjs")
    hits = sorted(glob.glob(pat))
    return hits[-1] if hits else None


def engine_port():
    pf = os.path.join(HOME, ".workbuddy", "tencent-docs-engine.port")
    if os.path.isfile(pf):
        try:
            with open(pf, encoding="utf-8") as f:
                p = f.read().strip()
            if p.isdigit():
                return int(p)
        except OSError:
            pass
    return 39099


def port_listening(port):
    if IS_WIN:
        rc, out, _ = run(["netstat", "-ano"], timeout=30)
        return rc == 0 and (":%d " % port) in out
    rc, out, _ = run(["lsof", "-nP", "-iTCP:%d" % port, "-sTCP:LISTEN"], timeout=30)
    return rc == 0 and bool(out.strip())


def load_config(path):
    cfg = dict(DEFAULT_CONFIG)
    if path and os.path.isfile(path):
        try:
            with open(path, encoding="utf-8") as f:
                cfg.update(json.load(f))
        except Exception as e:  # noqa: BLE001
            log("[!] 配置文件读取失败（%s），使用默认配置" % e)
    return cfg


# ── 单源处理 ──────────────────────────────────────────────────────────
def safe_name(s):
    """把源名称转为安全文件名片段。"""
    import re as _re
    return _re.sub(r'[\\/:*?"<>|\s]+', "_", s).strip("_")[:40] or "source"


def process_source(idx, total, src, ctx):
    """处理单个数据源。返回 (是否成功, 输出路径或错误说明)。"""
    name = src["name"]
    multi = total > 1
    tag = "%s_%s" % (safe_name(name), ctx["stamp"]) if multi else ctx["stamp"]
    mat = os.path.join(ctx["work"], "materials", tag)
    raw = os.path.join(ctx["rawdir"], "daily_%s.json" % tag)
    out = os.path.join(ctx["outdir"], "施工台账_%s.xlsx" % tag)
    os.makedirs(mat, exist_ok=True)

    log("── [%d/%d] 数据源：%s ──" % (idx, total, name))

    # 导出
    rc, out_s, err_s = run([ctx["wx"], "history", name,
                            "--since", ctx["since"].isoformat(),
                            "--until", ctx["until"].isoformat(),
                            "-n", "20000", "--json"], timeout=900)
    if rc != 0:
        log("[✗] 导出失败（退出码 %d）" % rc)
        log((err_s or out_s).rstrip())
        if "找不到联系人" in (err_s + out_s):
            log("    提示：必须使用 discover_sources.py 列出的名称（备注名优先）")
        return False, "导出失败"
    if not out_s.strip():
        log("[✗] 导出结果为空（该期间此源无消息）")
        return False, "无消息"
    with open(raw, "w", encoding="utf-8") as f:
        f.write(out_s)
    try:
        nmsg = len(json.loads(out_s)["messages"])
    except Exception as e:  # noqa: BLE001
        log("[✗] 导出结果无法解析：%s" % e)
        return False, "解析失败"
    log("[✓] 导出 %d 条消息" % nmsg)

    # 解析
    env = dict(os.environ)
    env["MAT_DIR"] = mat
    env["RAW_JSON"] = raw
    if ctx["config"]:
        env["LEDGER_CONFIG"] = ctx["config"]
    if src.get("projects"):
        env["PROJECTS_JSON"] = json.dumps(src["projects"], ensure_ascii=False)
    rc, out_s, err_s = run([sys.executable, os.path.join(HERE, "build_materials.py")],
                           env=env)
    log(out_s.rstrip())
    if err_s.strip():
        log(err_s.rstrip())
    if rc != 0:
        log("[✗] 解析失败（退出码 %d）" % rc)
        return False, "解析失败"

    # 空数据保护：0 条工序记录时不构建 Excel。
    # spec 的合计行区间由项目数推导，项目数为 0 时会生成 SUM(B8:B7) 这类
    # 倒置区间，引擎算不出结果。
    detail_json = os.path.join(mat, "工序明细.json")
    try:
        with open(detail_json, encoding="utf-8") as f:
            n_detail = len(json.load(f))
    except Exception:  # noqa: BLE001
        n_detail = -1
    if n_detail == 0:
        log("[!] 该数据源在统计期间内没有可归类的施工记录，跳过生成")
        log("    可能原因：期间无结构化日报，或项目关键词未覆盖该源的实际写法")
        return False, "无施工记录"
    if n_detail > 0:
        log("[✓] 工序明细 %d 行" % n_detail)

    # 生成
    env2 = dict(os.environ)
    env2["MAT_DIR"] = mat
    env2["PERIOD"] = "%s ~ %s" % (ctx["since"], ctx["today"])
    env2["GEN_DATE"] = ctx["today"].isoformat()
    env2["LEDGER_TITLE"] = ctx["title"]
    env2["SOURCE_DESC"] = "微信%s「%s」" % (
        "群" if src.get("kind") == "group" else "会话", name)
    rc, out_s, err_s = run([ctx["node"], ctx["buildxlsx"],
                            os.path.join(HERE, "ledger.spec.mjs"), out],
                           env=env2, timeout=900)
    log(out_s.rstrip())
    if err_s.strip():
        log(err_s.rstrip())
    if rc != 0 or not os.path.isfile(out):
        log("[✗] Excel 构建失败（退出码 %d）" % rc)
        return False, "构建失败"
    log("[✓] 已生成 %.0f KB → %s" % (os.path.getsize(out) / 1024.0, out))
    log("")
    return True, out


# ── 主流程 ────────────────────────────────────────────────────────────
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--days", type=int, default=None)
    ap.add_argument("--config", default=os.environ.get("LEDGER_CONFIG", ""))
    ap.add_argument("--out", default="")
    ap.add_argument("--skip-health", action="store_true",
                    help="跳过健康检查（仅调试用）")
    a = ap.parse_args()

    cfg = load_config(a.config)
    sources = resolve_sources(cfg)
    days = a.days or int(cfg.get("window_days") or 7)
    stamp = time.strftime("%Y%m%d_%H%M%S")
    today = datetime.date.today()
    since = today - datetime.timedelta(days=days - 1)
    until = today + datetime.timedelta(days=1)

    outdir = a.out or os.path.join(os.getcwd(), "台账输出")
    # 中间文件跟随输出目录，不写入 Skill 自身目录（保持 Skill 只读、可复用）
    work = os.path.join(outdir, ".work")
    rawdir = os.path.join(work, "raw")
    logf = os.path.join(outdir, "run_%s.log" % stamp)
    for d in (outdir, work, rawdir):
        os.makedirs(d, exist_ok=True)

    class Tee:
        def __init__(self, path):
            self.f = open(path, "w", encoding="utf-8")

        def write(self, s):
            sys.__stdout__.write(s)
            self.f.write(s)
            self.f.flush()

        def flush(self):
            sys.__stdout__.flush()
            self.f.flush()

    sys.stdout = Tee(logf)

    log("════════ 施工台账 · 自动生成 ════════")
    log("平台     : %s" % sys.platform)
    log("统计期间 : %s ~ %s（滚动 %d 天）" % (since, today, days))
    log("数据源   : %d 个" % len(sources))
    for i, s in enumerate(sources, 1):
        log("           %d. [%s] %s" % (i, s.get("kind", "group"), s["name"]))
    log("输出目录 : %s" % outdir)
    log("")

    if not sources:
        log("[✗] 配置中没有任何数据源")
        log("    请先运行向导生成配置：")
        log("      python3 %s" % os.path.join(HERE, "setup_wizard.py"))
        log("    或手工在配置中填写 sources 数组")
        return 5

    # ── 1. 健康检查 ──
    if not a.skip_health:
        log("── 1/4 健康检查 ──")
        rc, out_s, err_s = run([sys.executable, os.path.join(HERE, "check_health.py")])
        log(out_s.rstrip())
        if err_s.strip():
            log(err_s.rstrip())
        if rc != 0:
            log("")
            log("[✗] 健康检查未通过（退出码 %d），已中止台账生成" % rc)
            log("    详细处置建议见上方输出")
            return rc
        log("")
    else:
        log("── 1/4 健康检查（已跳过）──")
        log("")

    # ── 2. 环境确认 ──
    log("── 2/4 环境确认 ──")
    wx = find_wx()
    if not wx:
        log("[✗] 未找到 wx 命令")
        return 4
    buildxlsx = find_buildxlsx()
    if not buildxlsx:
        log("[✗] 未找到 buildxlsx.mjs（WorkBuddy 表格引擎脚本）")
        log("    请确认 WorkBuddy 已安装 workbuddy-sheetagent 插件")
        return 5
    node = shutil.which("node")
    if not node:
        log("[✗] 未找到 node（buildxlsx 需要 Node >= 20.6）")
        return 6
    port = engine_port()
    if not port_listening(port):
        log("[✗] 表格引擎未运行（127.0.0.1:%d）" % port)
        log("    需先启动 WorkBuddy 主进程")
        return 5
    log("[✓] wx          : %s" % wx)
    log("[✓] buildxlsx   : %s" % buildxlsx)
    log("[✓] 表格引擎    : 127.0.0.1:%d" % port)
    log("")

    # ── 3. 逐源处理 ──
    log("── 3/4 逐源生成 ──")
    ctx = {
        "wx": wx, "buildxlsx": buildxlsx, "node": node,
        "stamp": stamp, "since": since, "until": until, "today": today,
        "outdir": outdir, "work": work, "rawdir": rawdir,
        "config": a.config,
        "title": cfg.get("ledger_title") or "施工台账总表",
    }
    ok_list, fail_list = [], []
    for i, src in enumerate(sources, 1):
        ok, res = process_source(i, len(sources), src, ctx)
        (ok_list if ok else fail_list).append((src["name"], res))

    # ── 4. 收尾 ──
    log("── 4/4 收尾 ──")
    cutoff = time.time() - 30 * 86400
    for d, pat in ((rawdir, "daily_*.json"), (outdir, "run_*.log")):
        for f in glob.glob(os.path.join(d, pat)):
            try:
                if os.path.getmtime(f) < cutoff:
                    os.remove(f)
            except OSError:
                pass
    try:
        for d in glob.glob(os.path.join(work, "materials", "*")):
            if os.path.isdir(d) and os.path.getmtime(d) < cutoff:
                shutil.rmtree(d, ignore_errors=True)
    except OSError:
        pass
    log("[✓] 已清理 30 天前的中间文件")
    log("")

    log("════════ 完成 ════════")
    log("成功 %d / %d" % (len(ok_list), len(sources)))
    for name, path in ok_list:
        log("  ✓ %s → %s" % (name, path))
    for name, reason in fail_list:
        log("  ✗ %s → %s" % (name, reason))
    log("日志：%s" % logf)
    if fail_list and not ok_list:
        return 6
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\n[!] 已中断")
        sys.exit(130)
