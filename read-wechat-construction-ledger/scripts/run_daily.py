#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""施工台账每日生成总控（macOS / Windows / Linux 通用）。

链路：健康检查 → wx 导出群消息 → parse_daily.py 解析 → build_materials.py 出素材
      → attachments.py 解析文件附件 → build_xlsx.py（openpyxl 直写）生成 xlsx

Excel 生成走 **openpyxl 直写**（scripts/build_xlsx.py），不依赖 WorkBuddy 内部的
``buildxlsx.mjs`` —— 该脚本在 sheetagent 各版本间反复出现/消失（5.12.3 已移除、
5.13.x 又回来），把它作为唯一入口会让技能随宿主升级而失效。

用法：
    python3 run_daily.py                    # 用配置文件的 window_days（默认 7）
    python3 run_daily.py --days 30          # 指定滚动窗口
    python3 run_daily.py --config my.json   # 指定配置文件
    python3 run_daily.py --out D:\\台账     # 指定输出目录
    python3 run_daily.py --dry-run          # 只导出+解析，输出归类分布，不生成 Excel
    python3 run_daily.py --no-attachments   # 跳过文件附件解析
    python3 run_daily.py --attach-max 100   # 最多解析 100 个附件（默认 40）

退出码：
    0 成功 / 2 密钥失效 / 3 微信未运行 / 4 wx-cli 缺失 / 5 其他异常 / 6 构建失败
"""
import argparse
import datetime
import glob
import json
import os
import shutil
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import _wxio  # noqa: E402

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
    """执行命令，返回 (returncode, stdout, stderr)。

    走 _wxio 的临时文件重定向：Windows 上 wx-daemon 会继承父进程的
    stdout/stderr 管道句柄且长期不关闭，用管道捕获会永久阻塞。
    """
    return _wxio.run(cmd, timeout=timeout, cwd=cwd, env=env)


def find_wx():
    return _wxio.find_wx()


def check_deps():
    """依赖自检（E3）：openpyxl 缺失时给出明确的安装命令，而不是构建阶段才报错。

    返回 ``(是否齐全, 缺失列表, 可选依赖状态)``。

    pypdf / python-docx / xlrd 是**可选依赖**——缺失时只降级（对应格式的附件
    跳过解析、只建索引），不阻断台账生成。openpyxl 是 Excel 直写的唯一硬依赖。
    """
    missing = []
    try:
        import openpyxl  # noqa: F401
    except ImportError:
        missing.append("openpyxl")

    optional = {}
    for mod, label in (("pypdf", "PDF"), ("docx", "Word"), ("xlrd", "Excel97")):
        try:
            __import__(mod)
            optional[label] = True
        except ImportError:
            optional[label] = False
    return (not missing), missing, optional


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

    # ── 文件附件（可选阶段）──
    # 放在 build_materials 之后：需要 RAW_JSON 里的 appmsg_type=6 消息。
    # 失败不阻断主链路——台账主体是工序记录，附件只是增强信息。
    if ctx.get("attachments"):
        log("── 文件附件 ──")
        env_a = dict(os.environ)
        env_a["RAW_JSON"] = raw
        env_a["MAT_DIR"] = mat
        if ctx.get("attach_max"):
            env_a["ATTACH_MAX"] = str(ctx["attach_max"])
        if ctx.get("attach_max_mb"):
            env_a["ATTACH_MAX_MB"] = str(ctx["attach_max_mb"])
        rc, out_s, err_s = run([sys.executable, os.path.join(HERE, "attachments.py")],
                               env=env_a, timeout=900)
        log(out_s.rstrip())
        if err_s.strip():
            log(err_s.rstrip())
        if rc != 0:
            log("[!] 文件附件阶段未成功（退出码 %d），台账继续生成但不含量 attachment 表"
                % rc)
        log("")

        # ── 未落盘文件下载（需用户明确同意）──
        # 默认只报告不下载：下载会往微信 msg/file 写文件，属于对用户数据的
        # 写入行为，必须由用户显式授权（--fetch-files）。
        if ctx.get("fetch_files"):
            log("── 未落盘文件下载 ──")
            cmd = [sys.executable, os.path.join(HERE, "fetch_files.py"),
                   "--raw", raw]
            if ctx.get("fetch_download"):
                cmd.append("--download")
            if ctx.get("fetch_max_mb"):
                cmd += ["--max-mb", str(ctx["fetch_max_mb"])]
            cmd += ["--json", os.path.join(mat, "未落盘文件.json")]
            rc, out_s, err_s = run(cmd, env=dict(os.environ), timeout=900)
            log(out_s.rstrip())
            if err_s.strip():
                log(err_s.rstrip())
            if rc != 0:
                log("[!] 未落盘文件检查未成功（退出码 %d），不影响台账生成" % rc)
            log("")

    # 空数据保护：0 条工序记录时不构建 Excel。
    # 合计行区间由项目数推导，项目数为 0 时会生成 SUM(B8:B7) 这类
    # 倒置区间，引擎算不出结果。
    detail_json = os.path.join(mat, "工序明细.json")
    try:
        with open(detail_json, encoding="utf-8") as f:
            detail_rows = json.load(f)
        n_detail = len(detail_rows)
    except Exception:  # noqa: BLE001
        detail_rows = []
        n_detail = -1
    if n_detail == 0:
        log("[!] 该数据源在统计期间内没有可归类的施工记录，跳过生成")
        log("    可能原因：期间无结构化日报，或项目关键词未覆盖该源的实际写法")
        return False, "无施工记录"
    if n_detail > 0:
        log("[✓] 工序明细 %d 行" % n_detail)

    # ── dry-run：只到解析为止，输出归类分布（调关键词时无需每次跑完整链路）──
    if ctx.get("dry_run"):
        log("[i] dry-run：跳过 Excel 生成，归类分布如下")
        from collections import Counter
        by_proj = Counter(x.get("项目") or "（未归类）" for x in detail_rows)
        by_cat = Counter(x.get("类别") or "" for x in detail_rows)
        total = len(detail_rows)
        log("    按类别：")
        for cat, n in by_cat.most_common():
            log("      %-10s %4d  %5.1f%%" % (cat, n, 100.0 * n / total))
        log("    按项目：")
        for proj, n in by_proj.most_common():
            log("      %-30s %4d  %5.1f%%" % (proj[:30], n, 100.0 * n / total))
        uncls = by_proj.get("（未归类）", 0)
        if uncls:
            log("    ⚠ 未归类 %d 条（%.1f%%）—— 偏高时请补充项目关键词"
                % (uncls, 100.0 * uncls / total))
        log("")
        return True, "dry-run"

    # 生成
    env2 = dict(os.environ)
    env2["MAT_DIR"] = mat
    env2["PERIOD"] = "%s ~ %s" % (ctx["since"], ctx["today"])
    env2["GEN_DATE"] = ctx["today"].isoformat()
    env2["LEDGER_TITLE"] = ctx["title"]
    env2["SOURCE_DESC"] = "微信%s「%s」" % (
        "群" if src.get("kind") == "group" else "会话", name)
    rc, out_s, err_s = run([sys.executable, os.path.join(HERE, "build_xlsx.py"), out],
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
    ap.add_argument("--dry-run", action="store_true",
                    help="只导出+解析，输出归类分布与未归类占比，不生成 Excel")
    ap.add_argument("--no-attachments", action="store_true",
                    help="跳过文件附件解析阶段（只建工序台账）")
    ap.add_argument("--attach-max", type=int, default=None,
                    help="最多解析多少个附件文件（默认 40）")
    ap.add_argument("--attach-max-mb", type=float, default=None,
                    help="单附件大小上限 MB，超限只建索引（默认 80）")
    ap.add_argument("--fetch-files", action="store_true",
                    help="检查未落盘文件并给出过期倒计时（只报告，不下载）")
    ap.add_argument("--fetch-download", action="store_true",
                    help="尝试下载未落盘文件（会往微信 msg/file 写文件，需用户授权）")
    ap.add_argument("--fetch-max-mb", type=float, default=None,
                    help="单个文件下载大小上限 MB（默认 200）")
    a = ap.parse_args()

    # --fetch-download 必须与 --fetch-files 同时给出：下载是对用户数据目录的
    # 写入，单独一个开关容易被误当成「顺便下一下」。
    if a.fetch_download and not a.fetch_files:
        print("[✗] --fetch-download 需与 --fetch-files 一起使用")
        return 5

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
    ok_deps, missing, optional = check_deps()
    if not ok_deps:
        log("[✗] 缺少 Python 依赖：%s" % "、".join(missing))
        log("    安装：%s -m pip install %s"
            % ("python" if IS_WIN else "python3", " ".join(missing)))
        log("    （openpyxl 是 Excel 直写的唯一依赖，无其他重依赖）")
        return 6
    log("[✓] wx          : %s" % wx)
    log("[✓] openpyxl    : 已安装")
    _opt_missing = [k for k, v in optional.items() if not v]
    if _opt_missing:
        log("[i] 附件解析可选依赖缺失：%s —— 对应格式的附件只建索引不解析内容"
            % "、".join(_opt_missing))
        log("    安装：python3 -m pip install pypdf python-docx xlrd")
    else:
        log("[✓] 附件解析    : PDF / Word / Excel97 依赖齐全")
    if a.no_attachments:
        log("[i] 已按 --no-attachments 跳过文件附件阶段")
    if a.fetch_download:
        log("[i] 未落盘文件：尝试下载（会写入微信 msg/file 目录）")
    elif a.fetch_files:
        log("[i] 未落盘文件：只报告过期倒计时，不下载")
    if a.dry_run:
        log("[i] dry-run 模式：只导出+解析，不生成 Excel（附件阶段一并跳过）")
    else:
        # 表格引擎仅用于公式重算（可选）：不可用时 build_xlsx.py 会改用内置计算
        port = engine_port()
        if port_listening(port):
            log("[✓] 表格引擎    : 127.0.0.1:%d（公式重算可用）" % port)
        else:
            log("[i] 表格引擎    : 未运行 —— 公式缓存值改由内置计算补齐（不影响产物）")
    log("")

    # ── 3. 逐源处理 ──
    log("── 3/4 逐源生成 ──")
    ctx = {
        "wx": wx,
        "stamp": stamp, "since": since, "until": until, "today": today,
        "outdir": outdir, "work": work, "rawdir": rawdir,
        "config": a.config,
        "title": cfg.get("ledger_title") or "施工台账总表",
        "dry_run": a.dry_run,
        # dry-run 时跳过附件：调关键词要快，附件解析不影响归类
        "attachments": (not a.no_attachments) and (not a.dry_run),
        "attach_max": a.attach_max,
        "attach_max_mb": a.attach_max_mb,
        "fetch_files": a.fetch_files and (not a.dry_run),
        "fetch_download": a.fetch_download,
        "fetch_max_mb": a.fetch_max_mb,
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
