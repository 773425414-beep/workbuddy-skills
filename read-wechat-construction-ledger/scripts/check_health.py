#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""微信数据链路健康检查（macOS / Windows / Linux 通用）。

用途：每日台账生成前的前置检查。检测微信版本、进程、wx-cli 初始化状态与数据链路，
异常时给出明确的处置建议（重装微信 / 重新初始化）。

安全说明：
    本脚本为**只读检查**——只调用 `wx doctor` 读取状态，不读取任何聊天内容，
    不读取 wx-cli 的内部数据文件，不发起任何网络请求，不修改任何微信文件。

退出码：
    0  健康，可继续生成台账
    2  数据链路失效或未初始化 —— 需按 wx-cli 官方文档重新初始化
    3  微信未运行或未登录 —— 需先启动并登录微信
    4  wx-cli 未安装或环境异常
    5  数据库目录不可访问

用法：
    python3 check_health.py              # 人类可读报告
    python3 check_health.py --json       # 机器可读 JSON
    python3 check_health.py --update-baseline   # 把当前版本记为基线
"""
import json
import os
import re
import shutil
import subprocess
import sys
import time

IS_WIN = sys.platform.startswith("win")
IS_MAC = sys.platform == "darwin"

HOME = os.path.expanduser("~")
CLI_DIR = os.path.join(HOME, ".wx-cli")
BASELINE_FILE = os.path.join(CLI_DIR, "ledger_baseline.json")

# 微信进程名（wx-cli 源码 src/config.rs default_wechat_process）
PROC_NAME = "Weixin.exe" if IS_WIN else ("WeChat" if IS_MAC else "wechat")


def run(cmd, timeout=60):
    """执行命令，返回 (returncode, stdout, stderr)。命令不存在时返回 (127,'',msg)。"""
    try:
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=timeout)
        return p.returncode, p.stdout, p.stderr
    except FileNotFoundError:
        return 127, "", "command not found: %s" % cmd[0]
    except subprocess.TimeoutExpired:
        return 124, "", "timeout after %ss" % timeout
    except Exception as e:  # noqa: BLE001
        return 1, "", str(e)


# ── 1. wx 命令 ────────────────────────────────────────────────────────
def find_wx():
    """定位 wx 可执行文件。"""
    env = os.environ.get("WX_BIN")
    if env and os.path.isfile(env):
        return env
    hit = shutil.which("wx")
    if hit:
        return hit
    for cand in (
        os.path.join(HOME, ".local", "bin", "wx"),
        os.path.join(HOME, ".local", "bin", "wx.exe"),
        os.path.join(os.environ.get("LOCALAPPDATA", ""), "wx-cli", "wx.exe"),
    ):
        if cand and os.path.isfile(cand):
            return cand
    return None


# ── 2. 微信版本 ───────────────────────────────────────────────────────
def wechat_version():
    """返回 (版本号, build, 来源说明)，取不到返回 (None, None, 原因)。"""
    if IS_MAC:
        plist = "/Applications/WeChat.app/Contents/Info.plist"
        if not os.path.isfile(plist):
            return None, None, "未找到 %s" % plist
        ver = build = None
        for key, slot in (("CFBundleShortVersionString", "v"), ("CFBundleVersion", "b")):
            rc, out, _ = run(["defaults", "read", plist, key], timeout=15)
            if rc == 0 and out.strip():
                if slot == "v":
                    ver = out.strip()
                else:
                    build = out.strip()
        if ver:
            return ver, build, "Info.plist"
        return None, None, "defaults read 失败"

    if IS_WIN:
        # 常见安装位置 + 注册表兜底
        cands = []
        for base in (
            os.environ.get("ProgramFiles", r"C:\Program Files"),
            os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
            os.path.join(os.environ.get("LOCALAPPDATA", ""), "Tencent", "Weixin"),
        ):
            if base:
                cands.append(os.path.join(base, "Tencent", "Weixin", "Weixin.exe"))
                cands.append(os.path.join(base, "Weixin", "Weixin.exe"))
        for exe in cands:
            if os.path.isfile(exe):
                ps = (
                    "$f=(Get-Item -LiteralPath '%s').VersionInfo;"
                    "Write-Output ($f.FileVersion);Write-Output ($f.ProductVersion)"
                ) % exe.replace("'", "''")
                rc, out, _ = run(["powershell", "-NoProfile", "-Command", ps], timeout=30)
                if rc == 0:
                    lines = [x.strip() for x in out.splitlines() if x.strip()]
                    if lines:
                        return lines[0], (lines[1] if len(lines) > 1 else None), exe
        return None, None, "未找到 Weixin.exe（可能安装在非默认路径）"

    return None, None, "当前平台不适用"


# ── 3. 微信进程 ───────────────────────────────────────────────────────
def wechat_running():
    if IS_WIN:
        rc, out, _ = run(["tasklist", "/FI", "IMAGENAME eq Weixin.exe", "/NH"], timeout=30)
        return rc == 0 and "Weixin.exe" in out
    rc, out, _ = run(["pgrep", "-x", PROC_NAME], timeout=15)
    if rc == 0 and out.strip():
        return True
    # 兜底：部分环境进程名带路径后缀
    rc, out, _ = run(["pgrep", "-f", "/Applications/WeChat.app/Contents/MacOS/WeChat"], timeout=15)
    return rc == 0 and bool(out.strip())


# ── 4. wx-cli 初始化状态 ──────────────────────────────────────────────
def state_info():
    """返回 dict：initialized / mtime。

    安全约束：本函数**只读取目录元数据**（os.stat），不打开、不读取任何文件内容。
    数据链路是否可用完全以 `wx doctor` 的校验结果为准。
    """
    info = {"initialized": False, "mtime": None}
    if not os.path.isdir(CLI_DIR):
        return info
    info["initialized"] = True
    try:
        st = os.stat(CLI_DIR)
        info["mtime"] = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(st.st_mtime))
    except OSError:
        pass
    return info


# ── 5. wx doctor ─────────────────────────────────────────────────────
def doctor(wx):
    """调用 `wx doctor`，把逐项结果解析为通用列表。

    不硬编码具体检查项名称（第三方工具的输出文案可能随版本变化），
    只按行首的 ✓ / ✗ 标记归类，兼容性更好。
    """
    rc, out, err = run([wx, "doctor"], timeout=120)
    text = (out or "") + (err or "")
    res = {"returncode": rc, "ok": "全部检查通过" in text, "raw": text, "items": []}
    for m in re.finditer(r"^\s*([✓✗×x])\s*(.+?)\s*$", text, re.M):
        res["items"].append({"ok": m.group(1) == "✓", "label": m.group(2)})
    res["link_broken"] = bool(
        re.search(r"file is not a database|Error code 26", text, re.I)
    )
    return res


# ── 6. 基线 ───────────────────────────────────────────────────────────
def load_baseline():
    if os.path.isfile(BASELINE_FILE):
        try:
            with open(BASELINE_FILE, encoding="utf-8") as f:
                return json.load(f)
        except Exception:  # noqa: BLE001
            return {}
    return {}


def save_baseline(ver, build):
    os.makedirs(CLI_DIR, exist_ok=True)
    with open(BASELINE_FILE, "w", encoding="utf-8") as f:
        json.dump(
            {"version": ver, "build": build, "recorded_at": time.strftime("%Y-%m-%d %H:%M:%S")},
            f, ensure_ascii=False, indent=2,
        )


# ── 主流程 ────────────────────────────────────────────────────────────
def main():
    as_json = "--json" in sys.argv
    upd = "--update-baseline" in sys.argv

    R = {"platform": sys.platform, "checks": {}, "problems": [], "warnings": [], "advice": []}

    wx = find_wx()
    R["checks"]["wx"] = {"path": wx, "ok": bool(wx)}
    if not wx:
        R["problems"].append("wx-cli 未安装")
        R["advice"].append(
            "安装 wx-cli：macOS/Linux 见 references/setup-macos.md，"
            "Windows 见 references/setup-windows.md"
        )
        return finish(R, 4, as_json)

    ver, build, src = wechat_version()
    R["checks"]["version"] = {"version": ver, "build": build, "source": src, "ok": bool(ver)}
    if not ver:
        R["problems"].append("无法读取微信版本（%s）" % src)

    running = wechat_running()
    R["checks"]["process"] = {"name": PROC_NAME, "running": running}
    if not running:
        R["problems"].append("微信未运行或未登录")
        R["advice"].append("请先启动微信并完成登录，再重跑台账任务")

    kinfo = state_info()
    R["checks"]["state"] = kinfo
    if not kinfo["initialized"]:
        R["problems"].append("wx-cli 尚未初始化：未找到配置目录 %s" % CLI_DIR)
        R["advice"].append("需先完成 wx-cli 初始化：请按 wx-cli 官方文档执行初始化命令")

    doc = doctor(wx)
    R["checks"]["doctor"] = doc
    if doc.get("link_broken"):
        R["problems"].append("数据库状态校验未通过 —— 微信可能已重装或大版本更新")
        R["advice"].append(
            "处置：① 确认微信可正常登录；② 按 wx-cli 官方文档重新执行初始化；"
            "③ 若微信本身异常，先重装微信再初始化"
        )
    elif not doc["ok"]:
        R["problems"].append("wx doctor 未通过")
        R["advice"].append("查看 wx doctor 明细，按其提示补齐缺失项")

    # 版本基线对比
    base = load_baseline()
    if ver:
        if upd or not base:
            save_baseline(ver, build)
            R["checks"]["baseline"] = {"action": "updated", "version": ver, "build": build}
        elif base.get("version") != ver or (build and base.get("build") != build):
            R["checks"]["baseline"] = {
                "action": "changed",
                "baseline": "%s (%s)" % (base.get("version"), base.get("build")),
                "current": "%s (%s)" % (ver, build),
            }
            # 版本变更本身不阻断：小版本更新未必影响数据链路。
            # 链路是否真的失效以 wx doctor 的校验结果为准。
            R["warnings"].append(
                "微信版本已变更：%s → %s" % (base.get("version"), ver)
            )
            R["advice"].append(
                "版本已变更，请留意：微信大版本更新后可能需要重新初始化 wx-cli。"
                "若下方 wx doctor 未通过，请按官方文档重新初始化；"
                "若更新后微信本身异常（闪退/无法登录），建议先重装微信"
            )
        else:
            R["checks"]["baseline"] = {"action": "match", "version": ver}

    # 判定退出码
    if doc.get("link_broken") or not kinfo["initialized"]:
        code = 2
    elif not running:
        code = 3
    elif R["problems"]:
        code = 5
    else:
        code = 0

    return finish(R, code, as_json)


def finish(R, code, as_json):
    R["exit_code"] = code
    R["healthy"] = code == 0
    if as_json:
        print(json.dumps(R, ensure_ascii=False, indent=2))
        return code

    c = R["checks"]
    print("════ 微信数据链路健康检查 ════")
    print("平台      : %s" % R["platform"])
    print("wx 命令   : %s" % (c.get("wx", {}).get("path") or "未找到"))
    v = c.get("version", {})
    print("微信版本  : %s (build %s)" % (v.get("version") or "未知", v.get("build") or "—"))
    b = c.get("baseline", {})
    if b.get("action") == "changed":
        print("版本基线  : ⚠ 已变更 %s → %s" % (b["baseline"], b["current"]))
    elif b.get("action") == "match":
        print("版本基线  : ✓ 与基线一致")
    elif b.get("action") == "updated":
        print("版本基线  : 已更新为当前版本")
    p = c.get("process", {})
    print("微信进程  : %s" % ("运行中" if p.get("running") else "✗ 未运行"))
    k = c.get("state", {})
    print("wx-cli 状态: %s" % (
        "已初始化（配置目录更新于 %s）" % k.get("mtime")
        if k.get("initialized") else "✗ 未初始化"))
    d = c.get("doctor", {})
    print("wx doctor : %s" % ("✓ 通过" if d.get("ok") else "✗ 未通过"))
    for it in d.get("items", []):
        print("            %s %s" % ("✓" if it["ok"] else "✗", it["label"]))
    print()
    if R["warnings"]:
        print("── 警告 ──")
        for i, x in enumerate(R["warnings"], 1):
            print("  %d. %s" % (i, x))
        print()
    if R["problems"]:
        print("── 发现问题 ──")
        for i, x in enumerate(R["problems"], 1):
            print("  %d. %s" % (i, x))
        print()
    if R["advice"]:
        print("── 处置建议 ──")
        for i, x in enumerate(R["advice"], 1):
            print("  %d. %s" % (i, x))
        print()
    if R["problems"]:
        print("结论：✗ 链路异常（退出码 %d），已中止台账生成" % code)
    elif R["warnings"]:
        print("结论：✓ 链路健康（有警告，见上），可生成台账")
    else:
        print("结论：✓ 链路健康，可生成台账")
    return code


if __name__ == "__main__":
    sys.exit(main())
