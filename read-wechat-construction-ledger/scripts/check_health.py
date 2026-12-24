#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""微信数据链路健康检查（macOS / Windows / Linux 通用）。

用途：每日台账生成前的前置检查。检测微信版本、进程、密钥文件与 wx 链路，
异常时给出明确的处置建议（重装微信 / 重跑取钥脚本）。

退出码：
    0  健康，可继续生成台账
    2  密钥失效或缺失 —— 需重跑取钥（微信可能已重装或大版本更新）
    3  微信未运行或未登录 —— 需先启动并登录微信
    4  wx-cli 未安装、版本过旧或环境异常
    5  数据库目录不可访问

判定口径
--------
- **版本读不到只报警告，不阻断**。微信装在非默认路径（如 `D:\\微信\\Weixin`）时
  探测会失败，但链路本身可能完全健康；SKILL.md 已写明「版本变更只报警告不阻断」，
  这里必须与之一致，否则会产生「链路异常」的误判。
- **wx doctor 按关键项结构化判定**，不依赖「全部检查通过」整串文本。daemon 空闲
  退出是正常现象（任意查询都会自动拉起），其状态项只作信息展示。

用法：
    python3 check_health.py              # 人类可读报告
    python3 check_health.py --json       # 机器可读 JSON
    python3 check_health.py --update-baseline   # 把当前版本记为基线
"""
import json
import os
import re
import subprocess
import sys
import time

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import _wxio  # noqa: E402

IS_WIN = sys.platform.startswith("win")
IS_MAC = sys.platform == "darwin"

HOME = os.path.expanduser("~")
CLI_DIR = os.path.join(HOME, ".wx-cli")
KEYS_FILE = os.path.join(CLI_DIR, "all_keys.json")
BASELINE_FILE = os.path.join(CLI_DIR, "ledger_baseline.json")

# 微信进程名（wx-cli 源码 src/config.rs default_wechat_process）
PROC_NAME = "Weixin.exe" if IS_WIN else ("WeChat" if IS_MAC else "wechat")

# wx-cli 必需子命令：缺任何一个都说明装的是过旧或非官方镜像
REQUIRED_CMDS = ("doctor", "key", "history", "sessions")
# 最低可用版本（低于此版本的镜像缺 doctor / key 子命令）
MIN_WX_VERSION = (0, 6, 0)


def run(cmd, timeout=60):
    """执行命令，返回 (returncode, stdout, stderr)。

    走 _wxio 的临时文件重定向，避免 Windows 上 wx-daemon 继承管道句柄
    导致 capture_output 永久挂起。
    """
    return _wxio.run(cmd, timeout=timeout)


# ── 1. wx 命令 ────────────────────────────────────────────────────────
def find_wx():
    """定位 wx 可执行文件。"""
    return _wxio.find_wx()


# ── 2. 微信版本 ───────────────────────────────────────────────────────
def _win_exe_from_process():
    """从运行中的进程反查 Weixin.exe 路径（Base64 传回，规避中文路径编码问题）。

    微信装在非默认路径（如 ``D:\\微信\\Weixin``）时，静态探测找不到，但进程一定在。
    直接把中文路径经 stdout 传回会因 PowerShell 按 GBK 输出、subprocess 按 UTF-8
    解码而抛 ``UnicodeDecodeError``，故用 Base64（纯 ASCII）跨编码安全。
    """
    ps = (
        "$p = Get-Process -Name Weixin -ErrorAction SilentlyContinue | "
        "Select-Object -First 1; "
        "if ($p) { $b = [System.Text.Encoding]::UTF8.GetBytes($p.Path); "
        "[Convert]::ToBase64String($b) }"
    )
    rc, out, _ = run(["powershell", "-NoProfile", "-Command", ps], timeout=30)
    if rc != 0 or not out.strip():
        return None
    try:
        import base64
        path = base64.b64decode(out.strip().splitlines()[0]).decode("utf-8")
    except Exception:  # noqa: BLE001
        return None
    return path if path and os.path.isfile(path) else None


def _win_version_of(exe):
    """读取指定 exe 的文件版本，返回 (版本, build, 来源)；失败返回 (None,None,None)。"""
    ps = (
        "$f=(Get-Item -LiteralPath '%s').VersionInfo;"
        "Write-Output ($f.FileVersion);Write-Output ($f.ProductVersion)"
    ) % exe.replace("'", "''")
    rc, out, _ = run(["powershell", "-NoProfile", "-Command", ps], timeout=30)
    if rc != 0:
        return None, None, None
    lines = [x.strip() for x in out.splitlines() if x.strip()]
    if not lines:
        return None, None, None
    return lines[0], (lines[1] if len(lines) > 1 else None), exe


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
        # ① 常见安装位置
        cands = []
        for base in (
            os.environ.get("ProgramFiles", r"C:\Program Files"),
            os.environ.get("ProgramFiles(x86)", r"C:\Program Files (x86)"),
            os.environ.get("LOCALAPPDATA", ""),
        ):
            if base:
                cands.append(os.path.join(base, "Tencent", "Weixin", "Weixin.exe"))
                cands.append(os.path.join(base, "Weixin", "Weixin.exe"))
        for exe in cands:
            if os.path.isfile(exe):
                ver, build, src = _win_version_of(exe)
                if ver:
                    return ver, build, src
        # ② 兜底：从运行中进程反查路径（微信装在非默认路径时）
        exe = _win_exe_from_process()
        if exe:
            ver, build, src = _win_version_of(exe)
            if ver:
                return ver, build, src + "（进程反查）"
        return None, None, "未找到 Weixin.exe（可能安装在非默认路径，且微信未运行）"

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


# ── 4. 密钥文件 ───────────────────────────────────────────────────────
def keys_info():
    """返回 dict：exists / count / mtime / age_days / dbs。"""
    info = {"exists": False, "count": 0, "mtime": None, "age_days": None, "dbs": []}
    if not os.path.isfile(KEYS_FILE):
        return info
    info["exists"] = True
    try:
        st = os.stat(KEYS_FILE)
        info["mtime"] = time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(st.st_mtime))
        info["age_days"] = round((time.time() - st.st_mtime) / 86400.0, 1)
    except OSError:
        pass
    try:
        with open(KEYS_FILE, encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(data, dict):
            keys = data.get("keys", data)
            if isinstance(keys, dict):
                info["dbs"] = sorted(keys.keys())
            elif isinstance(keys, list):
                info["dbs"] = [k.get("db_name", "?") for k in keys if isinstance(k, dict)]
        elif isinstance(data, list):
            info["dbs"] = [k.get("db_name", "?") for k in data if isinstance(k, dict)]
        info["count"] = len(info["dbs"])
    except Exception as e:  # noqa: BLE001
        info["error"] = "解析失败: %s" % e
    return info


# ── 5. wx doctor ─────────────────────────────────────────────────────
# 判定只看这三项；daemon 状态只作信息展示（空闲退出会显示「未运行」，属正常现象，
# 任意查询都会自动拉起，若计入判定会导致间歇性误报）。
DOCTOR_KEYS = (
    ("数据库密钥", "keys"),
    ("关键分片密钥", "shards"),
    ("SQLCipher 在线打开", "sqlcipher"),
)


def doctor(wx):
    """调用 ``wx doctor``，按关键项结构化判定。

    不依赖「全部检查通过」这整串文本：第三方镜像的输出文案会随版本变化，
    且 daemon 空闲退出时该项显示 ✗ 会让整串判定失败。
    """
    rc, out, err = run([wx, "doctor"], timeout=120)
    text = (out or "") + (err or "")
    res = {"returncode": rc, "raw": text, "items": []}

    # 通用解析：逐行按 ✓/✗ 标记归类，不硬编码检查项名称
    for m in re.finditer(r"^\s*([✓✗×x])\s*(.+?)\s*$", text, re.M):
        res["items"].append({"ok": m.group(1) == "✓", "label": m.group(2)})

    for label, key in DOCTOR_KEYS:
        m = re.search(r"^\s*([✓✗×x])\s*%s\s*(.*)$" % re.escape(label), text, re.M)
        if m:
            res[key] = {"ok": m.group(1) == "✓", "detail": m.group(2).strip()}

    # 关键项齐全时以其为准；一项都没解析到（文案不匹配）才回退整串判定
    judged = [v["ok"] for k, v in res.items() if k in ("keys", "shards", "sqlcipher")]
    if judged:
        res["ok"] = all(judged)
        res["judged_by"] = "关键项"
    else:
        res["ok"] = "全部检查通过" in text
        res["judged_by"] = "整串文本（未解析到关键项）"

    res["mismatch"] = bool(
        re.search(r"密钥不匹配|file is not a database|Error code 26", text, re.I)
    )
    # daemon 项单独记录，便于展示但不参与判定
    dm = re.search(r"^\s*([✓✗×x])\s*daemon\s*(.*)$", text, re.M | re.I)
    res["daemon"] = {"ok": dm.group(1) == "✓", "detail": dm.group(2).strip()} if dm else None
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

    # ── 命令集与版本探测 ──
    # 旧版/非官方镜像可能没有 doctor / key 子命令，若不先探测就会把「版本过旧」
    # 笼统报成「wx doctor 未通过」，让用户去排查密钥这个错误方向。
    ver_wx = _wxio.wx_version(wx)
    cmds, _help = _wxio.probe_commands(wx)
    missing = [c for c in REQUIRED_CMDS if cmds is not None and c not in cmds]
    vt = _wxio.version_tuple(ver_wx)
    too_old = vt is not None and vt < MIN_WX_VERSION
    R["checks"]["wx_cli"] = {
        "version": ver_wx, "commands": sorted(cmds) if cmds else None,
        "missing_commands": missing, "too_old": too_old,
        "min_version": ".".join(str(x) for x in MIN_WX_VERSION),
    }
    if missing or too_old:
        detail = []
        if missing:
            detail.append("缺少子命令 %s" % "、".join(missing))
        if too_old:
            detail.append("版本 %s 低于最低要求 %s"
                          % (ver_wx, ".".join(str(x) for x in MIN_WX_VERSION)))
        R["problems"].append("wx-cli 版本过旧或非官方镜像（%s）" % "；".join(detail))
        R["advice"].append(
            "这不是密钥问题——请升级 wx-cli 到 >= %s 的官方发行版"
            "（见 references/setup-*.md 的多源回退说明），"
            "装完用 `wx --version` 与 `wx doctor` 双重确认"
            % ".".join(str(x) for x in MIN_WX_VERSION)
        )
        return finish(R, 4, as_json)

    ver, build, src = wechat_version()
    R["checks"]["version"] = {"version": ver, "build": build, "source": src,
                              "ok": bool(ver)}
    if not ver:
        # 版本读不到**不阻断**：微信装在非默认路径时探测会失败，但链路可能完全健康。
        # 与 SKILL.md「版本变更只报警告不阻断」口径保持一致。
        R["warnings"].append("无法读取微信版本（%s）" % src)
        R["advice"].append(
            "版本读不到不影响链路判定（密钥是否有效以 wx doctor 为准）。"
            "若需版本基线对比，可在微信运行时重跑本脚本"
        )

    running = wechat_running()
    R["checks"]["process"] = {"name": PROC_NAME, "running": running}
    if not running:
        R["problems"].append("微信未运行或未登录")
        R["advice"].append("请先启动微信并完成登录，再重跑台账任务")

    kinfo = keys_info()
    R["checks"]["keys"] = kinfo
    if not kinfo["exists"]:
        R["problems"].append("密钥文件缺失：%s" % KEYS_FILE)
        R["advice"].append(
            "需首次取钥：macOS 执行 sudo wx init；Windows 先用**普通权限** PowerShell "
            "执行 wx init（v0.6.x 普通权限即可提取），仅在提取到 0 个密钥时再提权"
        )
    elif kinfo["count"] == 0:
        R["problems"].append("密钥文件为空或无法解析")

    doc = doctor(wx)
    R["checks"]["doctor"] = doc
    if doc.get("mismatch"):
        R["problems"].append("SQLCipher 密钥不匹配 —— 微信已重装或大版本更新，数据库密钥已变")
        R["advice"].append(
            "处置：① 确认微信可正常登录；② 重跑取钥脚本重新提取密钥；"
            "③ 若微信本身异常，先重装微信再取钥"
        )
    elif not doc["ok"]:
        failed = [lbl for lbl, key in DOCTOR_KEYS
                  if key in doc and not doc[key]["ok"]]
        R["problems"].append(
            "wx doctor 关键项未通过%s" % ("（%s）" % "、".join(failed) if failed else ""))
        R["advice"].append(
            "查看 wx doctor 明细，按提示补齐分片密钥（wx key extract --hook-seconds 90）"
        )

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
            # 版本变更本身不阻断：微信小版本更新未必重置密钥。
            # 密钥是否真失效以 wx doctor 的 SQLCipher 校验为准。
            R["warnings"].append(
                "微信版本已变更：%s → %s" % (base.get("version"), ver)
            )
            R["advice"].append(
                "版本已变更，请留意：微信大版本更新会重新生成数据库密钥。"
                "若下方 wx doctor 未通过，需重跑取钥脚本；"
                "若更新后微信本身异常（闪退/无法登录），建议先重装微信再取钥"
            )
        else:
            R["checks"]["baseline"] = {"action": "match", "version": ver}

    # 判定退出码
    if any("密钥不匹配" in p for p in R["problems"]):
        code = 2
    elif not kinfo["exists"] or kinfo["count"] == 0:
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
    wc = c.get("wx_cli", {})
    if wc:
        print("wx-cli    : %s（最低要求 %s）"
              % (wc.get("version") or "未知", wc.get("min_version")))
    v = c.get("version", {})
    print("微信版本  : %s (build %s)%s"
          % (v.get("version") or "未知", v.get("build") or "—",
             "" if v.get("ok") else "  ⚠ 未读到（不阻断）"))
    b = c.get("baseline", {})
    if b.get("action") == "changed":
        print("版本基线  : ⚠ 已变更 %s → %s" % (b["baseline"], b["current"]))
    elif b.get("action") == "match":
        print("版本基线  : ✓ 与基线一致")
    elif b.get("action") == "updated":
        print("版本基线  : 已更新为当前版本")
    p = c.get("process", {})
    print("微信进程  : %s" % ("运行中" if p.get("running") else "✗ 未运行"))
    k = c.get("keys", {})
    print("密钥文件  : %s" % (
        "%d 个密钥，生成于 %s（%.1f 天前）" % (k.get("count", 0), k.get("mtime"), k.get("age_days") or 0)
        if k.get("exists") else "✗ 缺失"))
    d = c.get("doctor", {})
    print("wx doctor : %s（按%s判定）"
          % ("✓ 通过" if d.get("ok") else "✗ 未通过", d.get("judged_by") or "关键项"))
    if d.get("daemon"):
        print("  daemon  : %s（仅展示，空闲退出属正常，不参与判定）"
              % ("运行中" if d["daemon"]["ok"] else "未运行"))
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
