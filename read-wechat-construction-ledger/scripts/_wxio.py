#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""wx-cli 子进程调用统一层（跨平台）。

为什么需要这一层
----------------
Windows 上 wx-cli 首次查询会拉起后台 ``wx-daemon``，而 daemon **继承了父进程的
stdout/stderr 管道句柄**且长期不关闭。于是 ``subprocess.run(capture_output=True)``
会一直等管道 EOF —— 父进程永久阻塞，表现为「脚本无任何输出、最后被 SIGTERM 杀掉」。
同一命令在 shell 里重定向到文件则完全正常，因为 daemon 继承的是文件句柄。

本模块统一改用 **临时文件重定向** 替代管道：daemon 继承文件句柄不影响父进程
读取已写入的内容，读完即返回。

编码策略
--------
Windows 中文环境下子进程输出编码不一致（PowerShell 按 GBK、wx-cli 多为 UTF-8），
``text=True`` 固定按 UTF-8 解码会抛 ``UnicodeDecodeError``。这里统一：
读取**字节**，再按 ``utf-8 → gbk → replace`` 三级降级解码。
需要把中文路径传给子进程时，用 :func:`b64_arg` 做 Base64 保护。

所有调用 wx-cli 的脚本都应 ``import _wxio`` 而不是各自实现 ``run()``。
"""
import base64
import os
import shutil
import subprocess
import sys
import tempfile

HOME = os.path.expanduser("~")
IS_WIN = sys.platform.startswith("win")


def find_wx():
    """定位 wx 可执行文件；找不到返回 None。"""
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


def decode(data):
    """把子进程字节输出解码为 str：utf-8 → gbk → replace 三级降级。"""
    if data is None:
        return ""
    if isinstance(data, str):
        return data
    for enc in ("utf-8", "gbk"):
        try:
            return data.decode(enc)
        except UnicodeDecodeError:
            continue
    return data.decode("utf-8", errors="replace")


def b64_arg(text):
    """把可能含中文的参数编码为 Base64，供子进程侧解码取用。

    Windows 上直接传中文路径给 PowerShell 会因 GBK/UTF-8 解码不一致抛
    ``UnicodeDecodeError``，Base64 是纯 ASCII，跨编码安全。
    """
    return base64.b64encode(text.encode("utf-8")).decode("ascii")


def run(cmd, timeout=120, cwd=None, env=None):
    """执行命令，返回 ``(returncode, stdout, stderr)``。

    与 ``subprocess.run(capture_output=True)`` 的区别：stdout/stderr 走临时文件
    而非管道，避免 wx-daemon 继承管道句柄导致父进程永久阻塞（见模块 docstring）。
    """
    try:
        with tempfile.TemporaryFile(mode="w+b") as fo, \
             tempfile.TemporaryFile(mode="w+b") as fe:
            try:
                p = subprocess.Popen(cmd, stdout=fo, stderr=fe,
                                     stdin=subprocess.DEVNULL,
                                     cwd=cwd, env=env)
            except FileNotFoundError:
                return 127, "", "command not found: %s" % cmd[0]
            except Exception as e:  # noqa: BLE001
                return 1, "", str(e)

            try:
                rc = p.wait(timeout=timeout)
            except subprocess.TimeoutExpired:
                p.kill()
                try:
                    p.wait(timeout=10)
                except Exception:  # noqa: BLE001
                    pass
                return 124, "", "timeout after %ss" % timeout

            # 子进程已退出；daemon 可能仍持有句柄，但已写入内容可读。
            fo.seek(0)
            fe.seek(0)
            return rc, decode(fo.read()), decode(fe.read())
    except Exception as e:  # noqa: BLE001
        return 1, "", str(e)


def run_wx(wx, args, timeout=120):
    """执行 ``wx <args...>``，返回 ``(returncode, stdout, stderr)``。"""
    return run([wx] + list(args), timeout=timeout)


def probe_commands(wx, timeout=60):
    """探测 wx-cli 实际支持的子命令集合。

    旧版镜像（如 hum0r23/wx-cli v0.3.0）没有 ``doctor`` / ``key`` 子命令，
    调用时会报 ``unrecognized subcommand``，若不先探测就会把「版本过旧」
    误报成「密钥失效」，让用户去排查错误的方向。

    返回 ``(集合, 原始帮助文本)``；探测失败返回 ``(None, 错误信息)``。
    """
    rc, out, err = run([wx, "--help"], timeout=timeout)
    text = (out or "") + (err or "")
    if rc != 0 and not text.strip():
        return None, text
    found = set()
    # clap 的帮助格式为「  命令名   说明」，逐行取首词
    for line in text.splitlines():
        s = line.strip()
        if not s or s.startswith("-"):
            continue
        head = s.split()[0]
        if head.isalpha() or head.replace("-", "").isalpha():
            found.add(head)
    return found, text


def wx_version(wx, timeout=60):
    """返回 wx-cli 版本号字符串（如 ``0.6.4``）；取不到返回 None。"""
    rc, out, err = run([wx, "--version"], timeout=timeout)
    text = ((out or "") + (err or "")).strip()
    if not text:
        return None
    # 形如 "wx 0.6.4" 或 "0.6.4"
    tok = text.splitlines()[0].split()
    for t in reversed(tok):
        t = t.lstrip("vV")
        if t and t[0].isdigit():
            return t
    return None


def version_tuple(ver):
    """把版本号字符串转为可比较的整数元组；解析失败返回 None。"""
    if not ver:
        return None
    parts = []
    for seg in str(ver).split("."):
        num = ""
        for ch in seg:
            if ch.isdigit():
                num += ch
            else:
                break
        parts.append(int(num) if num else 0)
    return tuple(parts) if parts else None
