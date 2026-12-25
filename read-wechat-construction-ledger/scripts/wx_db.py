#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""微信本地数据库直读层：解密 → 定位会话表 → 抽取文件消息完整元数据。

为什么需要这一层
----------------
``wx history --json`` 导出的文件消息**只有一行占位文本**::

    [文件] 报告单.pdf (1.3 MB, pdf)

没有下载参数，也没有过期时间。但微信本地数据库里存着完整 XML::

    <appattach>
      <totallen>148578</totallen>
      <cdnattachurl>305f0201...</cdnattachurl>
      <aeskey>e05c59fe...</aeskey>
      <fileuploadtoken>v1_MMiv8BH6Z...</fileuploadtoken>
      <fileext>pdf</fileext>
    </appattach>
    <md5>a8876b62...</md5>
    <extcommoninfo><media_expire_at>1798428379</media_expire_at></extcommoninfo>

其中 ``media_expire_at`` = 消息时间 + 14 天，是判断「现在去微信里点开还来不来得及」
的唯一依据。本模块把这份元数据读出来，供 :mod:`fetch_files` 与
:mod:`attachments` 使用。

解密链路（已实机验证，微信 4.2.2 / wx-cli 0.6.3）
------------------------------------------------
``~/.wx-cli/all_keys.json`` 里存的是 **32 字节 raw page key**（不是 passphrase），
页面布局与 wx-cli ``src/crypto/mod.rs`` 一致：

- ``PAGE_SZ=4096`` / ``SALT_SZ=16`` / ``RESERVE_SZ=80``（IV 16 + HMAC-SHA512 64）
- 第 1 页：跳过前 16 字节 salt，解密 ``[16 : 4096-80]``；
  **明文前 16 字节要手工写成 ``SQLite format 3\\0``**（wx-cli 的 ``decrypt_page``
  正是这么做的，直接解密出来的是被 salt 顶掉的文件头）
- 其余页：解密 ``[0 : 4096-80]``，末尾 80 字节补零
- IV 取 ``page[4016:4032]``，算法 AES-CBC

``message_content`` 字段是 **zstd 压缩**的 XML（magic ``28 b5 2f fd``），
需 ``zstandard`` 解压；部分历史消息未压缩，按 magic 判断。

群聊表名 = ``Msg_`` + ``md5(username)``。

安全边界
--------
**全程只读**。源库以 ``rb`` 打开，解密产物只写系统临时目录，绝不触碰微信数据目录。
不修改、不移动、不删除微信任何文件。临时目录在进程退出时清理。

依赖：``pycryptodome``（AES）、``zstandard``（解压）。任一缺失时本模块
返回 ``None``，调用方降级为「只有消息侧信息」，不阻断台账生成。
"""
import glob
import hashlib
import json
import os
import re
import sqlite3
import struct
import sys
import tempfile
import time

IS_WIN = sys.platform.startswith("win")
IS_MAC = sys.platform == "darwin"
HOME = os.path.expanduser("~")

PAGE_SZ = 4096
SALT_SZ = 16
RESERVE_SZ = 80
IV_SZ = 16
ZSTD_MAGIC = b"\x28\xb5\x2f\xfd"

# 文件消息在 XML 里的类型标记
RE_TYPE6 = re.compile(r"<type>\s*6\s*</type>")
RE_TITLE = re.compile(r"<title>(.*?)</title>", re.S)
RE_FIELD = {}


def _field(tag):
    """缓存字段正则：``<tag>值</tag>``，值可能带 CDATA。"""
    if tag not in RE_FIELD:
        RE_FIELD[tag] = re.compile(
            r"<%s>(?:<!\[CDATA\[)?(.*?)(?:\]\]>)?</%s>" % (tag, tag), re.S)
    return RE_FIELD[tag]


def _get(xml, tag, default=""):
    m = _field(tag).search(xml)
    return m.group(1).strip() if m else default


# ══════════════════════════════════════════════════════════════
# 1. 依赖与密钥
# ══════════════════════════════════════════════════════════════
def deps_ok():
    """返回 ``(是否齐全, 缺失列表)``。"""
    missing = []
    for mod in ("Crypto", "zstandard"):
        try:
            __import__(mod)
        except ImportError:
            missing.append("pycryptodome" if mod == "Crypto" else "zstandard")
    return (not missing), missing


def keys_path():
    """密钥文件路径；``WX_KEYS_FILE`` 可覆盖。"""
    env = os.environ.get("WX_KEYS_FILE")
    if env:
        return env
    return os.path.join(HOME, ".wx-cli", "all_keys.json")


def load_keys():
    """读 ``all_keys.json``；不可用返回 ``{}``。"""
    p = keys_path()
    if not os.path.isfile(p):
        return {}
    try:
        with open(p, encoding="utf-8") as f:
            data = json.load(f)
    except Exception:  # noqa: BLE001
        return {}
    return data if isinstance(data, dict) else {}


# ══════════════════════════════════════════════════════════════
# 2. 定位 db_storage
# ══════════════════════════════════════════════════════════════
def candidate_db_roots():
    """按平台列出可能的 ``db_storage`` 根目录（含账号段，用 glob 展开）。"""
    pats = []
    if IS_MAC:
        base = os.path.join(HOME, "Library", "Containers", "com.tencent.xinWeChat",
                            "Data", "Documents", "xwechat_files")
        pats.append(os.path.join(base, "*", "db_storage"))
    else:
        for base in (os.path.join(HOME, "Documents", "xwechat_files"),
                     os.path.join(HOME, "Documents", "WeChat Files")):
            pats.append(os.path.join(base, "*", "db_storage"))
            pats.append(os.path.join(base, "*", "Msg"))
    return pats


def locate_db_root():
    """返回 ``(db_storage 根目录, 账号目录名)``；找不到返回 ``(None, None)``。

    多个账号并存时选**库文件最多**的那个。
    """
    env = os.environ.get("WX_DB_ROOT")
    if env and os.path.isdir(env):
        return env, os.path.basename(os.path.dirname(env))

    best, best_n, best_acc = None, -1, None
    for pat in candidate_db_roots():
        for d in glob.glob(pat):
            if not os.path.isdir(d):
                continue
            n = len(glob.glob(os.path.join(d, "**", "*.db"), recursive=True))
            if n > best_n:
                best, best_n = d, n
                best_acc = os.path.basename(os.path.dirname(d))
    return best, best_acc


# ══════════════════════════════════════════════════════════════
# 3. 解密
# ══════════════════════════════════════════════════════════════
def decrypt_db(src, key, dst):
    """把加密库 ``src`` 解密到 ``dst``。成功返回 True。

    源文件只读打开；产物写到 ``dst``（调用方负责放在临时目录）。
    """
    from Crypto.Cipher import AES

    try:
        with open(src, "rb") as f:
            data = f.read()
    except OSError:
        return False
    if len(data) < PAGE_SZ:
        return False

    npages = len(data) // PAGE_SZ
    out = bytearray()
    try:
        for i in range(npages):
            buf = data[i * PAGE_SZ:(i + 1) * PAGE_SZ]
            iv = buf[PAGE_SZ - RESERVE_SZ:PAGE_SZ - RESERVE_SZ + IV_SZ]
            if i == 0:
                ct = buf[SALT_SZ:PAGE_SZ - RESERVE_SZ]
                pt = AES.new(key, AES.MODE_CBC, iv).decrypt(ct)
                # 第 1 页前 16 字节被 salt 顶掉，手工补回 SQLite 文件头
                out += b"SQLite format 3\x00" + pt + b"\x00" * RESERVE_SZ
            else:
                ct = buf[:PAGE_SZ - RESERVE_SZ]
                pt = AES.new(key, AES.MODE_CBC, iv).decrypt(ct)
                out += pt + b"\x00" * RESERVE_SZ
    except Exception:  # noqa: BLE001
        return False

    try:
        with open(dst, "wb") as f:
            f.write(bytes(out))
    except OSError:
        return False

    # 自检：必须是可打开的 SQLite
    try:
        c = sqlite3.connect(dst)
        c.execute("pragma page_size").fetchone()
        c.close()
    except Exception:  # noqa: BLE001
        return False
    return True


class DbPool:
    """按需解密并缓存解密产物（放系统临时目录，退出时清理）。

    用法::

        with DbPool() as pool:
            rows = pool.file_messages(username, since_ts)

    同一库只解密一次；``message_*.db`` 往往上百 MB，重复解密代价很高。
    """

    def __init__(self):
        self.root, self.account = locate_db_root()
        self.keys = load_keys()
        self._tmp = None
        self._cache = {}

    # ── 生命周期 ──
    def __enter__(self):
        self._tmp = tempfile.mkdtemp(prefix="wxdb_")
        return self

    def __exit__(self, *exc):
        self.close()
        return False

    def close(self):
        import shutil
        if self._tmp and os.path.isdir(self._tmp):
            shutil.rmtree(self._tmp, ignore_errors=True)
        self._tmp = None
        self._cache = {}

    @property
    def usable(self):
        return bool(self.root and self.keys and self._tmp)

    # ── 单库解密 ──
    def open(self, rel):
        """解密 ``rel``（相对 db_storage，如 ``message/message_3.db``）。

        返回 sqlite3 连接；不可用返回 ``None``。
        """
        if not self.usable:
            return None
        if rel in self._cache:
            return self._cache[rel]

        ent = self.keys.get(rel)
        if not ent or not ent.get("enc_key"):
            self._cache[rel] = None
            return None
        src = os.path.join(self.root, rel)
        if not os.path.isfile(src):
            self._cache[rel] = None
            return None

        dst = os.path.join(self._tmp, rel.replace("/", "_"))
        try:
            key = bytes.fromhex(ent["enc_key"])
        except ValueError:
            self._cache[rel] = None
            return None
        if not decrypt_db(src, key, dst):
            self._cache[rel] = None
            return None
        try:
            conn = sqlite3.connect(dst)
        except Exception:  # noqa: BLE001
            self._cache[rel] = None
            return None
        self._cache[rel] = conn
        return conn

    def message_dbs(self):
        """所有 ``message/message_*.db``（排除 fts / resource 等衍生库）。"""
        if not self.root:
            return []
        out = []
        for p in sorted(glob.glob(os.path.join(self.root, "message", "message_*.db"))):
            rel = os.path.relpath(p, self.root).replace(os.sep, "/")
            if "fts" in rel or "resource" in rel:
                continue
            out.append(rel)
        return out

    # ── 定位会话表 ──
    def find_sessions(self, username):
        """返回该会话所在的**全部** ``[(rel, 表名), ...]``；找不到返回 ``[]``。

        同一会话的消息会**横跨多个 message_N.db 分片**（实测某活跃施工群的
        消息同时分布在 message_0 ~ message_3）。只取第一个命中库会漏掉
        绝大部分消息——必须全部合并。
        """
        table = "Msg_" + hashlib.md5(username.encode("utf-8")).hexdigest()
        hits = []
        for rel in self.message_dbs():
            conn = self.open(rel)
            if conn is None:
                continue
            try:
                hit = conn.execute(
                    "select 1 from sqlite_master where type='table' and name=?",
                    (table,)).fetchone()
            except Exception:  # noqa: BLE001
                continue
            if hit:
                hits.append((rel, table))
        return hits

    def find_session(self, username):
        """兼容旧调用：返回第一个 ``(rel, 表名)`` 或 ``(None, None)``。"""
        hits = self.find_sessions(username)
        return hits[0] if hits else (None, None)

    # ── 联系人映射 ──
    def contact_names(self):
        """``{username: 显示名}``；取不到返回 ``{}``。

        联系人库里**个别行的昵称是损坏字节**（非 UTF-8），sqlite3 默认会直接抛
        ``OperationalError: Could not decode to UTF-8``，让整条查询失败、一个名字
        都拿不到。这里改用 ``text_factory=bytes`` 读原始字节再容错解码，
        单行损坏不影响其余行。
        """
        conn = self.open("contact/contact.db")
        if conn is None:
            return {}
        out = {}
        try:
            conn.text_factory = bytes
            rows = conn.execute(
                "select username, remark, nick_name from contact").fetchall()
        except Exception:  # noqa: BLE001
            return {}
        finally:
            try:
                conn.text_factory = str
            except Exception:  # noqa: BLE001
                pass

        def dec(b):
            if b is None:
                return ""
            if isinstance(b, str):
                return b.strip()
            for enc in ("utf-8", "gbk"):
                try:
                    return b.decode(enc).strip()
                except UnicodeDecodeError:
                    continue
            return b.decode("utf-8", "replace").strip()

        for uname, remark, nick in rows:
            u = dec(uname)
            if not u:
                continue
            out[u] = dec(remark) or dec(nick)
        return out

    # ── 文件消息 ──
    def file_messages(self, username, since_ts=0, until_ts=0, limit=0):
        """读某会话的文件消息，返回元数据列表。

        每条含：``文件名 / 扩展名 / 大小字节 / md5 / aeskey / cdnurl /
        uploadtoken / 过期时间戳 / 发送人wxid / 发送时间戳 / local_id / 所在库``。

        **跨分片合并**：同一会话的表可能存在于多个 ``message_N.db``，
        这里逐库查询后按时间合并去重（按 ``local_id`` + 时间戳）。

        失败返回 ``None``（调用方降级）；无文件消息返回 ``[]``。
        """
        import zstandard

        hits = self.find_sessions(username)
        if not hits:
            return None

        dctx = zstandard.ZstdDecompressor()
        seen = set()
        out = []

        for rel, table in hits:
            conn = self.open(rel)
            if conn is None:
                continue
            sql = ("select local_id, create_time, message_content from %s "
                   "where (local_type & 4294967295)=49" % table)
            args = []
            if since_ts:
                sql += " and create_time>=?"
                args.append(int(since_ts))
            if until_ts:
                sql += " and create_time<=?"
                args.append(int(until_ts))
            sql += " order by create_time"
            if limit:
                sql += " limit %d" % int(limit)

            try:
                rows = list(conn.execute(sql, tuple(args)))
            except Exception:  # noqa: BLE001
                continue

            for local_id, ts, mc in rows:
                if mc is None:
                    continue
                if isinstance(mc, str):
                    xml = mc
                else:
                    raw = bytes(mc)
                    if raw[:4] == ZSTD_MAGIC:
                        try:
                            xml = dctx.decompress(
                                raw, max_output_size=8 * 1024 * 1024
                            ).decode("utf-8", "replace")
                        except Exception:  # noqa: BLE001
                            continue
                    else:
                        xml = raw.decode("utf-8", "replace")
                if not RE_TYPE6.search(xml):
                    continue

                title = _get(xml, "title")
                if not title:
                    continue
                key = (local_id, int(ts or 0), title)
                if key in seen:
                    continue
                seen.add(key)

                try:
                    totallen = int(_get(xml, "totallen") or 0)
                except ValueError:
                    totallen = 0
                try:
                    expire = int(_get(xml, "media_expire_at") or 0)
                except ValueError:
                    expire = 0

                out.append({
                    "local_id": local_id,
                    "timestamp": int(ts or 0),
                    "文件名": title,
                    "扩展名": _get(xml, "fileext").lower(),
                    "大小字节": totallen,
                    "md5": _get(xml, "md5").lower(),
                    "aeskey": _get(xml, "aeskey"),
                    "cdnurl": _get(xml, "cdnattachurl"),
                    "uploadtoken": _get(xml, "fileuploadtoken"),
                    "过期时间戳": expire,
                    "发送人wxid": _get(xml, "fromusername"),
                    "所在库": rel,
                })

        out.sort(key=lambda x: x["timestamp"])
        if limit:
            out = out[:int(limit)]
        return out


# ══════════════════════════════════════════════════════════════
# 4. 辅助
# ══════════════════════════════════════════════════════════════
def fmt_ts(ts):
    if not ts:
        return ""
    return time.strftime("%Y-%m-%d %H:%M", time.localtime(ts))


def days_left(expire_ts, now=None):
    """距离过期还剩几天；已过期返回负数；无过期时间返回 ``None``。"""
    if not expire_ts:
        return None
    now = now or time.time()
    return round((expire_ts - now) / 86400.0, 1)


def table_name(username):
    return "Msg_" + hashlib.md5(username.encode("utf-8")).hexdigest()


if __name__ == "__main__":
    # 自检：打印可读性概况
    ok, missing = deps_ok()
    print("依赖：%s" % ("齐全" if ok else "缺 %s" % "、".join(missing)))
    root, acc = locate_db_root()
    print("db_storage：%s（账号 %s）" % (root, acc))
    keys = load_keys()
    print("密钥条目：%d" % len(keys))
    if ok and root and keys:
        with DbPool() as pool:
            names = pool.contact_names()
            print("联系人：%d" % len(names))
            print("消息库：%s" % ", ".join(pool.message_dbs()))
    sys.exit(0)
