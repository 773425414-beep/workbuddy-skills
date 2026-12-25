#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""微信聊天文件附件：定位 → 匹配 → 解析内容。

为什么单独一个模块
------------------
微信导出的消息里，文件类消息（``appmsg_type == 6``）只有一行占位文本::

    [文件] 报告单.pdf (1.3 MB, pdf)

**不带本地路径**。而 ``wx attachments`` / ``wx extract`` 只支持图片
（``--kind`` 仅接受 ``image`` / ``img``），文件附件没有 CLI 通道。

但文件本体在本地是**明文**存放的（与图片不同，图片走 V2 AES+XOR 加密）::

    <wxid>/msg/file/YYYY-MM/文件名

本模块负责三件事：

1. **定位** —— 跨平台找到 ``msg/file`` 根目录
2. **匹配** —— 消息里的文件名与磁盘文件名**不逐字一致**（微信会加 ``【报告单】``
   前缀、``(1)`` / ``(3)`` 重复后缀，落盘月份也可能与消息月份错位），
   用「归一化核心名 + 时间窗口」双条件匹配，并记录匹配级别供人工复核
3. **解析** —— 按扩展名路由到 pypdf / python-docx / openpyxl / xlrd / textutil，
   抽取正文与表格，并挑出含施工关键词的关键行

安全边界
--------
**全程只读**。不写微信数据目录，不移动、不重命名、不删除任何附件。

用法::

    RAW_JSON=... MAT_DIR=... python3 attachments.py

环境变量：
    RAW_JSON       wx history 导出的 JSON（必填）
    MAT_DIR        素材输出目录（必填）
    WX_FILE_ROOT   手动指定 msg/file 根目录（可选，优先于自动探测）
    ATTACH_MAX     最多解析多少个文件（默认 40）
    ATTACH_MAX_MB  单文件大小上限 MB（默认 80，超限只建索引）

退出码：0 成功（含「无文件消息」）/ 1 参数错误
"""
import json
import os
import re
import subprocess
import sys
import time
import unicodedata

IS_WIN = sys.platform.startswith("win")
IS_MAC = sys.platform == "darwin"

HOME = os.path.expanduser("~")

RAW = os.environ.get("RAW_JSON")
MAT = os.environ.get("MAT_DIR")

MAX_FILES = int(os.environ.get("ATTACH_MAX") or 40)
MAX_MB = float(os.environ.get("ATTACH_MAX_MB") or 80)

# 解析文本时每个文件最多取的字符数（避免超大文件撑爆 JSON）
MAX_TEXT = 20000
# 关键行最多保留条数
MAX_KEYLINES = 40
# PDF 最多解析页数
MAX_PDF_PAGES = 30
# 表格最多取行数
MAX_TABLE_ROWS = 200


# ══════════════════════════════════════════════════════════════
# 1. 定位 msg/file 根目录
# ══════════════════════════════════════════════════════════════
def candidate_roots():
    """按平台列出可能的 msg/file 根目录（不含账号段，用 glob 展开）。"""
    pats = []
    if IS_MAC:
        base = os.path.join(HOME, "Library", "Containers", "com.tencent.xinWeChat",
                            "Data", "Documents", "xwechat_files")
        pats.append(os.path.join(base, "*", "msg", "file"))
    else:
        # 微信 4.x
        for base in (os.path.join(HOME, "Documents", "xwechat_files"),
                     os.path.join(HOME, "Documents", "WeChat Files")):
            pats.append(os.path.join(base, "*", "msg", "file"))
            # 旧版布局
            pats.append(os.path.join(base, "*", "FileStorage", "File"))
    return pats


def locate_root():
    """返回 ``(根目录, 账号目录名)``；找不到返回 ``(None, None)``。

    多个账号并存时选**文件数最多**的那个——正在使用的账号附件最多。
    """
    env = os.environ.get("WX_FILE_ROOT")
    if env and os.path.isdir(env):
        return env, os.path.basename(os.path.dirname(os.path.dirname(env)))

    import glob
    best, best_n, best_acc = None, -1, None
    for pat in candidate_roots():
        for d in glob.glob(pat):
            if not os.path.isdir(d):
                continue
            try:
                n = sum(len(fs) for _, _, fs in os.walk(d))
            except OSError:
                continue
            if n > best_n:
                best, best_n = d, n
                # 账号目录名：msg/file 往上两层
                best_acc = os.path.basename(
                    os.path.dirname(os.path.dirname(d)))
    return best, best_acc


# ══════════════════════════════════════════════════════════════
# 2. 文件名归一化与匹配
# ══════════════════════════════════════════════════════════════
# 尾部重复后缀：(1) （2） (3)(1) -副本 副本
RE_TAIL_DUP = re.compile(
    r"(?:[\(（]\s*\d+\s*[\)）]|\s*[-—_]?\s*副本\s*\d*|\s*[-—_]\s*copy\s*\d*)+$",
    re.I)
# 头部方括号前缀：【报告单】 [电子版] （图册）
RE_HEAD_TAG = re.compile(r"^\s*(?:【[^】]{0,20}】|\[[^\]]{0,20}\]|[（(][^）)]{0,20}[）)])\s*")


def _strip_tail(s):
    for _ in range(4):
        s2 = RE_TAIL_DUP.sub("", s).strip()
        if s2 == s:
            break
        s = s2
    return s


def _core(s):
    return re.sub(r"[^0-9A-Za-z\u4e00-\u9fff]+", "", s).lower()


def norm_variants(name):
    """返回核心名的**变体集合**，用于匹配。

    为什么是集合而不是单个字符串
    ----------------------------
    头部 ``【】`` 标签有两种性质：
      - **类型标签**（``【报告单】`` ``【电子版】`` ``【图册】``）—— 剥掉才能匹配
      - **实质内容**（``【SL∕T 631.1-631.4】``）—— 剥掉会丢规范号，精度下降

    无法可靠区分，故**两个变体都保留**，任一命中即可。

    处理：全角→半角、大小写、扩展名、尾部 (n) 重复后缀、空白与常见分隔符。
    """
    if not name:
        return frozenset()
    s = unicodedata.normalize("NFKC", name).strip()
    s = os.path.splitext(s)[0]

    out = set()
    # 变体 A：保留头部标签
    a = _core(_strip_tail(s))
    if a:
        out.add(a)
    # 变体 B：剥掉头部标签（最多 3 层）
    t = s
    for _ in range(3):
        t2 = RE_HEAD_TAG.sub("", t)
        if t2 == t:
            break
        t = t2
    b = _core(_strip_tail(t))
    if b:
        out.add(b)
    return frozenset(out)


def norm_name(name):
    """单值版本（剥标签变体），供相似度计算与日志展示使用。"""
    v = norm_variants(name)
    return min(v, key=len) if v else ""


def parse_msg_filename(content):
    """从消息 content 抽出 ``(文件名, 大小文本, 扩展名)``。

    形态：``[文件] xxx.pdf (1.3 MB, pdf)``
    """
    if not content:
        return None, "", ""
    m = re.match(r"^\s*\[文件\]\s*(.+?)\s*\(([^,]*),\s*([A-Za-z0-9]+)\)\s*$",
                 content.strip())
    if m:
        return m.group(1).strip(), m.group(2).strip(), m.group(3).strip().lower()
    # 兜底：没有括号后缀
    m2 = re.match(r"^\s*\[文件\]\s*(.+?)\s*$", content.strip())
    if m2:
        fn = m2.group(1).strip()
        return fn, "", os.path.splitext(fn)[1].lstrip(".").lower()
    return None, "", ""


def scan_files(root):
    """扫描根目录，返回 ``[{path, name, ext, size, mtime, month, vs}]``。"""
    out = []
    for dirpath, _dirs, files in os.walk(root):
        for fn in files:
            if fn.startswith("."):
                continue
            p = os.path.join(dirpath, fn)
            try:
                st = os.stat(p)
            except OSError:
                continue
            out.append({
                "path": p,
                "name": fn,
                "ext": os.path.splitext(fn)[1].lstrip(".").lower(),
                "size": st.st_size,
                "mtime": st.st_mtime,
                "month": os.path.basename(dirpath),
                "vs": norm_variants(fn),
            })
    return out


def match_file(core_vs, ext, msg_ts, files):
    """三级匹配，返回 ``(文件, 级别)`` 或 ``(None, None)``。

    ``core_vs`` 是消息文件名的变体集合（见 :func:`norm_variants`）。

    L1 精确：变体集合有交集
    L2 包含：任一变体对满足包含，且较短方长度 >= 6（避免「报告」这类短串误命中）
    L3 时间窗口：扩展名相同、mtime 在消息时间 ±14 天内、字符集重叠度最高

    **扩展名是硬条件**：实测「水利水电工程单元工程施工质量验收标准」这类规范名
    在 zip / pdf / 多册分卷之间高度重合，只按核心名匹配会把 .zip 匹配到 .pdf 上。
    消息侧未声明扩展名时才放宽。
    """
    if not core_vs:
        return None, None

    def ext_ok(f):
        return (not ext) or f["ext"] == ext

    # L1 精确：变体交集非空
    exact = [f for f in files if ext_ok(f) and (f["vs"] & core_vs)]
    if exact:
        return _pick_closest(exact, msg_ts), "L1-精确"

    # L2 包含
    hits = []
    for f in files:
        if not ext_ok(f) or not f["vs"]:
            continue
        for core in core_vs:
            for c in f["vs"]:
                short, long_ = (core, c) if len(core) <= len(c) else (c, core)
                if len(short) >= 6 and short in long_:
                    hits.append(f)
                    break
            else:
                continue
            break
    if hits:
        return _pick_closest(hits, msg_ts), "L2-包含"

    # L3 时间窗口 + 扩展名 + 字符集重叠
    win = 14 * 86400
    cands = []
    for f in files:
        if not ext_ok(f):
            continue
        if msg_ts and abs(f["mtime"] - msg_ts) > win:
            continue
        best = 0.0
        for core in core_vs:
            cs = set(core)
            for c in f["vs"]:
                ov = len(cs & set(c)) / float(max(len(cs), 1))
                if ov > best:
                    best = ov
        if best >= 0.6:
            cands.append((best, f))
    if cands:
        cands.sort(key=lambda x: (-x[0], abs(x[1]["mtime"] - (msg_ts or 0))))
        return cands[0][1], "L3-时间窗口"

    return None, None


def _pick_closest(cands, msg_ts):
    """多个候选时取 mtime 最接近消息时间的那个。"""
    if not msg_ts:
        return cands[0]
    return min(cands, key=lambda f: abs(f["mtime"] - msg_ts))


# ══════════════════════════════════════════════════════════════
# 3. 内容解析
# ══════════════════════════════════════════════════════════════
# 可解析的扩展名 → 解析器
PARSEABLE = {"pdf", "docx", "doc", "xlsx", "xlsm", "xls", "csv", "txt", "md",
             "zip", "pptx"}
# 明确跳过的（只建索引）
SKIP_EXT = {"exe", "dwg", "rar", "7z", "mp3", "mp4", "ofd", "mpp", "et",
            "wps", "dps", "jpg", "jpeg", "png", "gif", "bmp", "heic"}

# 施工关键行关键词
KEY_PATTERNS = [
    re.compile(r"[Kk]\s*\d+\s*[+十]\s*\d+"),                    # 桩号
    re.compile(r"\d+(?:\.\d+)?\s*(?:m³|m3|立方米|方|m|米|t|吨|条|个|根|座|处)"),
    re.compile(r"浇筑|绑扎|支模|模板|破除|开挖|回填|压实|摊铺|养护|砌筑|"
               r"吊装|安装|焊接|张拉|注浆|旋喷|冲孔|钻孔|清表|换填"),
    re.compile(r"验收|检测|试验|试块|旁站|巡查|排查|整改|交底|复核|测量"),
    re.compile(r"累计|完成|计划|进度|达成|完成率|工程量|产值"),
    re.compile(r"停工|暂停|待|未施工|滞后|延误|风险|问题"),
]


def is_keyline(line):
    return any(p.search(line) for p in KEY_PATTERNS)


def extract_keylines(text):
    out, seen = [], set()
    for raw in text.splitlines():
        s = raw.strip()
        if len(s) < 6 or len(s) > 300:
            continue
        if not is_keyline(s):
            continue
        if s in seen:
            continue
        seen.add(s)
        out.append(s)
        if len(out) >= MAX_KEYLINES:
            break
    return out


def _truncate(text):
    if len(text) > MAX_TEXT:
        return text[:MAX_TEXT] + "\n……（内容超长已截断）"
    return text


def parse_pdf(path):
    from pypdf import PdfReader
    r = PdfReader(path)
    n = len(r.pages)
    parts = []
    for i in range(min(n, MAX_PDF_PAGES)):
        try:
            parts.append(r.pages[i].extract_text() or "")
        except Exception:  # noqa: BLE001
            parts.append("")
    text = "\n".join(parts)
    note = "共 %d 页，解析前 %d 页" % (n, min(n, MAX_PDF_PAGES))
    # 扫描件 PDF 没有文本层，extract_text 返回空。必须显式标注，
    # 否则下游会误以为「文件是空的」或「解析失败」。
    stripped = re.sub(r"\s+", "", text)
    if len(stripped) < 40:
        note += "；**无文本层（疑似扫描件），需 OCR 才能提取内容**"
    return _truncate(text), "pypdf", note


def parse_docx(path):
    from docx import Document
    d = Document(path)
    parts = [p.text for p in d.paragraphs if p.text.strip()]
    ntab = len(d.tables)
    for ti, t in enumerate(d.tables[:20]):
        parts.append("\n[表%d]" % (ti + 1))
        for row in t.rows[:MAX_TABLE_ROWS]:
            cells = [c.text.strip().replace("\n", " ") for c in row.cells]
            if any(cells):
                parts.append(" | ".join(cells))
    return (_truncate("\n".join(parts)), "python-docx",
            "段落 %d、表格 %d" % (len(d.paragraphs), ntab))


def parse_doc(path):
    """老式 .doc（OLE2）。macOS 用系统自带 textutil；其他平台不支持。"""
    if not IS_MAC:
        raise RuntimeError("老式 .doc 需 macOS textutil，当前平台不支持")
    p = subprocess.run(["textutil", "-convert", "txt", "-stdout", path],
                       capture_output=True, timeout=120)
    if p.returncode != 0:
        raise RuntimeError("textutil 失败：%s"
                           % (p.stderr.decode("utf-8", "replace")[:120]))
    text = p.stdout.decode("utf-8", "replace")
    return _truncate(text), "textutil", "老式 doc 经 textutil 转纯文本"


def parse_xlsx(path):
    from openpyxl import load_workbook
    wb = load_workbook(path, read_only=True, data_only=True)
    parts, nrow = [], 0
    try:
        for name in wb.sheetnames[:12]:
            ws = wb[name]
            parts.append("\n[工作表] %s" % name)
            for row in ws.iter_rows(max_row=MAX_TABLE_ROWS, values_only=True):
                cells = ["" if c is None else str(c).replace("\n", " ").strip()
                         for c in row]
                if any(cells):
                    parts.append(" | ".join(cells))
                    nrow += 1
    finally:
        wb.close()
    return (_truncate("\n".join(parts)), "openpyxl",
            "%d 个工作表，取 %d 行" % (len(wb.sheetnames), nrow))


def parse_xls(path):
    import xlrd
    b = xlrd.open_workbook(path)
    parts, nrow = [], 0
    for si in range(min(b.nsheets, 12)):
        sh = b.sheet_by_index(si)
        parts.append("\n[工作表] %s" % sh.name)
        for r in range(min(sh.nrows, MAX_TABLE_ROWS)):
            cells = [str(sh.cell_value(r, c)).replace("\n", " ").strip()
                     for c in range(sh.ncols)]
            if any(cells):
                parts.append(" | ".join(cells))
                nrow += 1
    return (_truncate("\n".join(parts)), "xlrd",
            "%d 个工作表，取 %d 行" % (b.nsheets, nrow))


def parse_csv_txt(path):
    with open(path, "rb") as f:
        raw = f.read(MAX_TEXT * 4)
    for enc in ("utf-8", "gbk", "utf-16"):
        try:
            return _truncate(raw.decode(enc)), enc, "纯文本"
        except UnicodeDecodeError:
            continue
    return _truncate(raw.decode("utf-8", "replace")), "utf-8(replace)", "纯文本"


def parse_zip(path):
    """压缩包只列清单，不解压（解压可能产生大量文件且有路径穿越风险）。"""
    import zipfile
    with zipfile.ZipFile(path) as z:
        names = z.namelist()[:200]
    listing = "\n".join(names)
    return (_truncate("[压缩包清单]\n" + listing), "zipfile",
            "%d 个条目（未解压）" % len(names))


def parse_pptx(path):
    from pptx import Presentation  # type: ignore
    pr = Presentation(path)
    parts = []
    for i, slide in enumerate(pr.slides[:60], 1):
        parts.append("\n[幻灯片 %d]" % i)
        for shape in slide.shapes:
            if shape.has_text_frame:
                t = shape.text_frame.text.strip()
                if t:
                    parts.append(t)
    return _truncate("\n".join(parts)), "python-pptx", "%d 页" % len(pr.slides)


PARSERS = {
    "pdf": parse_pdf,
    "docx": parse_docx,
    "doc": parse_doc,
    "xlsx": parse_xlsx,
    "xlsm": parse_xlsx,
    "xls": parse_xls,
    "csv": parse_csv_txt,
    "txt": parse_csv_txt,
    "md": parse_csv_txt,
    "zip": parse_zip,
    "pptx": parse_pptx,
}


def parse_one(path, ext):
    """解析单个文件，返回 ``(文本, 引擎, 备注)``；不支持抛异常。"""
    fn = PARSERS.get(ext)
    if not fn:
        raise RuntimeError("扩展名 .%s 无解析器" % ext)
    return fn(path)


# ══════════════════════════════════════════════════════════════
# 4. 数据库元数据（过期时间）
# ══════════════════════════════════════════════════════════════
def _load_db_meta(msgs):
    """从本地数据库补齐文件消息的过期时间与真实大小。

    返回 ``{(timestamp, 文件名): {...}}``；任何环节不可用都返回 ``{}``。

    为什么值得做
    ------------
    未落盘文件如果只报「本地没有」，用户不知道还来不来得及去微信里点开。
    数据库里 ``media_expire_at`` = 消息时间 + 14 天，能给出确切倒计时；
    ``totallen`` 也能给出真实大小（消息侧文本可能缺失）。

    降级策略：缺 pycryptodome / zstandard、缺密钥、找不到会话表、
    导出 JSON 无 username —— 一律返回空字典，主链路照常。
    """
    try:
        import wx_db
    except ImportError:
        return {}
    ok, _missing = wx_db.deps_ok()
    if not ok:
        return {}
    try:
        with open(RAW, encoding="utf-8") as f:
            doc = json.load(f)
    except Exception:  # noqa: BLE001
        return {}
    username = doc.get("username") or ""
    if not username:
        return {}

    out = {}
    try:
        with wx_db.DbPool() as pool:
            if not pool.usable:
                return {}
            rows = pool.file_messages(username)
            if not rows:
                return {}
            for r in rows:
                out[(r["timestamp"], r["文件名"])] = r
    except Exception:  # noqa: BLE001
        return {}
    return out


def _expire_note(meta, now):
    """把数据库元数据转成一句人话。"""
    if not meta:
        return ""
    exp = meta.get("过期时间戳") or 0
    if not exp:
        return ""
    left = wx_db_days_left(exp, now)
    if left is None:
        return ""
    if left < 0:
        return "服务端已过期删除（%.0f 天前），无法再下载" % abs(left)
    if left < 3:
        return "⚠ 服务端仅剩 %.1f 天过期，尽快在微信中打开" % left
    return "服务端还剩 %.1f 天过期" % left


def wx_db_days_left(expire_ts, now):
    try:
        import wx_db
        return wx_db.days_left(expire_ts, now)
    except Exception:  # noqa: BLE001
        return None


def _fill_db_meta(rec, db_meta, m, now):
    """给未落盘记录补上过期倒计时与真实大小。

    只补充、不覆盖已有字段；数据库无对应记录时保持原样。
    """
    if not db_meta:
        return
    meta = db_meta.get((m.get("timestamp"), rec.get("文件名")))
    if not meta:
        return
    rec["过期时间戳"] = meta.get("过期时间戳") or 0
    rec["剩余天数"] = wx_db_days_left(meta.get("过期时间戳") or 0, now)
    rec["数据库大小MB"] = (round(meta["大小字节"] / 1048576.0, 2)
                           if meta.get("大小字节") else None)
    note = _expire_note(meta, now)
    if note:
        rec["解析备注"] = (rec.get("解析备注") or "") + "；" + note


# ══════════════════════════════════════════════════════════════
# 5. 主流程
# ══════════════════════════════════════════════════════════════
def main():
    # 环境变量校验放在 main 而不是模块顶层：本模块的归一化与匹配函数
    # （norm_variants / match_file / scan_files）要被 fetch_files.py 复用，
    # 顶层 exit 会让「只做匹配、不解析内容」的调用直接退出。
    if not RAW or not MAT:
        print("attachments: 缺少环境变量 RAW_JSON 或 MAT_DIR", file=sys.stderr)
        return 1

    os.makedirs(MAT, exist_ok=True)

    with open(RAW, encoding="utf-8") as f:
        msgs = json.load(f)["messages"]

    # 只取文件类消息
    file_msgs = [m for m in msgs if m.get("appmsg_type") == 6]
    out = []

    if not file_msgs:
        json.dump(out, open(os.path.join(MAT, "文件附件索引.json"), "w",
                            encoding="utf-8"), ensure_ascii=False, indent=1)
        print("  文件附件 0 个（本期无文件类消息）")
        return 0

    root, acc = locate_root()
    if not root:
        print("[!] 未找到微信 msg/file 目录，文件附件只登记消息侧信息")
        print("    可用 WX_FILE_ROOT 环境变量手动指定")
        files = []
    else:
        print("[✓] 附件根目录：%s（账号 %s）" % (root, acc))
        files = scan_files(root)
        print("[✓] 本地附件 %d 个" % len(files))

    n_parsed = 0
    stat = {"L1-精确": 0, "L2-包含": 0, "L3-时间窗口": 0, "未落盘": 0}

    # ── 数据库元数据（可选）──
    # 未落盘文件如果只知道「本地没有」，用户无法判断还来不来得及去微信里点开。
    # 数据库里有 media_expire_at（消息时间 + 14 天），能给出确切倒计时。
    # 缺依赖 / 缺密钥 / 找不到会话表时静默降级，不影响主链路。
    db_meta = {}
    if os.environ.get("ATTACH_NO_DB") != "1":
        db_meta = _load_db_meta(msgs)
        if db_meta:
            print("[✓] 数据库元数据 %d 条（可给出未落盘文件的过期倒计时）"
                  % len(db_meta))
    now = time.time()

    for m in file_msgs:
        fn, size_txt, ext = parse_msg_filename(m.get("content", ""))
        core = norm_variants(fn)
        rec = {
            "文件名": fn or "",
            "扩展名": ext,
            "消息侧大小": size_txt,
            "日期": m.get("time", "")[:10],
            "时间": m.get("time", "")[11:],
            "报送人": m.get("sender", ""),
            "微信local_id": m.get("local_id"),
            "timestamp": m.get("timestamp"),
            "匹配级别": "未落盘",
            "本地路径": "",
            "本地大小MB": None,
            "解析状态": "未解析",
            "解析引擎": "",
            "解析备注": "",
            "内容摘要": "",
            "关键行": [],
        }

        if not files or not fn:
            stat["未落盘"] += 1
            _fill_db_meta(rec, db_meta, m, now)
            out.append(rec)
            continue

        f, level = match_file(core, ext, m.get("timestamp"), files)
        if not f:
            stat["未落盘"] += 1
            rec["解析备注"] = ("微信中未点开下载，或文件名差异过大；"
                               "可在微信里打开该文件后重跑")
            _fill_db_meta(rec, db_meta, m, now)
            out.append(rec)
            continue

        rec["匹配级别"] = level
        rec["本地路径"] = f["path"]
        rec["本地大小MB"] = round(f["size"] / 1048576.0, 2)
        stat[level] = stat.get(level, 0) + 1

        # 解析
        if ext in SKIP_EXT:
            rec["解析状态"] = "跳过"
            rec["解析备注"] = ".%s 不解析内容，只建索引" % ext
        elif ext not in PARSEABLE:
            rec["解析状态"] = "跳过"
            rec["解析备注"] = "无对应解析器"
        elif rec["本地大小MB"] > MAX_MB:
            rec["解析状态"] = "跳过"
            rec["解析备注"] = "文件 %.1f MB 超过上限 %.0f MB" % (
                rec["本地大小MB"], MAX_MB)
        elif n_parsed >= MAX_FILES:
            rec["解析状态"] = "跳过"
            rec["解析备注"] = "已达解析数量上限 %d" % MAX_FILES
        else:
            try:
                text, engine, note = parse_one(f["path"], ext)
                rec["解析状态"] = "成功"
                rec["解析引擎"] = engine
                rec["解析备注"] = note
                rec["内容摘要"] = text[:1500]
                rec["关键行"] = extract_keylines(text)
                n_parsed += 1
            except ImportError as e:
                rec["解析状态"] = "缺依赖"
                rec["解析备注"] = "需要安装：%s" % e
            except Exception as e:  # noqa: BLE001
                rec["解析状态"] = "失败"
                rec["解析备注"] = "%s: %s" % (type(e).__name__, str(e)[:150])

        out.append(rec)

    out.sort(key=lambda x: (x["日期"], x["时间"]))
    json.dump(out, open(os.path.join(MAT, "文件附件索引.json"), "w",
                        encoding="utf-8"), ensure_ascii=False, indent=1)

    print("  文件附件 %d 个（消息侧）" % len(out))
    print("    匹配：%s" % "、".join(
        "%s %d" % (k, v) for k, v in stat.items() if v))
    print("    解析成功 %d 个" % n_parsed)

    # 未落盘与低置信匹配必须显式提示，不能静默
    miss = [x for x in out if x["匹配级别"] == "未落盘"]
    if miss:
        print("[i] %d 个文件在本地未找到（微信里未点开下载）：" % len(miss))
        for x in miss[:8]:
            print("    · %s %s" % (x["日期"], x["文件名"]))
        if len(miss) > 8:
            print("    …… 另有 %d 个" % (len(miss) - 8))
    low = [x for x in out if x["匹配级别"] == "L3-时间窗口"]
    if low:
        print("[!] %d 个文件靠时间窗口模糊匹配，需人工复核：「本地路径」列" % len(low))
        for x in low[:5]:
            print("    · %s → %s" % (x["文件名"][:40],
                                     os.path.basename(x["本地路径"])[:40]))
    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\n[!] 已中断")
        sys.exit(130)
