#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
施工日报解析器 —— 从微信群消息提取结构化台账

数据源：wx history "<群备注名>" --since <date> --json
输出：工序级明细 + 项目级汇总 + 照片索引
"""
import json
import os
import re
from collections import defaultdict, OrderedDict

# ── 项目定义 ──
# 优先从配置文件读取（LEDGER_CONFIG 环境变量指定的 JSON），
# 未指定时回退到内置的示例项目清单（实际使用请在 ledger.config.json 中填写）。
# 配置格式：{"projects": {"项目全称": ["关键词", ...], ...}}
# 顺序即优先级：靠前的项目优先匹配。
DEFAULT_PROJECTS = OrderedDict([
    ("示例项目A·桥梁工程", ["示例项目A", "项目A", "A标"]),
    ("示例项目B·路基工程", ["示例项目B", "项目B", "B标"]),
    ("示例项目C·涵闸工程", ["示例项目C", "项目C", "C标"]),
])


def load_projects():
    cfg_path = os.environ.get("LEDGER_CONFIG")
    if not cfg_path or not os.path.isfile(cfg_path):
        return DEFAULT_PROJECTS
    try:
        with open(cfg_path, encoding="utf-8") as f:
            cfg = json.load(f)
        projs = cfg.get("projects")
        if not projs:
            return DEFAULT_PROJECTS
        # 保持 JSON 中的顺序（Python 3.7+ dict 保序）
        return OrderedDict((k, list(v)) for k, v in projs.items())
    except Exception as e:  # noqa: BLE001
        print("[!] 读取配置失败（%s），回退内置项目清单" % e)
        return DEFAULT_PROJECTS


PROJECTS = load_projects()

# ── 段落分类（正则 → 类别）──
SEC_TODAY = ["今日完成情况", "本日施工情况", "今日计划完成", "今日施工内容",
             "今日施工情况", "进度情况", "施工情况", "完成情况"]
SEC_TOMORROW = ["明日施工计划", "明日计划", "下一步计划", "明日测量计划"]
SEC_TODAY_MAT = ["今日材料情况", "材料情况"]
SEC_TODAY_PER = ["今日人员情况"]
SEC_TODAY_MACH = ["今日机械情况"]
SEC_TOM_MAT = ["明日材料情况"]
SEC_TOM_PER = ["人员情况"]
SEC_TOM_MACH = ["机械情况"]
SEC_ISSUE = ["存在问题"]


def classify_section(title):
    t = title.strip().rstrip("：:").strip()
    if any(k == t or t.endswith(k) for k in SEC_TOMORROW):
        return "tomorrow"
    if any(k == t or t.endswith(k) for k in SEC_TODAY):
        return "today"
    if any(k == t for k in SEC_TODAY_MAT):
        return "today_material"
    if any(k == t for k in SEC_TOM_MAT):
        return "tomorrow_material"
    if any(k == t for k in SEC_TODAY_MACH):
        return "today_machine"
    if any(k == t for k in SEC_TOM_MACH):
        return "tomorrow_machine"
    if any(k == t for k in SEC_TODAY_PER):
        return "today_person"
    if any(k == t for k in SEC_TOM_PER):
        return "tomorrow_person"
    if any(k == t for k in SEC_ISSUE):
        return "issue"
    return None


def detect_project(text):
    """从标题或正文识别项目"""
    for proj, kws in PROJECTS.items():
        for kw in kws:
            if kw in text:
                return proj
    return None


# ── 数值解析 ──
# 桩号区间：K14+100~K14+170 / K3+100—440 / K0+500至K0+650 / K4+500—830
RE_STAKE_RANGE = re.compile(
    r"[Kk]\s*(\d+)\s*[+十]\s*(\d+)"                      # 1,2 起点
    r"\s*[~～\-—–至到]\s*"
    r"(?:[Kk]\s*(\d+)\s*[+十]\s*(\d+)|(\d+))",            # 3,4 完整终点 | 5 简写终点
    re.I)
RE_STAKE = re.compile(r"[Kk]\s*(\d+)\s*[+十]\s*(\d+)", re.I)
RE_DESIGN = re.compile(r"设计(?:工程量)?\s*[（(]?\s*([\d.]+)\s*(m³|立方米|m|米|t|吨|条|个|根)?")
RE_CUMUL = re.compile(r"累计(?:完成)?\s*(?:比例)?\s*([\d.]+)\s*(m³|立方米|m|米|t|吨|条|个|根|%)?")
RE_ACTUAL = re.compile(r"实际(?:完成)?\s*([\d.]+)\s*(m³|立方米|m|米|t|吨|条|个|根)?")
RE_PLAN = re.compile(r"计划(?:完成)?\s*([\d.]+)\s*(m³|立方米|m|米|t|吨|条|个|根)?")
RE_PCT = re.compile(r"([\d.]+)\s*%")
RE_ITEM_NO = re.compile(r"^\s*(\d+)\s*[、.．]\s*(.+)$")
RE_SUBITEM = re.compile(r"^\s*[（(]\s*(\d+)\s*[)）]\s*(.+)$")


def norm_unit(u):
    if not u:
        return ""
    u = u.strip()
    return {"米": "m", "立方米": "m³", "吨": "t"}.get(u, u)


def fmt_stake(m):
    """格式化桩号区间"""
    start = "K%s+%s" % (m.group(1), m.group(2))
    if m.group(3):                      # 完整终点 K14+170
        return "%s~K%s+%s" % (start, m.group(3), m.group(4))
    if m.group(5):                      # 简写终点 K3+100—440
        return "%s~K%s+%s" % (start, m.group(1), m.group(5))
    return start


def parse_quantities(line):
    """提取计划/实际/累计/设计工程量"""
    q = {"stake": "", "plan": "", "actual": "", "cumulative": "", "design": "",
         "unit": "", "pct": ""}
    m = RE_STAKE_RANGE.search(line)
    if m:
        q["stake"] = fmt_stake(m)
    else:
        m = RE_STAKE.search(line)
        if m:
            q["stake"] = "K%s+%s" % (m.group(1), m.group(2))

    for key, rx in (("design", RE_DESIGN), ("cumulative", RE_CUMUL),
                    ("actual", RE_ACTUAL), ("plan", RE_PLAN)):
        mm = rx.search(line)
        if mm:
            q[key] = mm.group(1)
            if mm.group(2) and not q["unit"]:
                q["unit"] = norm_unit(mm.group(2))
    if not q["unit"]:
        for u in ("m³", "立方米", "米", "m", "吨", "t", "条", "个", "根"):
            if u in line:
                q["unit"] = norm_unit(u)
                break
    mp = RE_PCT.search(line)
    if mp:
        q["pct"] = mp.group(1) + "%"
    return q


def split_proc(line):
    """拆分「工序 - 子项：内容」结构，返回 (工序, 内容)"""
    body = RE_ITEM_NO.sub(r"\2", line).strip().rstrip("；;。")
    # 形如 "防浪墙 - 支模：计划 K14+100~K14+170..."
    m = re.match(r"^(.+?)\s*[-—–]\s*(.+?)\s*[：:]\s*(.*)$", body)
    if m:
        return (m.group(1).strip() + " - " + m.group(2).strip()), m.group(3).strip()
    # 形如 "石虎线：水稳检测"
    m = re.match(r"^([^：:]{2,12})\s*[：:]\s*(.+)$", body)
    if m:
        return m.group(1).strip(), m.group(2).strip()
    return "", body


def clean_content(body):
    """提取纯工序内容：保留工序名与动作，去掉数量描述"""
    c = body
    # 去掉「计划完成XX米，实际完成XX米，累计完成XX米」等数量串
    c = re.sub(r"[，,]?\s*(计划|实际|累计)(完成)?[^，,；;。]*", "", c)
    # 去掉设计工程量括注
    c = re.sub(r"[（(]\s*设计[^)）]*[)）]", "", c)
    # 去掉桩号区间
    c = RE_STAKE_RANGE.sub("", c)
    c = RE_STAKE.sub("", c)
    c = re.sub(r"^\s*[：:]\s*", "", c)
    c = re.sub(r"\s*[，,；;]\s*", " ", c)
    c = re.sub(r"\s+", " ", c).strip(" ，,；;。~～-—")
    return c


# ── 主解析 ──
# 段落标题剥离项目名后为空时（标题只有项目名，如「一、提升西」），沿用当前段落类别；
# 无前序类别则归「今日完成」。这类日报在国内施工群很常见，若直接丢弃会静默丢数据。
SEC_DEFAULT = "today"


def parse_daily_report(msg):
    """解析一条结构化日报，返回 {project, date, items:[...], sections:{...}}"""
    text = msg["content"]
    lines = [l.rstrip() for l in text.split("\n")]
    date = msg["time"][:10]

    title = lines[0] if lines else ""
    project = detect_project(title) or detect_project(text)

    result = {
        "project": project, "date": date, "time": msg["time"],
        "sender": msg["sender"], "title": title.strip(),
        "today": [], "tomorrow": [],
        "today_material": [], "today_person": [], "today_machine": [],
        "tomorrow_material": [], "tomorrow_person": [], "tomorrow_machine": [],
        "issue": [],
    }

    cur = None      # 当前段落类别
    cur_proj = project
    # 统计「正文里像列表项的行数」，用于漏解析自检
    n_body_items = 0
    n_parsed_items = 0

    for raw in lines[1:]:
        line = raw.strip()
        if not line:
            continue

        # 段落标题：一、xxx  /  一、xxx：  /  （1）xxx
        m = re.match(r"^([一二三四五六七八九十]+)\s*[、.．]\s*(.+?)[：:]?\s*$", line)
        if m:
            t = m.group(2).strip()
            # 标题可能含项目名，如「示例项目A今日完成情况」
            p = detect_project(t)
            if p:
                cur_proj = p
            # 剥离项目名后再判定段落类别
            t2 = t
            for proj, kws in PROJECTS.items():
                for kw in kws:
                    t2 = t2.replace(kw, "")
            cat = classify_section(t2.strip()) or classify_section(t)
            if cat is None:
                # 标题只含项目名（如「一、提升西」）：沿用当前类别，
                # 无前序类别则归「今日完成」，避免整段条目被静默丢弃。
                cat = cur or SEC_DEFAULT
                result.setdefault("_inferred_sections", []).append(
                    {"title": t, "project": cur_proj, "assumed": cat})
            cur = cat
            continue

        if cur is None:
            continue

        # 列表项：1、xxx  /  （1）xxx
        mi = RE_ITEM_NO.match(line) or RE_SUBITEM.match(line)
        if mi:
            body = mi.group(2).strip()
            n_body_items += 1
        elif re.match(r"^\d", line):
            body = re.sub(r"^\d+\s*", "", line).strip()
            n_body_items += 1
        else:
            # 续行：并入上一条
            if result[cur]:
                result[cur][-1]["raw"] += " " + line
            continue

        if not body:
            continue

        q = parse_quantities(body)
        proc, rest = split_proc(body)
        content = clean_content(rest) if proc else clean_content(body)
        # 原文只含量串时 clean_content 会剥离成空，回退显示工序名，
        # 保证「施工内容」列不出现空白行（工序已识别时）。
        if not content:
            content = proc if proc else body
        result[cur].append({
            "project": cur_proj,
            "date": date,
            "proc": proc,
            "content": content,
            "stake": q["stake"],
            "plan": q["plan"], "actual": q["actual"],
            "cumulative": q["cumulative"], "design": q["design"],
            "unit": q["unit"], "pct": q["pct"],
            "raw": body,
        })
        n_parsed_items += 1

    # 漏解析自检：正文有列表项但解析出的条目明显偏少时告警
    if n_body_items and n_parsed_items < n_body_items:
        result["_parse_warning"] = (
            "正文识别到 %d 个列表项，仅解析出 %d 条（可能被跳过）"
            % (n_body_items, n_parsed_items))
    elif n_body_items == 0 and text.strip():
        result["_parse_warning"] = "未识别到任何列表项（正文可能格式异常）"

    return result


def is_daily_report(msg):
    if msg.get("type") != "文本":
        return False
    c = msg.get("content", "")
    if len(c) < 120:
        return False
    return any(k in c for k in SEC_TODAY + SEC_TOMORROW)


def strip_project_prefix(text, project):
    """去掉施工内容开头的项目名前缀（现场播报常见）"""
    if not project:
        return text
    for kw in PROJECTS.get(project, []):
        if text.startswith(kw):
            return text[len(kw):].strip(" ，,、")
    return text


# ── 即时播报（单条施工内容）──
def parse_broadcast(msg):
    c = msg.get("content", "").strip()
    if len(c) < 4 or len(c) > 60:
        return None
    if c in ("收到", "好的", "[强]", "1", "2", "收到。", "好的。", "OK", "ok"):
        return None
    if any(k in c for k in ("通知", "转发", "欢迎", "检查", "会议", "学习")):
        return None
    proj = detect_project(c)
    if not proj:
        return None
    q = parse_quantities(c)
    proc, rest = split_proc(c)
    content = clean_content(rest) if proc else clean_content(c)
    content = strip_project_prefix(content, proj)
    # 原文只含量串时 clean_content 会剥离成空，回退显示工序名
    if not content:
        content = proc if proc else c
    return {
        "project": proj,
        "date": msg["time"][:10],
        "proc": proc,
        "content": content,
        "stake": q["stake"],
        "plan": q["plan"], "actual": q["actual"],
        "cumulative": q["cumulative"], "design": q["design"],
        "unit": q["unit"], "pct": q["pct"],
        "raw": c,
        "sender": msg["sender"],
        "time": msg["time"],
    }


if __name__ == "__main__":
    _raw = os.environ.get("RAW_JSON") or "raw_7d.json"
    d = json.load(open(_raw, encoding="utf-8"))
    ms = d["messages"]
    reports = [parse_daily_report(m) for m in ms if is_daily_report(m)]
    print("结构化日报: %d 条" % len(reports))
    from collections import Counter
    print("按项目:", dict(Counter(r["project"] for r in reports)))
    print()
    for r in reports[:3]:
        print("【%s】%s  today=%d tomorrow=%d" %
              (r["date"], r["project"], len(r["today"]), len(r["tomorrow"])))
        for it in r["today"][:3]:
            print("   今日 | %-14s | %s | 桩号=%s 实际=%s 累计=%s 设计=%s %s" %
                  (it["proc"][:14], it["content"][:28], it["stake"],
                   it["actual"], it["cumulative"], it["design"], it["unit"]))
