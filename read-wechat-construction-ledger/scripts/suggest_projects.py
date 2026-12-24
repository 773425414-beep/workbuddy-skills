#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""从指定数据源的近期消息中自动识别候选项目名，供用户确认。

用途：免去手工填写项目清单。识别结果只是**候选**，必须由用户确认或修改。

用法：
    python3 suggest_projects.py <源名称>            # 扫描近 30 天
    python3 suggest_projects.py <源名称> --days 60
    python3 suggest_projects.py <源名称> --json
    python3 suggest_projects.py <源名称> --top 15

识别策略（按置信度从高到低）：
    高  段落标题中的项目名，如「一、XX项目今日完成情况」
    中  日报首行标题，如「XX工程施工日报」
    低  正文中的工程后缀短语，如「XX桥」「XX标段」（需人工甄别）

注意：低置信度候选含噪音（如「本工程」「该标段」），脚本已过滤常见停用词，
      但仍需用户核对。
"""
import argparse
import datetime
import json
import os
import re
import sys
from collections import Counter, OrderedDict

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import _wxio  # noqa: E402

# 段落标题关键词（与 parse_daily.py 保持一致）
SEC_TODAY = ["今日完成情况", "本日施工情况", "今日计划完成", "今日施工内容",
             "今日施工情况", "进度情况", "施工情况", "完成情况"]
SEC_TOMORROW = ["明日施工计划", "明日计划", "下一步计划", "明日测量计划"]
SEC_ALL = SEC_TODAY + SEC_TOMORROW

# 段落标题：「一、XXX今日完成情况」
RE_SEC_TITLE = re.compile(
    r"^[一二三四五六七八九十]+\s*[、.．]\s*(.+?)\s*[：:]?\s*$")

# 工程后缀短语
RE_SUFFIX = re.compile(
    r"([一-龥A-Za-z0-9]{2,14}?"
    r"(?:工程|大桥|小桥|中桥|桥|水闸|闸|海堤|堤|标段|项目|路段|线路|路基|涵洞|隧道))")

# 段落类别名（不是项目名，必须剔除）
SECTION_NAMES = set(SEC_ALL) | {
    "人员情况", "今日人员情况", "明日人员情况",
    "机械情况", "今日机械情况", "明日机械情况",
    "材料情况", "今日材料情况", "明日材料情况",
    "存在问题", "问题", "整改要求", "提交时间", "报送时间",
    "天气", "天气情况", "安全情况", "质量情况", "环保情况",
    "文明施工", "现场照片", "施工照片", "照片", "备注", "说明",
    "今日完成", "明日计划", "当日完成", "次日计划",
    # 时间词剥离后的段落名残留
    "施工计划", "计划完成", "施工内容", "完成情况", "施工情况",
    "进度情况", "测量计划", "下一步计划",
}

# 时间词：出现在项目名前后时剥离（「XX村昨日完成情况」→「XX村」）
TIME_WORDS = ("昨日", "今日", "本日", "当天", "明日", "次日", "昨天", "今天",
              "本周", "上周", "本月", "上月")

# 停用词：这些前缀开头的候选基本是噪音
STOP_PREFIX = ("本", "该", "此", "各", "全", "分", "总", "新", "旧", "原",
               "本标", "该标", "此标", "本工", "该工", "此工", "本项", "该项",
               "今日", "明日", "昨日", "当天", "目前", "其中", "其他", "其余",
               "一标", "二标", "三标", "四标", "五标")

STOP_EXACT = {"工程", "项目", "标段", "大桥", "小桥", "中桥", "水闸", "海堤",
              "路基", "涵洞", "隧道", "桥梁", "路段", "线路", "施工", "完成",
              "计划", "情况", "今日完成情况", "明日施工计划",
              # 数量字段固定搭配，非项目名
              "设计工程", "设计工程量", "累计完成", "实际完成", "计划完成量"}


def find_wx():
    return _wxio.find_wx()


def fetch(wx, name, days):
    """导出近期消息。走 _wxio 临时文件重定向，避免 wx-daemon 继承管道句柄挂起。"""
    today = datetime.date.today()
    since = (today - datetime.timedelta(days=days)).isoformat()
    until = (today + datetime.timedelta(days=1)).isoformat()
    rc, out, err = _wxio.run([wx, "history", name, "--since", since, "--until", until,
                              "-n", "20000", "--json"], timeout=900)
    if rc != 0:
        return None, (err or out).strip()
    try:
        return json.loads(out).get("messages", []), None
    except json.JSONDecodeError as e:
        return None, "JSON 解析失败: %s" % e


def clean_candidate(s):
    s = s.strip(" 　，,。；;：:、（）()【】[]\"'“”")
    # 去掉日期：「2026.11.27 XX海堤...」「2026-11-27XX海堤...」
    s = re.sub(r"\d{4}\s*[.\-/年]\s*\d{1,2}\s*[.\-/月]\s*\d{1,2}\s*日?", "", s)
    # 去掉前导序号 / 残留数字（「27 XX海堤...」→「XX海堤...」）
    s = re.sub(r"^[0-9]+[\s.．、]*", "", s)
    s = re.sub(r"^[一二三四五六七八九十]+[、.．]", "", s)
    s = s.strip(" 　，,。；;：:、-")
    # 剥离时间词（尾部优先，再扫全身）
    for w in TIME_WORDS:
        if s.endswith(w):
            s = s[: -len(w)]
    for w in TIME_WORDS:
        s = s.replace(w, "")
    return s.strip(" 　，,。；;：:、-")


def is_noise(s):
    if not s or len(s) < 3 or len(s) > 24:
        return True
    if s in STOP_EXACT or s in SECTION_NAMES:
        return True
    # 剥离后仍是段落类别名（说明原文只有段落名）
    for k in SEC_ALL:
        if s and (s == k or s.endswith(k)):
            return True
    for p in STOP_PREFIX:
        if s.startswith(p):
            return True
    # 纯数字或含大量标点
    if re.fullmatch(r"[\d\W]+", s):
        return True
    return False


# 「数字 + 名词」片段（如「15号涵闸」「3号墩」）多为构筑物编号而非项目名，
# 低置信度候选里应降权，避免淹没真正的项目名。
RE_NUMBERED_FRAGMENT = re.compile(r"^\d+\s*[号#栋座跨联]\s*\S*$")


def is_numbered_fragment(s):
    return bool(RE_NUMBERED_FRAGMENT.match(s))


def extract(messages):
    """返回 {候选名: {'count': n, 'confidence': 'high|mid|low', 'samples': [...]}}"""
    cand = {}

    def add(name, conf, sample):
        name = clean_candidate(name)
        if is_noise(name):
            return
        if name not in cand:
            cand[name] = {"count": 0, "confidence": conf, "samples": []}
        cand[name]["count"] += 1
        # 置信度只升不降
        rank = {"low": 0, "mid": 1, "high": 2}
        if rank[conf] > rank[cand[name]["confidence"]]:
            cand[name]["confidence"] = conf
        if len(cand[name]["samples"]) < 2 and sample:
            cand[name]["samples"].append(sample[:50])

    n_report = 0
    for m in messages:
        if m.get("type") != "文本":
            continue
        text = m.get("content") or ""
        if len(text) < 120:
            continue
        if not any(k in text for k in SEC_ALL):
            continue
        n_report += 1
        lines = [l.strip() for l in text.split("\n") if l.strip()]
        if not lines:
            continue

        # 高置信度：段落标题里剥离段落名后的项目名
        for line in lines[1:]:
            mm = RE_SEC_TITLE.match(line)
            if not mm:
                continue
            t = mm.group(1).strip()
            proj = t
            for k in SEC_ALL:
                proj = proj.replace(k, "")
            proj = clean_candidate(proj)
            if proj and not is_noise(proj):
                add(proj, "high", line)

        # 高置信度：日报首行【…】标题里的工程名（E4）
        # 真正有效的项目名多来自首行【】标题，权重应高于正文后缀短语。
        first = lines[0]
        mb = re.search(r"【(.+?)】", first)
        if mb:
            inner = mb.group(1)
            # 剥掉日期等前缀后取工程名
            inner = re.sub(r"\d{4}\s*[.\-/年]\s*\d{1,2}\s*[.\-/月]\s*\d{1,2}\s*日?", "", inner)
            for suf in ("施工日报", "日报", "施工情况", "完成情况", "汇报"):
                if suf in inner:
                    inner = inner.split(suf)[0]
                    break
            inner = clean_candidate(inner)
            if inner and not is_noise(inner):
                add(inner, "high", first)

        # 中置信度：日报首行
        for suf in ("施工日报", "日报", "施工情况", "今日完成情况", "汇报"):
            if suf in first:
                head = clean_candidate(first.split(suf)[0])
                if head and not is_noise(head):
                    add(head, "mid", first)
                break

    # 低置信度：全文后缀短语（只在文本消息里扫，限制范围避免噪音爆炸）
    for m in messages:
        if m.get("type") != "文本":
            continue
        text = (m.get("content") or "")[:400]
        for mm in RE_SUFFIX.finditer(text):
            add(mm.group(1), "low", text)

    # 数字+名词片段标记（E4：供输出时降权展示）
    for name, v in cand.items():
        v["numbered_fragment"] = is_numbered_fragment(name)

    return cand, n_report


def main():
    ap = argparse.ArgumentParser(description="自动识别候选项目名")
    ap.add_argument("source", help="群聊或联系人名称（与 discover_sources.py 输出一致）")
    ap.add_argument("--days", type=int, default=30, help="扫描天数，默认 30")
    ap.add_argument("--top", type=int, default=20, help="输出前 N 个候选")
    ap.add_argument("--json", action="store_true")
    a = ap.parse_args()

    wx = find_wx()
    if not wx:
        print("[✗] 未找到 wx 命令", file=sys.stderr)
        return 4

    msgs, err = fetch(wx, a.source, a.days)
    if msgs is None:
        print("[✗] 导出失败：%s" % err, file=sys.stderr)
        if "找不到联系人" in str(err):
            print("    提示：请使用 discover_sources.py 列出的名称（备注名优先）",
                  file=sys.stderr)
        return 5

    cand, n_report = extract(msgs)

    rank = {"high": 0, "mid": 1, "low": 2}
    # 片段检测：仅对**低置信度**候选生效，且父项须为更高置信度。
    # 高/中置信度来自段落标题或日报首行，本身就是可靠的项目名，
    # 不应因正文里出现更长短语而被标为片段（会误导用户）。
    for name, v in cand.items():
        v["fragment_of"] = []
        if v["confidence"] != "low":
            continue
        for other, ov in cand.items():
            if (other != name and len(other) > len(name) and name in other
                    and rank[ov["confidence"]] < rank["low"]):
                v["fragment_of"].append(other)
    # 排序：置信度 → 数字片段降权 → 出现次数
    rows = sorted(cand.items(),
                  key=lambda kv: (rank[kv[1]["confidence"]],
                                  bool(kv[1].get("numbered_fragment")),
                                  -kv[1]["count"]))[:a.top]

    if a.json:
        print(json.dumps({
            "source": a.source,
            "days": a.days,
            "messages": len(msgs),
            "daily_reports": n_report,
            "candidates": [
                {"name": k, "count": v["count"],
                 "confidence": v["confidence"], "samples": v["samples"],
                 "fragment_of": v.get("fragment_of", []),
                 "numbered_fragment": bool(v.get("numbered_fragment"))}
                for k, v in rows
            ],
        }, ensure_ascii=False, indent=2))
        return 0

    print("数据源    : %s" % a.source)
    print("扫描范围  : 近 %d 天，%d 条消息，其中结构化日报 %d 条"
          % (a.days, len(msgs), n_report))
    print()
    if not rows:
        print("未识别到候选项目名。")
        print("可能原因：该数据源没有结构化日报，或项目名写法特殊。")
        print("此时需手工填写 projects 配置。")
        return 0

    print("── 候选项目名（需用户确认）──")
    label = {"high": "高", "mid": "中", "low": "低"}
    for i, (name, v) in enumerate(rows, 1):
        print("  %2d. [%s] %-24s 出现 %d 次" % (i, label[v["confidence"]], name, v["count"]))
        if v.get("fragment_of"):
            print("        ⚠ 可能是「%s」的片段" % "」「".join(v["fragment_of"][:2]))
        if v.get("numbered_fragment"):
            print("        ⚠ 数字+名词片段，多为构筑物编号而非项目名")
        for s in v["samples"][:1]:
            print("        例：%s" % s.replace("\n", " "))
    print()
    print("说明：")
    print("  [高] 来自段落标题或日报首行【】标题，可直接采用")
    print("  [中] 来自日报首行，建议核对")
    print("  [低] 来自正文后缀短语，含噪音，必须人工甄别")
    print()
    print("提示：子项归属（哪座桥 / 哪条线属于哪个标段）无法自动推断，")
    print("      需结合报送人与日报标题人工确认后写入 projects 关键词。")
    print()
    print("下一步：把确认后的项目名与关键词写入 ledger.config.json 的 sources[].projects")
    return 0


if __name__ == "__main__":
    sys.exit(main())
