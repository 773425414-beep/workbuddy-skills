#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""将微信群消息解析为台账素材（JSON），供表格生成使用"""
import json
import os
import re
import importlib.util
from collections import defaultdict, OrderedDict

HERE = os.path.dirname(os.path.abspath(__file__))
spec = importlib.util.spec_from_file_location("p", os.path.join(HERE, "parse_daily.py"))
p = importlib.util.module_from_spec(spec)
spec.loader.exec_module(p)

# 无法归类的记录统一填此标签，使其仍进入明细表与总表统计，
# 保证「KPI 总数 = 项目行合计 = 明细行数」三向一致。
UNCLASSIFIED = "（未归类）"

MAT = os.environ["MAT_DIR"]
os.makedirs(MAT, exist_ok=True)

# per-source 项目清单覆盖：PROJECTS_JSON 为 {"项目名": ["关键词", ...]}
# 未提供时沿用 parse_daily.py 的内置/配置清单。
_pj = os.environ.get("PROJECTS_JSON")
if _pj:
    try:
        p.PROJECTS = OrderedDict((k, list(v)) for k, v in json.loads(_pj).items())
    except Exception as e:  # noqa: BLE001
        print("[!] PROJECTS_JSON 解析失败（%s），沿用默认项目清单" % e)

RAW = os.environ.get("RAW_JSON") or os.path.join(HERE, "raw_7d.json")
d = json.load(open(RAW, encoding="utf-8"))
ms = d["messages"]

# ══ 1. 工序级明细（今日完成 + 明日计划）══
rows = []
reports = []
parse_warnings = []
for m in ms:
    if not p.is_daily_report(m):
        continue
    r = p.parse_daily_report(m)
    reports.append(r)
    # 收集解析器自检告警（疑似漏解析），在结尾统一提示
    if r.get("_parse_warning"):
        parse_warnings.append((r["date"], r.get("sender", ""), r["_parse_warning"]))
    for sec, label in (("today", "今日完成"), ("tomorrow", "明日计划")):
        for it in r[sec]:
            rows.append({
                "项目": it["project"] or UNCLASSIFIED,
                "日期": it["date"],
                "类别": label,
                "工序": it["proc"],
                "施工内容": it["content"],
                "桩号": it["stake"],
                "计划量": it["plan"],
                "实际量": it["actual"],
                "累计量": it["cumulative"],
                "设计量": it["design"],
                "单位": it["unit"],
                "完成率": it["pct"],
                "报送人": r["sender"],
                "报送时间": r["time"],
                "原文": it["raw"],
            })

# 即时播报也纳入明细（类别=现场播报）
for m in ms:
    if p.is_daily_report(m):
        continue
    b = p.parse_broadcast(m)
    if b:
        rows.append({
            "项目": b["project"] or UNCLASSIFIED, "日期": b["date"], "类别": "现场播报",
            "工序": b["proc"], "施工内容": b["content"], "桩号": b["stake"],
            "计划量": b["plan"], "实际量": b["actual"], "累计量": b["cumulative"],
            "设计量": b["design"], "单位": b["unit"], "完成率": b["pct"],
            "报送人": b["sender"], "报送时间": b["time"], "原文": b["raw"],
        })

rows.sort(key=lambda x: (x["项目"], x["日期"], x["类别"]), reverse=False)
json.dump(rows, open(os.path.join(MAT, "工序明细.json"), "w", encoding="utf-8"),
          ensure_ascii=False, indent=1)

# ══ 2. 资源投入（人员/机械/材料）══
res = []
for r in reports:
    for sec, kind in (("today_person", "人员"), ("today_machine", "机械"),
                      ("today_material", "材料"),
                      ("tomorrow_person", "明日人员"), ("tomorrow_machine", "明日机械"),
                      ("tomorrow_material", "明日材料")):
        for it in r[sec]:
            res.append({
                "项目": it["project"] or r["project"] or "",
                "日期": r["date"],
                "类别": kind,
                "内容": it["raw"],
                "报送人": r["sender"],
            })
json.dump(res, open(os.path.join(MAT, "资源投入.json"), "w", encoding="utf-8"),
          ensure_ascii=False, indent=1)

# ══ 3. 项目级汇总（每日）══
daily = defaultdict(lambda: {
    "today": [], "tomorrow": [], "person": [], "machine": [], "material": [],
    "issue": [], "senders": set(), "broadcast": [],
})
for r in reports:
    for it in r["today"]:
        daily[(it["project"] or r["project"], r["date"])]["today"].append(it)
    for it in r["tomorrow"]:
        daily[(it["project"] or r["project"], r["date"])]["tomorrow"].append(it)
    for sec, k in (("today_person", "person"), ("today_machine", "machine"),
                   ("today_material", "material"), ("issue", "issue")):
        for it in r[sec]:
            daily[(it["project"] or r["project"], r["date"])][k].append(it)
    daily[(r["project"], r["date"])]["senders"].add(r["sender"])

for row in rows:
    if row["类别"] == "现场播报":
        daily[(row["项目"], row["日期"])]["broadcast"].append(row)

summary = []
# 项目名可能为 None（无法归类的消息），排序 key 需兜底为字符串，
# 否则 str 与 NoneType 比较会抛 TypeError
for (proj, date), v in sorted(daily.items(),
                          key=lambda x: (x[0][0] or "", x[0][1] or "")):
    if not proj:
        continue
    summary.append({
        "项目": proj,
        "日期": date,
        "今日完成项数": len(v["today"]),
        "明日计划项数": len(v["tomorrow"]),
        "现场播报条数": len(v["broadcast"]),
        "今日完成摘要": "；".join(
            (it["proc"] + (" " + it["stake"] if it["stake"] else "")) or it["content"]
            for it in v["today"][:8]),
        "明日计划摘要": "；".join(
            (it["proc"] + (" " + it["stake"] if it["stake"] else "")) or it["content"]
            for it in v["tomorrow"][:8]),
        "人员": "；".join(it["raw"] for it in v["person"]),
        "机械": "；".join(it["raw"] for it in v["machine"]),
        "材料": "；".join(it["raw"] for it in v["material"]),
        "存在问题": "；".join(it["raw"] for it in v["issue"]),
        "报送人": "、".join(sorted(v["senders"])),
    })
json.dump(summary, open(os.path.join(MAT, "项目日汇总.json"), "w", encoding="utf-8"),
          ensure_ascii=False, indent=1)

# ══ 4. 照片索引 ══
photos = []
for m in ms:
    if m.get("type") == "图片":
        photos.append({
            "照片编号": "P%s-%s" % (m["time"][:10].replace("-", ""), m["local_id"]),
            "日期": m["time"][:10],
            "时间": m["time"][11:],
            "报送人": m["sender"],
            "微信local_id": m["local_id"],
            "timestamp": m["timestamp"],
        })
photos.sort(key=lambda x: (x["日期"], x["时间"]))
json.dump(photos, open(os.path.join(MAT, "照片索引.json"), "w", encoding="utf-8"),
          ensure_ascii=False, indent=1)

# ══ 5. 项目清单 ══
projs = OrderedDict()
for row in rows:
    if row["项目"]:
        projs.setdefault(row["项目"], set()).add(row["日期"])
# 未归类排到最后，避免干扰正常项目排序
if UNCLASSIFIED in projs:
    projs[UNCLASSIFIED] = projs.pop(UNCLASSIFIED)
projlist = [{"项目": k, "有数据日期数": len(v),
             "日期范围": "%s ~ %s" % (min(v), max(v))}
            for k, v in sorted(projs.items())]
json.dump(projlist, open(os.path.join(MAT, "项目清单.json"), "w", encoding="utf-8"),
          ensure_ascii=False, indent=1)

print("素材已生成于 %s" % MAT)
print("  工序明细 %d 行" % len(rows))
print("  资源投入 %d 行" % len(res))
print("  项目日汇总 %d 行" % len(summary))
print("  照片索引 %d 行" % len(photos))
print("  项目清单 %d 个" % len(projlist))
print()

# ── 解析自检告警（疑似漏解析）──
if parse_warnings:
    print("[!] 解析自检发现 %d 条日报可能漏解析，请核对「原文」列：" % len(parse_warnings))
    for date, sender, warn in parse_warnings[:10]:
        print("    %s %s：%s" % (date, sender, warn))
    if len(parse_warnings) > 10:
        print("    …… 另有 %d 条" % (len(parse_warnings) - 10))
    print()

# ── 「本期无记录」显式提示（F2）──
# 配置了项目但本期没有任何记录时，日志必须显式说明，避免用户误以为漏数据。
configured = set()
_pj2 = os.environ.get("PROJECTS_JSON")
if _pj2:
    try:
        configured = set(json.loads(_pj2).keys())
    except Exception:  # noqa: BLE001
        pass
if configured:
    have = set(x["项目"] for x in projlist)
    missing = sorted(configured - have)
    if missing:
        print("[i] 以下 %d 个项目本期无可归类记录（非漏数据）：" % len(missing))
        for name in missing:
            print("    · %s" % name)
        print("    可能原因：本期无结构化日报，或现场播报被排除规则过滤（如含「检查」「会议」等词）")
        print()

for x in projlist:
    print("  %-30s %2d 天  %s" % (x["项目"], x["有数据日期数"], x["日期范围"]))
