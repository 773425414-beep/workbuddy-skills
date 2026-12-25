#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""施工台账 Excel 构建器（openpyxl 直写，跨平台）。

为什么不用 buildxlsx.mjs
------------------------
旧链路依赖 WorkBuddy 表格引擎的 ``buildxlsx.mjs``，该脚本在 sheetagent 各版本间
反复出现/消失（5.12.3 已移除、5.13.x 又回来），把它作为唯一入口会让技能随宿主
升级而失效。本脚本用 openpyxl 直写，**不依赖任何 WorkBuddy 内部脚本**。

产物与 ``ledger.spec.mjs`` + ``buildxlsx.mjs`` 等价：5 个工作表、跨表公式、
样式、条件格式、冻结窗格、列宽行高、自动筛选、合并单元格。

公式缓存值
----------
openpyxl 写入的公式只是字符串、不带缓存值，任何读缓存值的程序
（``load_workbook(data_only=True)``、pandas、微信/邮件附件预览器）都会读到 None。
本脚本按三级降级补齐缓存值：

    1. ``recalc.py``（WorkBuddy editor_sdk 公式引擎）—— 真实引擎，可报公式错误
    2. 本脚本内置计算 —— 公式语义已知（COUNTIF/COUNTIFS/COUNTA/SUM），直接算
    3. 都不行 —— 仅告警，Excel/WPS 打开时会自动重算

第 2 级是主路径：这些公式全部是对已知数据的聚合，无需外部引擎，也避免了
``formulas`` 库（依赖 numpy/scipy，安装约 11 分钟）这一重依赖。

用法：
    MAT_DIR=... PERIOD=... GEN_DATE=... python3 build_xlsx.py <输出.xlsx>

环境变量：
    MAT_DIR       素材目录（build_materials.py 的输出）—— 必填
    PERIOD        统计期间文本，如 "2026-12-17 ~ 2026-12-24"
    GEN_DATE      生成日期，如 "2026-12-24"
    LEDGER_TITLE  台账标题，默认「施工台账总表」
    SOURCE_DESC   数据来源描述，默认「微信群」
    LEDGER_ENGINE 设为 "none" 可跳过 recalc.py（仅用内置计算）

退出码：0 成功 / 1 参数或素材错误 / 6 构建失败
"""
import json
import os
import re
import shutil
import sys
import tempfile
import zipfile
from xml.etree import ElementTree as ET

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
import _wxio  # noqa: E402

MAT = os.environ.get("MAT_DIR")
if not MAT:
    print("build_xlsx: 缺少环境变量 MAT_DIR（素材目录）", file=sys.stderr)
    sys.exit(1)

PERIOD = os.environ.get("PERIOD", "")
GEN_DATE = os.environ.get("GEN_DATE", "")
LEDGER_TITLE = os.environ.get("LEDGER_TITLE") or "施工台账总表"
SOURCE_DESC = os.environ.get("SOURCE_DESC") or "微信群"

SML_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
ET.register_namespace("", SML_NS)

THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _fill(hexcolor):
    return PatternFill(start_color=hexcolor.lstrip("#"),
                       end_color=hexcolor.lstrip("#"), fill_type="solid")


def _font(bold=False, size=11, color="000000"):
    return Font(bold=bold, size=size, color=color.lstrip("#"))


def _align(h="left", v="center", wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)


# ── 样式表（与 ledger.spec.mjs 的 styles 一一对应）──
STYLES = {
    "th":   {"font": _font(True, 11, "FFFFFF"), "fill": _fill("4472C4"),
             "alignment": _align("center", "center", True), "border": BORDER},
    "thS":  {"font": _font(True, 11, "FFFFFF"), "fill": _fill("2F5597"),
             "alignment": _align("center", "center", True), "border": BORDER},
    "title": {"font": _font(True, 14, "1F3864"),
              "alignment": _align("center", "center")},
    "sub":  {"font": _font(False, 9, "595959"),
             "alignment": _align("left", "center")},
    "td":   {"alignment": _align("left", "center"), "border": BORDER},
    "tdC":  {"alignment": _align("center", "center"), "border": BORDER},
    "tdW":  {"alignment": _align("left", "top", True), "border": BORDER},
    "tdN":  {"alignment": _align("right", "center"), "border": BORDER,
             "number_format": "#,##0.##"},
    "tdSum": {"font": _font(True), "fill": _fill("D9E2F3"),
              "alignment": _align("right", "center"), "border": BORDER,
              "number_format": "#,##0"},
    "sumL": {"font": _font(True), "fill": _fill("D9E2F3"),
             "alignment": _align("left", "center"), "border": BORDER},
    "sumC": {"font": _font(True), "fill": _fill("D9E2F3"),
             "alignment": _align("center", "center"), "border": BORDER,
             "number_format": "#,##0"},
    "kpi":  {"font": _font(True, 11, "1F3864"), "fill": _fill("D9E2F3"),
             "alignment": _align("center", "center"), "border": BORDER},
    "kpiV": {"font": _font(True, 14, "C00000"), "fill": _fill("F2F2F2"),
             "alignment": _align("center", "center"), "border": BORDER,
             "number_format": "#,##0"},
    "note": {"font": _font(False, 9, "7F7F7F"),
             "alignment": _align("left", "top", True)},
}


def apply_style(cell, key):
    st = STYLES.get(key)
    if not st:
        return
    for attr, val in st.items():
        setattr(cell, attr, val)


def put(ws, row, col, spec, cache=None):
    """按 ``{v:...}`` / ``{f:...}`` / ``{style:...}`` 写入单元格。

    公式格同时把计算结果登记到 ``cache``（``{(sheet, coord): value}``），
    供后续注入缓存值。
    """
    cell = ws.cell(row=row, column=col)
    if "f" in spec and spec["f"]:
        cell.value = spec["f"]
        if cache is not None and spec.get("_val") is not None:
            cache[(ws.title, cell.coordinate)] = spec["_val"]
    elif "v" in spec:
        cell.value = spec["v"]
    apply_style(cell, spec.get("style"))
    return cell


def write_rows(ws, rows, cache=None, start=1):
    """写入二维 spec 数组，返回下一个空行号。"""
    r = start
    for row in rows:
        if row:
            for c, spec in enumerate(row, 1):
                put(ws, r, c, spec, cache)
        r += 1
    return r


def set_columns(ws, widths):
    for letter, w in widths.items():
        ws.column_dimensions[letter].width = w


def set_row_heights(ws, heights):
    for idx, h in heights.items():
        ws.row_dimensions[idx].height = h


def num(s):
    """把素材里的数量字符串转成数字；空值返回 None。"""
    if s is None or s == "":
        return None
    try:
        return float(s)
    except (TypeError, ValueError):
        return None


def rd(name):
    with open(os.path.join(MAT, name), encoding="utf-8") as f:
        return json.load(f)


def rd_opt(name):
    """读可选素材：文件不存在返回空列表（附件阶段可能未运行或本期无文件）。"""
    p = os.path.join(MAT, name)
    if not os.path.isfile(p):
        return []
    try:
        with open(p, encoding="utf-8") as f:
            return json.load(f)
    except Exception as e:  # noqa: BLE001
        print("[!] 读取 %s 失败（%s），该表按空处理" % (name, e))
        return []


# ══════════════════════════════════════════════════════════════
# 读取素材
# ══════════════════════════════════════════════════════════════
detail = rd("工序明细.json")
daily = rd("项目日汇总.json")
res = rd("资源投入.json")
photos = rd("照片索引.json")
projlist = rd("项目清单.json")
attachments = rd_opt("文件附件索引.json")

P = len(projlist)
if P == 0:
    print("build_xlsx: 项目清单为空（0 个项目），拒绝生成空台账", file=sys.stderr)
    print("    合计行区间会退化为 SUM(B8:B7) 这类倒置区间，引擎算不出结果。",
          file=sys.stderr)
    sys.exit(6)
if not detail:
    print("build_xlsx: 工序明细为空（0 行），拒绝生成空台账", file=sys.stderr)
    sys.exit(6)

# ══════════════════════════════════════════════════════════════
# 内置公式求值（用于缓存值）
# ══════════════════════════════════════════════════════════════
CNT_BY_CAT = {}
for x in detail:
    CNT_BY_CAT[x.get("类别", "")] = CNT_BY_CAT.get(x.get("类别", ""), 0) + 1


def cnt_proj_cat(proj, cat):
    return sum(1 for x in detail
               if x.get("项目") == proj and x.get("类别") == cat)


wb = Workbook()
wb.remove(wb.active)
CACHE = {}

# ══════════════════════════════════════════════════════════════
# Sheet 1: 总表汇总
# ══════════════════════════════════════════════════════════════
R0 = 8                      # 数据起始行
R1 = R0 + P - 1             # 数据末行
RS = R1 + 1                 # 合计行
DR = len(detail) + 1        # 明细表数据末行
# 空表时 +1 会得到 1，公式退化为 A2:A1 这种**倒置区间**（Excel 虽返回 0，
# 但 WPS / 预览器可能报错）。下限锁到 2，即 A2:A2。
PR = max(len(photos) + 1, 2)        # 照片表数据末行
AR = max(len(attachments) + 1, 2)   # 附件表数据末行

ws = wb.create_sheet("总表汇总")

put(ws, 1, 1, {"v": LEDGER_TITLE, "style": "title"})
put(ws, 2, 1, {"v": "数据来源：%s｜统计期间：%s｜生成时间：%s"
               % (SOURCE_DESC, PERIOD, GEN_DATE), "style": "sub"})
ws.merge_cells("A1:J1")
ws.merge_cells("A2:J2")

for i, label in enumerate(["项目数", "工序记录", "今日完成", "明日计划",
                           "现场播报", "施工照片", "文件附件"], 1):
    put(ws, 4, i, {"v": label, "style": "kpi"})

kpi_specs = [
    {"v": P, "style": "kpiV"},
    {"f": "=COUNTA(工序明细!A2:A%d)" % DR, "style": "kpiV", "_val": len(detail)},
    {"f": '=COUNTIF(工序明细!C:C,"今日完成")', "style": "kpiV",
     "_val": CNT_BY_CAT.get("今日完成", 0)},
    {"f": '=COUNTIF(工序明细!C:C,"明日计划")', "style": "kpiV",
     "_val": CNT_BY_CAT.get("明日计划", 0)},
    {"f": '=COUNTIF(工序明细!C:C,"现场播报")', "style": "kpiV",
     "_val": CNT_BY_CAT.get("现场播报", 0)},
    {"f": "=COUNTA(照片索引!A2:A%d)" % PR, "style": "kpiV", "_val": len(photos)},
    {"f": "=COUNTA(文件附件!A2:A%d)" % AR, "style": "kpiV",
     "_val": len(attachments)},
]
for i, spec in enumerate(kpi_specs, 1):
    put(ws, 5, i, spec, CACHE)

head = ["项目", "有数据天数", "日期范围", "今日完成项", "明日计划项", "现场播报条",
        "工序记录合计", "照片数", "涉及报送人", "报送人清单"]
for i, h in enumerate(head, 1):
    put(ws, 7, i, {"v": h, "style": "thS"})

for i, p in enumerate(projlist):
    r = R0 + i
    proj = p["项目"]
    senders = []
    for x in detail:
        s = x.get("报送人")
        if x.get("项目") == proj and s and s not in senders:
            senders.append(s)
    n_today = cnt_proj_cat(proj, "今日完成")
    n_tom = cnt_proj_cat(proj, "明日计划")
    n_bc = cnt_proj_cat(proj, "现场播报")

    put(ws, r, 1, {"v": proj, "style": "td"})
    put(ws, r, 2, {"v": p["有数据日期数"], "style": "tdC"})
    put(ws, r, 3, {"v": p["日期范围"], "style": "tdC"})
    put(ws, r, 4, {"f": '=COUNTIFS(工序明细!$A:$A,$A%d,工序明细!$C:$C,"今日完成")' % r,
                   "style": "tdN", "_val": n_today}, CACHE)
    put(ws, r, 5, {"f": '=COUNTIFS(工序明细!$A:$A,$A%d,工序明细!$C:$C,"明日计划")' % r,
                   "style": "tdN", "_val": n_tom}, CACHE)
    put(ws, r, 6, {"f": '=COUNTIFS(工序明细!$A:$A,$A%d,工序明细!$C:$C,"现场播报")' % r,
                   "style": "tdN", "_val": n_bc}, CACHE)
    put(ws, r, 7, {"f": "=SUM(D%d:F%d)" % (r, r), "style": "tdN",
                   "_val": n_today + n_tom + n_bc}, CACHE)
    put(ws, r, 8, {"v": None, "style": "tdC"})
    put(ws, r, 9, {"v": len(senders), "style": "tdC"})
    put(ws, r, 10, {"v": "、".join(senders), "style": "tdW"})

tot_days = sum(p["有数据日期数"] for p in projlist)
tot_today = CNT_BY_CAT.get("今日完成", 0)
tot_tom = CNT_BY_CAT.get("明日计划", 0)
tot_bc = CNT_BY_CAT.get("现场播报", 0)

put(ws, RS, 1, {"v": "合计", "style": "sumL"})
put(ws, RS, 2, {"f": "=SUM(B%d:B%d)" % (R0, R1), "style": "sumC",
                "_val": tot_days}, CACHE)
put(ws, RS, 3, {"v": "—", "style": "sumC"})
put(ws, RS, 4, {"f": "=SUM(D%d:D%d)" % (R0, R1), "style": "sumC",
                "_val": tot_today}, CACHE)
put(ws, RS, 5, {"f": "=SUM(E%d:E%d)" % (R0, R1), "style": "sumC",
                "_val": tot_tom}, CACHE)
put(ws, RS, 6, {"f": "=SUM(F%d:F%d)" % (R0, R1), "style": "sumC",
                "_val": tot_bc}, CACHE)
put(ws, RS, 7, {"f": "=SUM(G%d:G%d)" % (R0, R1), "style": "sumC",
                "_val": tot_today + tot_tom + tot_bc}, CACHE)
put(ws, RS, 8, {"v": None, "style": "sumC"})
put(ws, RS, 9, {"v": None, "style": "sumC"})
put(ws, RS, 10, {"v": None, "style": "sumL"})

note_r = RS + 2
put(ws, note_r, 1, {"v": "说明", "style": "thS"})
put(ws, note_r, 2, {"v": "内容", "style": "thS"})
notes = [
    ("统计口径", "「今日完成」「明日计划」来自结构化日报段落；「现场播报」来自群内单条即时消息。三类均计入工序记录合计。"),
    ("数量字段", "计划量/实际量/累计量/设计量单位不统一（m / m³ / t / 条 / 个 / 根），故总表只统计项数，不做跨单位求和。"),
    ("照片归集", "微信图片消息无法可靠关联到具体工序，照片数按全群统计，详见「照片索引」表。"),
    ("文件附件", "群内发送的文档（PDF / Word / Excel 等）按「匹配级别」与「解析状态」两列核查："
                 "L1-精确可放心引用；L2-包含与 L3-时间窗口需人工确认「本地路径」；"
                 "「未落盘」表示微信里未点开下载，在微信中打开该文件后重跑即可。详见「文件附件」表。"),
    ("数据缺口", "部分项目仅个别日期有独立日报；人员/机械/材料仅少数项目按固定格式报送。"),
    ("复核方式", "「工序明细」表保留「原文」列（微信原始文本），可逐条回溯核对。"),
]
# 数据质量提示：工程量字段填充率（数据源问题，需推动群内按固定格式报送）
_q_fields = ["计划量", "实际量", "累计量", "设计量", "完成率"]
_n = len(detail)
_rates = []
for fld in _q_fields:
    filled = sum(1 for x in detail if str(x.get(fld) or "").strip())
    _rates.append("%s %.1f%%" % (fld, 100.0 * filled / _n))
notes.append(("数据质量", "工程量字段填充率：%s。填充率偏低属数据源问题（群内未按固定格式报送），非解析缺陷。"
              % "、".join(_rates)))
for k, v in notes:
    note_r += 1
    put(ws, note_r, 1, {"v": k, "style": "td"})
    put(ws, note_r, 2, {"v": v, "style": "tdW"})

set_columns(ws, {"A": 30, "B": 11, "C": 22, "D": 11, "E": 11,
                 "F": 11, "G": 12, "H": 9, "I": 11, "J": 40})
set_row_heights(ws, {1: 34, 2: 20, 4: 22, 5: 30, 7: 30})
ws.freeze_panes = "B%d" % R0
ws.conditional_formatting.add(
    "G%d:G%d" % (R0, R1),
    CellIsRule(operator="greaterThanOrEqual", formula=["60"],
               fill=_fill("C6EFCE"), font=_font(False, 11, "006100")))

# ══════════════════════════════════════════════════════════════
# Sheet 2: 工序明细
# ══════════════════════════════════════════════════════════════
ws = wb.create_sheet("工序明细")
detail_head = ["项目", "日期", "类别", "工序", "施工内容", "桩号",
               "计划量", "实际量", "累计量", "设计量", "单位", "完成率",
               "报送人", "报送时间", "原文"]
for i, h in enumerate(detail_head, 1):
    put(ws, 1, i, {"v": h, "style": "th"})

for r, x in enumerate(detail, 2):
    put(ws, r, 1, {"v": x.get("项目"), "style": "td"})
    put(ws, r, 2, {"v": x.get("日期"), "style": "tdC"})
    put(ws, r, 3, {"v": x.get("类别"), "style": "tdC"})
    put(ws, r, 4, {"v": x.get("工序"), "style": "td"})
    put(ws, r, 5, {"v": x.get("施工内容"), "style": "td"})
    put(ws, r, 6, {"v": x.get("桩号"), "style": "tdC"})
    put(ws, r, 7, {"v": num(x.get("计划量")), "style": "tdN"})
    put(ws, r, 8, {"v": num(x.get("实际量")), "style": "tdN"})
    put(ws, r, 9, {"v": num(x.get("累计量")), "style": "tdN"})
    put(ws, r, 10, {"v": num(x.get("设计量")), "style": "tdN"})
    put(ws, r, 11, {"v": x.get("单位"), "style": "tdC"})
    put(ws, r, 12, {"v": x.get("完成率"), "style": "tdC"})
    put(ws, r, 13, {"v": x.get("报送人"), "style": "td"})
    put(ws, r, 14, {"v": x.get("报送时间"), "style": "tdC"})
    put(ws, r, 15, {"v": x.get("原文"), "style": "tdW"})

set_columns(ws, {"A": 28, "B": 11, "C": 10, "D": 20, "E": 26, "F": 18,
                 "G": 9, "H": 9, "I": 10, "J": 11, "K": 7, "L": 10,
                 "M": 14, "N": 16, "O": 46})
ws.freeze_panes = "B2"
if DR >= 2:
    ws.auto_filter.ref = "A1:O%d" % DR
    for cat, color, fcolor in (("今日完成", "C6EFCE", "006100"),
                               ("明日计划", "FFEB9C", "9C6500"),
                               ("现场播报", "DDEBF7", "1F4E79")):
        ws.conditional_formatting.add(
            "C2:C%d" % DR,
            CellIsRule(operator="equal", formula=['"%s"' % cat],
                       fill=_fill(color), font=_font(False, 11, fcolor)))

# ══════════════════════════════════════════════════════════════
# Sheet 3: 项目日汇总
# ══════════════════════════════════════════════════════════════
ws = wb.create_sheet("项目日汇总")
daily_head = ["项目", "日期", "今日完成项数", "明日计划项数", "现场播报条数",
              "今日完成摘要", "明日计划摘要", "人员", "机械", "材料",
              "存在问题", "报送人"]
for i, h in enumerate(daily_head, 1):
    put(ws, 1, i, {"v": h, "style": "th"})

for r, x in enumerate(daily, 2):
    put(ws, r, 1, {"v": x.get("项目"), "style": "td"})
    put(ws, r, 2, {"v": x.get("日期"), "style": "tdC"})
    put(ws, r, 3, {"v": x.get("今日完成项数"), "style": "tdN"})
    put(ws, r, 4, {"v": x.get("明日计划项数"), "style": "tdN"})
    put(ws, r, 5, {"v": x.get("现场播报条数"), "style": "tdN"})
    put(ws, r, 6, {"v": x.get("今日完成摘要"), "style": "tdW"})
    put(ws, r, 7, {"v": x.get("明日计划摘要"), "style": "tdW"})
    put(ws, r, 8, {"v": x.get("人员"), "style": "tdW"})
    put(ws, r, 9, {"v": x.get("机械"), "style": "tdW"})
    put(ws, r, 10, {"v": x.get("材料"), "style": "tdW"})
    put(ws, r, 11, {"v": x.get("存在问题"), "style": "tdW"})
    put(ws, r, 12, {"v": x.get("报送人"), "style": "td"})

set_columns(ws, {"A": 28, "B": 11, "C": 12, "D": 12, "E": 12, "F": 46,
                 "G": 46, "H": 26, "I": 30, "J": 30, "K": 26, "L": 16})
ws.freeze_panes = "C2"
if daily:
    ws.auto_filter.ref = "A1:L%d" % (len(daily) + 1)

# ══════════════════════════════════════════════════════════════
# Sheet 4: 资源投入
# ══════════════════════════════════════════════════════════════
ws = wb.create_sheet("资源投入")
for i, h in enumerate(["项目", "日期", "类别", "内容", "报送人"], 1):
    put(ws, 1, i, {"v": h, "style": "th"})
for r, x in enumerate(res, 2):
    put(ws, r, 1, {"v": x.get("项目"), "style": "td"})
    put(ws, r, 2, {"v": x.get("日期"), "style": "tdC"})
    put(ws, r, 3, {"v": x.get("类别"), "style": "tdC"})
    put(ws, r, 4, {"v": x.get("内容"), "style": "tdW"})
    put(ws, r, 5, {"v": x.get("报送人"), "style": "td"})
set_columns(ws, {"A": 28, "B": 11, "C": 11, "D": 52, "E": 16})
ws.freeze_panes = "B2"
if res:
    ws.auto_filter.ref = "A1:E%d" % (len(res) + 1)

# ══════════════════════════════════════════════════════════════
# Sheet 5: 照片索引
# ══════════════════════════════════════════════════════════════
ws = wb.create_sheet("照片索引")
for i, h in enumerate(["照片编号", "日期", "时间", "报送人", "微信 local_id",
                       "timestamp", "备注"], 1):
    put(ws, 1, i, {"v": h, "style": "th"})
for r, x in enumerate(photos, 2):
    put(ws, r, 1, {"v": x.get("照片编号"), "style": "tdC"})
    put(ws, r, 2, {"v": x.get("日期"), "style": "tdC"})
    put(ws, r, 3, {"v": x.get("时间"), "style": "tdC"})
    put(ws, r, 4, {"v": x.get("报送人"), "style": "td"})
    put(ws, r, 5, {"v": x.get("微信local_id"), "style": "tdC"})
    put(ws, r, 6, {"v": x.get("timestamp"), "style": "tdC"})
    put(ws, r, 7, {"v": "在微信中按 local_id 定位原图", "style": "td"})
set_columns(ws, {"A": 18, "B": 11, "C": 9, "D": 18, "E": 14, "F": 13, "G": 30})
ws.freeze_panes = "B2"
if photos:
    ws.auto_filter.ref = "A1:G%d" % PR

# ══════════════════════════════════════════════════════════════
# Sheet 6: 文件附件
# ══════════════════════════════════════════════════════════════
# 列顺序按「先定位、再判断可信度、最后看内容」组织：
# 复核时先看「匹配级别」与「解析状态」两列决定能不能引用，再看关键行。
ws = wb.create_sheet("文件附件")
att_head = ["序号", "日期", "时间", "报送人", "文件名", "扩展名", "大小MB",
            "匹配级别", "解析状态", "解析引擎", "解析备注",
            "内容摘要", "关键行", "本地路径", "服务端剩余天数"]
for i, h in enumerate(att_head, 1):
    put(ws, 1, i, {"v": h, "style": "th"})

for r, x in enumerate(attachments, 2):
    keylines = x.get("关键行") or []
    put(ws, r, 1, {"v": r - 1, "style": "tdC"})
    put(ws, r, 2, {"v": x.get("日期"), "style": "tdC"})
    put(ws, r, 3, {"v": x.get("时间"), "style": "tdC"})
    put(ws, r, 4, {"v": x.get("报送人"), "style": "td"})
    put(ws, r, 5, {"v": x.get("文件名"), "style": "tdW"})
    put(ws, r, 6, {"v": x.get("扩展名"), "style": "tdC"})
    put(ws, r, 7, {"v": x.get("本地大小MB"), "style": "tdN"})
    put(ws, r, 8, {"v": x.get("匹配级别"), "style": "tdC"})
    put(ws, r, 9, {"v": x.get("解析状态"), "style": "tdC"})
    put(ws, r, 10, {"v": x.get("解析引擎"), "style": "tdC"})
    put(ws, r, 11, {"v": x.get("解析备注"), "style": "tdW"})
    put(ws, r, 12, {"v": x.get("内容摘要"), "style": "tdW"})
    put(ws, r, 13, {"v": "\n".join(keylines) if keylines else "",
                    "style": "tdW"})
    put(ws, r, 14, {"v": x.get("本地路径"), "style": "tdW"})
    # 未落盘文件的「还剩几天能下载」——数据库 media_expire_at 算出。
    # 已落盘文件该列为空：它们已经在本地，过期与否不影响使用。
    put(ws, r, 15, {"v": x.get("剩余天数"), "style": "tdN"})

set_columns(ws, {"A": 6, "B": 11, "C": 9, "D": 18, "E": 40, "F": 9, "G": 9,
                 "H": 13, "I": 11, "J": 12, "K": 30, "L": 60, "M": 60, "N": 50,
                 "O": 15})
ws.freeze_panes = "E2"
if attachments:
    ws.auto_filter.ref = "A1:O%d" % AR
    # 匹配级别着色：精确绿 / 模糊黄 / 未落盘红
    for lvl, color, fcolor in (("L1-精确", "C6EFCE", "006100"),
                               ("L2-包含", "FFEB9C", "9C6500"),
                               ("L3-时间窗口", "FCE4D6", "833C0C"),
                               ("未落盘", "FFC7CE", "9C0006")):
        ws.conditional_formatting.add(
            "H2:H%d" % AR,
            CellIsRule(operator="equal", formula=['"%s"' % lvl],
                       fill=_fill(color), font=_font(False, 11, fcolor)))
    # 剩余天数告警：<3 天红底（服务端即将删除，务必尽快在微信中打开）
    ws.conditional_formatting.add(
        "O2:O%d" % AR,
        CellIsRule(operator="lessThan", formula=["3"],
                   fill=_fill("FFC7CE"), font=_font(True, 11, "9C0006")))
    ws.conditional_formatting.add(
        "O2:O%d" % AR,
        CellIsRule(operator="lessThan", formula=["0"],
                   fill=_fill("D9D9D9"), font=_font(False, 11, "808080")))


# ══════════════════════════════════════════════════════════════
# 公式缓存值补齐
# ══════════════════════════════════════════════════════════════
def find_recalc():
    """定位 sheetagent 的 recalc.py（editor_sdk 公式引擎）；找不到返回 None。"""
    import glob
    pat = os.path.join(_wxio.HOME, ".workbuddy", "plugins", "cache",
                       "workbuddy-builtin", "workbuddy-sheetagent", "*",
                       "skills", "workbuddy-sheet-generation", "scripts",
                       "recalc.py")
    hits = sorted(glob.glob(pat))
    return hits[-1] if hits else None


def sheet_xml_map(path):
    """返回 {工作表名: zip 内 xml 路径}。"""
    out = {}
    with zipfile.ZipFile(path) as z:
        wb_xml = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        rid2target = {}
        for rel in rels:
            rid2target[rel.get("Id")] = rel.get("Target")
        ns_r = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"
        for sh in wb_xml.iter("{%s}sheet" % SML_NS):
            name = sh.get("name")
            rid = sh.get(ns_r)
            target = rid2target.get(rid, "")
            if target.startswith("/"):
                target = target.lstrip("/")
            elif not target.startswith("xl/"):
                target = "xl/" + target
            out[name] = target
    return out


def inject_cache(path, cache):
    """把内置计算结果作为 <v> 注回公式格，只补缓存值，公式文本与样式不动。

    返回注入成功的单元格数。
    """
    if not cache:
        return 0
    try:
        name2xml = sheet_xml_map(path)
    except Exception as e:  # noqa: BLE001
        print("[!] 读取工作簿结构失败，跳过缓存值注入：%s" % e)
        return 0

    # 按 xml 分组
    by_xml = {}
    for (sheet, coord), val in cache.items():
        xmlpath = name2xml.get(sheet)
        if not xmlpath:
            continue
        by_xml.setdefault(xmlpath, {})[coord] = val

    tmp = path + ".tmp"
    injected = 0
    try:
        with zipfile.ZipFile(path) as zin, \
             zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                coords = by_xml.get(item.filename)
                if coords:
                    root = ET.fromstring(data)
                    changed = False
                    for c in root.iter("{%s}c" % SML_NS):
                        ref = c.get("r")
                        if ref not in coords:
                            continue
                        f_el = c.find("{%s}f" % SML_NS)
                        if f_el is None:
                            continue
                        v_el = c.find("{%s}v" % SML_NS)
                        if v_el is None:
                            v_el = ET.SubElement(c, "{%s}v" % SML_NS)
                        v_el.text = repr(float(coords[ref])) \
                            if isinstance(coords[ref], float) else str(coords[ref])
                        # 数值型缓存值不应带 t="str"
                        if c.get("t") == "str":
                            del c.attrib["t"]
                        changed = True
                        injected += 1
                    if changed:
                        data = ET.tostring(root, encoding="UTF-8",
                                           xml_declaration=True)
                zout.writestr(item, data)
        shutil.move(tmp, path)
    except Exception as e:  # noqa: BLE001
        print("[!] 注入缓存值失败：%s" % e)
        try:
            if os.path.exists(tmp):
                os.remove(tmp)
        except OSError:
            pass
        return 0
    return injected


def recalc_with_engine(path, timeout=180):
    """用 recalc.py（editor_sdk 引擎）重算。返回 (是否成功, 结果 dict 或错误)。"""
    script = find_recalc()
    if not script:
        return False, "未找到 recalc.py"
    rc, out, err = _wxio.run([sys.executable, script, path, str(timeout)],
                             timeout=timeout + 60)
    text = (out or "").strip()
    try:
        result = json.loads(text)
    except Exception:  # noqa: BLE001
        return False, (err or text or "recalc.py 无有效输出").strip()[:300]
    if "error" in result:
        return False, str(result.get("error"))[:300]
    return True, result


def verify_cache(path):
    """回读校验：统计公式格中缓存值缺失的数量。"""
    try:
        from openpyxl import load_workbook
        wbf = load_workbook(path, data_only=False)
        wbv = load_workbook(path, data_only=True)
    except Exception as e:  # noqa: BLE001
        return None, "回读失败：%s" % e
    total = missing = errors = 0
    for name in wbf.sheetnames:
        sf, sv = wbf[name], wbv[name]
        for row in sf.iter_rows():
            for cell in row:
                if isinstance(cell.value, str) and cell.value.startswith("="):
                    total += 1
                    got = sv[cell.coordinate].value
                    if got is None:
                        missing += 1
                    elif isinstance(got, str) and got.startswith("#"):
                        errors += 1
    return {"formulas": total, "missing_cache": missing, "error_cells": errors}, None


# ══════════════════════════════════════════════════════════════
# 主流程
# ══════════════════════════════════════════════════════════════
def main():
    if len(sys.argv) < 2:
        print("用法：MAT_DIR=... python3 build_xlsx.py <输出.xlsx>", file=sys.stderr)
        return 1
    out = os.path.abspath(sys.argv[1])
    outdir = os.path.dirname(out)
    if outdir:
        os.makedirs(outdir, exist_ok=True)

    wb.save(out)
    print("[✓] 工作簿已写入 %s（%.0f KB）" % (out, os.path.getsize(out) / 1024.0))

    engine = "builtin"
    if os.environ.get("LEDGER_ENGINE", "").lower() != "none":
        ok, result = recalc_with_engine(out)
        if ok:
            engine = "editor_sdk"
            print("[✓] 公式已由 editor_sdk 引擎重算：%s 个公式，%s 个错误"
                  % (result.get("total_formulas"), result.get("total_errors")))
            if result.get("total_errors"):
                print("[!] 引擎报出公式错误：")
                for ec in (result.get("error_cells") or [])[:10]:
                    print("    %s  %s" % (ec.get("cell"), ec.get("formula")))
        else:
            print("[i] editor_sdk 不可用（%s），改用内置计算补齐缓存值" % result)

    if engine == "builtin":
        n = inject_cache(out, CACHE)
        print("[✓] 已注入 %d 个公式缓存值（内置计算）" % n)

    stat, err = verify_cache(out)
    if err:
        print("[!] %s" % err)
    else:
        print("[✓] 回读校验：公式 %d 个 / 缓存值缺失 %d / 错误值 %d"
              % (stat["formulas"], stat["missing_cache"], stat["error_cells"]))
        if stat["missing_cache"]:
            print("    提示：Excel / WPS 打开时会自动重算，仅附件预览器会显示空白。")

    return 0


if __name__ == "__main__":
    try:
        sys.exit(main())
    except KeyboardInterrupt:
        print("\n[!] 已中断")
        sys.exit(130)
