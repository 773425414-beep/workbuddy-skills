// 施工台账 Excel 构建 spec（跨平台：macOS / Windows / Linux）
// 全部可变项走环境变量，无硬编码路径：
//   MAT_DIR     素材目录（build_materials.py 的输出目录）—— 必填
//   PERIOD      统计期间文本，如 "2026-12-17 ~ 2026-12-24"
//   GEN_DATE    生成日期，如 "2026-12-24"
//   LEDGER_TITLE 台账标题，默认「施工台账总表」
//   SOURCE_DESC  数据来源描述，默认「微信群」
import { readFileSync } from "node:fs";

const MAT = process.env.MAT_DIR;
if (!MAT) {
  console.error("spec: 缺少环境变量 MAT_DIR（素材目录）");
  process.exit(1);
}
const PERIOD = process.env.PERIOD || "";
const GEN_DATE = process.env.GEN_DATE || "";
const LEDGER_TITLE = process.env.LEDGER_TITLE || "施工台账总表";
const SOURCE_DESC = process.env.SOURCE_DESC || "微信群";
const rd = (f) => JSON.parse(readFileSync(`${MAT}/${f}`, "utf8"));

const detail = rd("工序明细.json");      // 518
const daily = rd("项目日汇总.json");      // 68
const res = rd("资源投入.json");          // 31
const photos = rd("照片索引.json");       // 398
const projlist = rd("项目清单.json");     // 10

// ── 样式 ──
const styles = {
  th: { bold: true, fill: "#4472C4", color: "#FFFFFF", align: "center", valign: "center", wrap: true, border: "thin" },
  thS: { bold: true, fill: "#2F5597", color: "#FFFFFF", align: "center", valign: "center", wrap: true, border: "thin" },
  title: { bold: true, size: 14, color: "#1F3864", align: "center", valign: "center" },
  sub: { size: 9, color: "#595959", align: "left", valign: "center" },
  td: { align: "left", valign: "center", border: "thin" },
  tdC: { align: "center", valign: "center", border: "thin" },
  tdW: { align: "left", valign: "top", border: "thin", wrap: true },
  tdN: { align: "right", valign: "center", border: "thin", format: "#,##0.##" },
  tdSum: { align: "right", valign: "center", border: "thin", bold: true, fill: "#D9E2F3", format: "#,##0" },
  sumL: { align: "left", valign: "center", border: "thin", bold: true, fill: "#D9E2F3" },
  sumC: { align: "center", valign: "center", border: "thin", bold: true, fill: "#D9E2F3", format: "#,##0" },
  kpi: { bold: true, size: 11, color: "#1F3864", align: "center", valign: "center", fill: "#D9E2F3", border: "thin" },
  kpiV: { bold: true, size: 14, color: "#C00000", align: "center", valign: "center", fill: "#F2F2F2", border: "thin", format: "#,##0" },
  note: { size: 9, color: "#7F7F7F", align: "left", valign: "top", wrap: true },
};

const num = (s) => (s === "" || s == null ? null : Number(s));

// ══════════════════════════════════════════════════════════
// Sheet 1: 总表汇总（统计型，跨表公式引用工序明细）
// ══════════════════════════════════════════════════════════
// 锚点：第1行标题 / 第2行说明 / 第4行KPI标签 / 第5行KPI值 /
//       第7行表头 / 第8~17行项目数据（10个） / 第18行合计
const P = projlist.length;                 // 10
const R0 = 8;                              // 数据起始行
const R1 = R0 + P - 1;                     // 17
const RS = R1 + 1;                         // 18 合计行

const sumRows = [
  [{ v: LEDGER_TITLE, style: "title" }],
  [{ v: `数据来源：${SOURCE_DESC}｜统计期间：${PERIOD}｜生成时间：${GEN_DATE}`, style: "sub" }],
  [],
  [{ v: "项目数", style: "kpi" }, { v: "工序记录", style: "kpi" }, { v: "今日完成", style: "kpi" },
   { v: "明日计划", style: "kpi" }, { v: "现场播报", style: "kpi" }, { v: "施工照片", style: "kpi" }],
  [{ v: P, style: "kpiV" },
   { f: "=COUNTA(工序明细!A2:A" + (detail.length + 1) + ")", style: "kpiV" },
   { f: '=COUNTIF(工序明细!C:C,"今日完成")', style: "kpiV" },
   { f: '=COUNTIF(工序明细!C:C,"明日计划")', style: "kpiV" },
   { f: '=COUNTIF(工序明细!C:C,"现场播报")', style: "kpiV" },
   { f: "=COUNTA(照片索引!A2:A" + (photos.length + 1) + ")", style: "kpiV" }],
  [],
  [{ v: "项目", style: "thS" }, { v: "有数据天数", style: "thS" }, { v: "日期范围", style: "thS" },
   { v: "今日完成项", style: "thS" }, { v: "明日计划项", style: "thS" }, { v: "现场播报条", style: "thS" },
   { v: "工序记录合计", style: "thS" }, { v: "照片数", style: "thS" },
   { v: "涉及报送人", style: "thS" }, { v: "报送人清单", style: "thS" }],
];

// 每个项目的报送人与照片数（照片按报送人无法精确归项目，故只统计工序记录）
projlist.forEach((p, i) => {
  const r = R0 + i;
  const proj = p["项目"];
  const senders = [...new Set(detail.filter((x) => x["项目"] === proj).map((x) => x["报送人"]))];
  sumRows.push([
    { v: proj, style: "td" },
    { v: p["有数据日期数"], style: "tdC" },
    { v: p["日期范围"], style: "tdC" },
    { f: `=COUNTIFS(工序明细!$A:$A,$A${r},工序明细!$C:$C,"今日完成")`, style: "tdN" },
    { f: `=COUNTIFS(工序明细!$A:$A,$A${r},工序明细!$C:$C,"明日计划")`, style: "tdN" },
    { f: `=COUNTIFS(工序明细!$A:$A,$A${r},工序明细!$C:$C,"现场播报")`, style: "tdN" },
    { f: `=SUM(D${r}:F${r})`, style: "tdN" },
    { v: null, style: "tdC" },
    { v: senders.length, style: "tdC" },
    { v: senders.join("、"), style: "tdW" },
  ]);
});

sumRows.push([
  { v: "合计", style: "sumL" },
  { f: `=SUM(B${R0}:B${R1})`, style: "sumC" },
  { v: "—", style: "sumC" },
  { f: `=SUM(D${R0}:D${R1})`, style: "sumC" },
  { f: `=SUM(E${R0}:E${R1})`, style: "sumC" },
  { f: `=SUM(F${R0}:F${R1})`, style: "sumC" },
  { f: `=SUM(G${R0}:G${R1})`, style: "sumC" },
  { v: null, style: "sumC" },
  { v: null, style: "sumC" },
  { v: null, style: "sumL" },
]);

sumRows.push([]);
sumRows.push([{ v: "说明", style: "thS" }, { v: "内容", style: "thS" }]);
[
  ["统计口径", "「今日完成」「明日计划」来自结构化日报段落；「现场播报」来自群内单条即时消息。三类均计入工序记录合计。"],
  ["数量字段", "计划量/实际量/累计量/设计量单位不统一（m / m³ / t / 条 / 个 / 根），故总表只统计项数，不做跨单位求和。"],
  ["照片归集", "微信图片消息无法可靠关联到具体工序，照片数按全群统计，详见「照片索引」表。"],
  ["数据缺口", "部分项目仅个别日期有独立日报；人员/机械/材料仅少数项目按固定格式报送。"],
  ["复核方式", "「工序明细」表保留「原文」列（微信原始文本），可逐条回溯核对。"],
].forEach(([k, v]) => sumRows.push([{ v: k, style: "td" }, { v: v, style: "tdW" }]));

// ══════════════════════════════════════════════════════════
// Sheet 2: 工序明细（记录型主表）
// ══════════════════════════════════════════════════════════
const detailHead = ["项目", "日期", "类别", "工序", "施工内容", "桩号",
  "计划量", "实际量", "累计量", "设计量", "单位", "完成率",
  "报送人", "报送时间", "原文"];
const detailRows = [
  detailHead.map((h) => ({ v: h, style: "th" })),
  ...detail.map((x) => [
    { v: x["项目"], style: "td" },
    { v: x["日期"], style: "tdC" },
    { v: x["类别"], style: "tdC" },
    { v: x["工序"], style: "td" },
    { v: x["施工内容"], style: "td" },
    { v: x["桩号"], style: "tdC" },
    { v: num(x["计划量"]), style: "tdN" },
    { v: num(x["实际量"]), style: "tdN" },
    { v: num(x["累计量"]), style: "tdN" },
    { v: num(x["设计量"]), style: "tdN" },
    { v: x["单位"], style: "tdC" },
    { v: x["完成率"], style: "tdC" },
    { v: x["报送人"], style: "td" },
    { v: x["报送时间"], style: "tdC" },
    { v: x["原文"], style: "tdW" },
  ]),
];

// ══════════════════════════════════════════════════════════
// Sheet 3: 资源投入
// ══════════════════════════════════════════════════════════
const resRows = [
  ["项目", "日期", "类别", "内容", "报送人"].map((h) => ({ v: h, style: "th" })),
  ...res.map((x) => [
    { v: x["项目"], style: "td" },
    { v: x["日期"], style: "tdC" },
    { v: x["类别"], style: "tdC" },
    { v: x["内容"], style: "tdW" },
    { v: x["报送人"], style: "td" },
  ]),
];

// ══════════════════════════════════════════════════════════
// Sheet 4: 项目日汇总（项目 × 日期）
// ══════════════════════════════════════════════════════════
const dailyHead = ["项目", "日期", "今日完成项数", "明日计划项数", "现场播报条数",
  "今日完成摘要", "明日计划摘要", "人员", "机械", "材料", "存在问题", "报送人"];
const dailyRows = [
  dailyHead.map((h) => ({ v: h, style: "th" })),
  ...daily.map((x) => [
    { v: x["项目"], style: "td" },
    { v: x["日期"], style: "tdC" },
    { v: x["今日完成项数"], style: "tdN" },
    { v: x["明日计划项数"], style: "tdN" },
    { v: x["现场播报条数"], style: "tdN" },
    { v: x["今日完成摘要"], style: "tdW" },
    { v: x["明日计划摘要"], style: "tdW" },
    { v: x["人员"], style: "tdW" },
    { v: x["机械"], style: "tdW" },
    { v: x["材料"], style: "tdW" },
    { v: x["存在问题"], style: "tdW" },
    { v: x["报送人"], style: "td" },
  ]),
];

// ══════════════════════════════════════════════════════════
// Sheet 5: 照片索引
// ══════════════════════════════════════════════════════════
const photoRows = [
  ["照片编号", "日期", "时间", "报送人", "微信 local_id", "timestamp", "备注"].map((h) => ({ v: h, style: "th" })),
  ...photos.map((x) => [
    { v: x["照片编号"], style: "tdC" },
    { v: x["日期"], style: "tdC" },
    { v: x["时间"], style: "tdC" },
    { v: x["报送人"], style: "td" },
    { v: x["微信local_id"], style: "tdC" },
    { v: x["timestamp"], style: "tdC" },
    { v: "在微信中按 local_id 定位原图", style: "td" },
  ]),
];

const DR = detail.length + 1;   // 明细数据末行
const PR = photos.length + 1;

export default {
  sheets: [
    {
      name: "总表汇总",
      rows: sumRows,
      styles,
      merges: ["A1:J1", "A2:J2"],
      freeze: { rows: 7, cols: 1 },
      columns: { A: 30, B: 11, C: 22, D: 11, E: 11, F: 11, G: 12, H: 9, I: 11, J: 40 },
      rowHeights: { 1: 34, 2: 20, 4: 22, 5: 30, 7: 30 },
      styleRanges: [{ range: `A${RS}:J${RS}`, style: "sumL" }],
      conditionalFormats: [
        { range: `G${R0}:G${R1}`, op: ">=", value: 60, style: { fill: "#C6EFCE", color: "#006100" } },
      ],
    },
    {
      name: "工序明细",
      rows: detailRows,
      styles,
      freeze: { rows: 1, cols: 1 },
      filter: `A1:O${DR}`,
      columns: { A: 28, B: 11, C: 10, D: 20, E: 26, F: 18, G: 9, H: 9, I: 10, J: 11, K: 7, L: 10, M: 14, N: 16, O: 46 },
      conditionalFormats: [
        { range: `C2:C${DR}`, op: "==", value: "今日完成", style: { fill: "#C6EFCE", color: "#006100" } },
        { range: `C2:C${DR}`, op: "==", value: "明日计划", style: { fill: "#FFEB9C", color: "#9C6500" } },
        { range: `C2:C${DR}`, op: "==", value: "现场播报", style: { fill: "#DDEBF7", color: "#1F4E79" } },
      ],
    },
    {
      name: "项目日汇总",
      rows: dailyRows,
      styles,
      freeze: { rows: 1, cols: 2 },
      filter: `A1:L${daily.length + 1}`,
      columns: { A: 28, B: 11, C: 12, D: 12, E: 12, F: 46, G: 46, H: 26, I: 30, J: 30, K: 26, L: 16 },
    },
    {
      name: "资源投入",
      rows: resRows,
      styles,
      freeze: { rows: 1, cols: 1 },
      filter: `A1:E${res.length + 1}`,
      columns: { A: 28, B: 11, C: 11, D: 52, E: 16 },
    },
    {
      name: "照片索引",
      rows: photoRows,
      styles,
      freeze: { rows: 1, cols: 1 },
      filter: `A1:G${PR}`,
      columns: { A: 18, B: 11, C: 9, D: 18, E: 14, F: 13, G: 30 },
    },
  ],
};
