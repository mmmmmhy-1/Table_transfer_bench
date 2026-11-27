import { readFile, writeFile } from "node:fs/promises";
import { resolve, join } from "node:path";
import { pathToFileURL, fileURLToPath } from "node:url";
import { createRequire } from "node:module";

const modulesDirectory = process.env.TTB_ARTIFACT_MODULES;
const { Workbook, SpreadsheetFile } = modulesDirectory
  ? await import(pathToFileURL(createRequire(join(modulesDirectory, "resolver.cjs")).resolve("@oai/artifact-tool")))
  : await import("@oai/artifact-tool");

const root = new URL("../", import.meta.url);
const readJson = async (path) => JSON.parse(await readFile(new URL(path, root), "utf8"));
const { cases } = await readJson("data/catalog.json");
const definitions = {
  OP1: "维度重排", OP2: "派生属性", OP3: "生成记录", OP4: "复合字段拆解",
  OP5: "字段规范化", OP6: "整合与拆分", OP7: "语义结构转换",
};
const areas = {
  business: "商业", education: "教育", energy: "能源", environment: "环境",
  finance: "金融与财政", industry: "产业", labor: "劳动", science: "科研", transport: "交通",
};
const metadata = await Promise.all(cases.map(({ path }) => readJson(path + "/metadata.json")));
const familyMap = new Map();
const caseRows = [];
const operationRows = [];
for (const [i, m] of metadata.entries()) {
  const entry = cases[i];
  const familyId = m.source_family_id;
  if (!familyMap.has(familyId)) familyMap.set(familyId, { sources: [], count: 0 });
  const family = familyMap.get(familyId);
  family.sources.push(m.source);
  family.count++;
  const splits = { example: "示例", train: "训练", dev: "开发", test: "测试" };
  const roles = { public_demo: "演示", review: "待审阅" };
  caseRows.push([
    entry.case_id, areas[entry.domain] ?? entry.domain, entry.case_number,
    m.operations.map((id) => id + " " + (definitions[id] ?? "")).join("\n"),
    m.structure_tags.join(" · "), m.difficulty ?? "未标注",
    (splits[entry.split] ?? entry.split) + " / " + (roles[entry.release_role] ?? entry.release_role),
    familyId, entry.path,
  ]);
  for (const node of m.operation_nodes ?? []) {
    const upstream = (m.dependency_edges ?? []).filter(([, to]) => to === node.id).map(([from]) => from);
    operationRows.push([
      entry.case_slug, node.operation, definitions[node.operation] ?? "", node.subtype ?? "未标注",
      node.id, [node.target ?? node.targets ?? node.semantic_contract?.semantic_effect ?? ""].flat().join("\n"),
      upstream.join("\n"),
    ]);
  }
}
const unique = (values) => [...new Set(values.filter(Boolean))].join("\n");
const sourceRows = [...familyMap].map(([id, { sources, count }]) => [
  id, count, unique(sources.map((s) => s.source_dataset)),
  unique(sources.map((s) => [s.source_instance, s.source_title].filter(Boolean).join("\n"))),
  unique(sources.map((s) => s.source_filename)),
  unique(sources.flatMap((s) => [s.source_url, s.upstream_snapshot_url, s.dataset_url])
    .map((url) => (url ?? "").trim()).filter((url) => /^https?:\/\//.test(url))),
  unique(sources.map((s) => s.license?.includes("not_verified") || s.license?.includes("not_independently_verified")
    ? "再分发许可待核验" : (s.license ?? "未标注"))),
  unique(sources.map((s) => s.verification_note ?? s.license_note)),
]);

const workbook = Workbook.create();
function addRegister(name, tableName, headers, widths, rows, subtitle, numeric = []) {
  const sheet = workbook.worksheets.add(name);
  sheet.showGridLines = false;
  const end = rows.length + 4;
  const columns = widths.map((_, i) => String.fromCharCode(65 + i));
  const last = columns.at(-1);
  const range = sheet.getRange(`A4:${last}${end}`);
  range.values = [headers, ...rows];
  const table = sheet.tables.add(range, true, tableName);
  table.style = "TableStyleMedium2";
  table.showFilterButton = true;
  range.format.font = { name: "Microsoft YaHei", size: 10, color: "#172941" };
  range.format.wrapText = true;
  range.format.verticalAlignment = "center";
  const header = sheet.getRange(`A4:${last}4`);
  header.format.fill = "#173456";
  header.format.font = { name: "Microsoft YaHei", size: 10, bold: true, color: "#FFFFFF" };
  header.format.rowHeight = 24;
  widths.forEach((width, i) => { sheet.getRange(`${columns[i]}1:${columns[i]}${end}`).format.columnWidth = width; });
  rows.forEach((row, i) => {
    const lines = row.map((v, j) => String(v).split("\n").reduce((sum, line) => {
      const len = Array.from(line).reduce((total, char) => total + (char.codePointAt(0) > 255 ? 2 : 1), 0);
      return sum + Math.max(1, Math.ceil(len / Math.max(8, widths[j] - 4)));
    }, 0));
    sheet.getRange(`A${i + 5}:${last}${i + 5}`).format.rowHeight = Math.max(25, 15 * Math.max(...lines) + 9);
  });
  for (const column of numeric) sheet.getRange(`${column}5:${column}${end}`).setNumberFormat("0");
  sheet.getRange("A2").values = [[name]];
  sheet.getRange("A2").format.font = { name: "Microsoft YaHei", size: 15, bold: true, color: "#173456" };
  sheet.getRange("A2").format.rowHeight = 26;
  sheet.getRange("A3").values = [[subtitle]];
  sheet.getRange("A3").format.font = { name: "Microsoft YaHei", size: 10, color: "#4F6581" };
  sheet.getRange("A3").format.rowHeight = 21;
  sheet.freezePanes.freezeRows(4);
}
addRegister("案例索引", "BenchCases",
  ["Case ID", "领域", "编号", "原子操作", "结构标签", "难度", "划分 / 状态", "来源家族 ID", "项目目录"],
  [48, 9, 8, 21, 16, 12, 16, 43, 51], caseRows,
  `${caseRows.length} 条任务 · ${sourceRows.length} 个来源家族 · 按来源家族 ID 在「数据来源」查阅出处`, ["C"]);
addRegister("数据来源", "BenchSources",
  ["来源家族 ID", "任务数", "发布方 / 数据集", "原始报告 / 表号", "原始文件名", "来源链接", "许可（据元数据）", "来源核验备注"],
  [42, 9, 32, 43, 39, 56, 25, 45], sourceRows,
  "每个来源家族一行。同一来源的不同任务共用一个家族 ID。", ["B"]);
addRegister("操作节点", "BenchOperationNodes",
  ["案例目录名", "操作", "名称", "子型", "节点 ID", "业务目标", "依赖的上游节点"],
  [47, 9, 16, 9, 34, 65, 37], operationRows,
  "每个标注节点一行。依赖列仅列元数据中记录的直接上游。");

workbook.recalculate();
const previewDirectory = process.env.TTB_ARTIFACT_PREVIEW_DIR;
if (previewDirectory) {
  for (const [name, range] of [
    ["案例索引", `A2:I${caseRows.length + 4}`],
    ["数据来源", `A2:H${sourceRows.length + 4}`],
    ["操作节点", `A${Math.max(5, operationRows.length - 3)}:G${operationRows.length + 4}`],
  ]) {
    const preview = await workbook.render({ sheetName: name, range, scale: 1, format: "png" });
    await writeFile(resolve(previewDirectory, name + ".png"), new Uint8Array(await preview.arrayBuffer()));
  }
}
const artifact = await SpreadsheetFile.exportXlsx(workbook);
await writeFile(fileURLToPath(new URL("data/bench_sources.xlsx", root)), artifact.data);
console.log(`Source register: ${caseRows.length} cases, ${sourceRows.length} families, ${operationRows.length} operation nodes`);
