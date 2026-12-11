import { workbookRows, MAX_BYTES, InputError, fail } from "./xlsx.js";
import defaultPack from "../rules/yucai-demo.json";

export { defaultPack, MAX_BYTES, InputError };
export const MAX_FILES = 50;
export const ruleLabels = Object.freeze({
  required: "必填项",
  unique: "重复项",
  range: "数值范围",
  formula: "公式被覆盖",
});
export const statusLabels = Object.freeze({ clear: "通过", review: "需修改", blocked: "未完成校验" });

function word(value) {
  return typeof value === "string" && value.trim() === value && value.length > 0 && value.length <= 100;
}
function keys(object, allowed) {
  return (
    object &&
    typeof object === "object" &&
    !Array.isArray(object) &&
    Object.keys(object).every((key) => allowed.includes(key))
  );
}
export function validatePack(pack) {
  if (
    !keys(pack, ["version", "name", "sheet", "headerRow", "recordFields", "rules"]) ||
    pack.version !== 1 ||
    !word(pack.name) ||
    !word(pack.sheet) ||
    !Number.isInteger(pack.headerRow) ||
    pack.headerRow < 1 ||
    pack.headerRow > 10000
  ) {
    fail("规则包的版本、名称、工作表名或表头行号无效。");
  }
  if (
    !Array.isArray(pack.recordFields) ||
    !pack.recordFields.length ||
    pack.recordFields.length > 64 ||
    !pack.recordFields.every(word) ||
    new Set(pack.recordFields).size !== pack.recordFields.length
  ) {
    fail("recordFields 须列出用于识别数据行的输入列名，且不能重复。");
  }
  if (!Array.isArray(pack.rules) || !pack.rules.length || pack.rules.length > 100)
    fail("规则包须包含 1 至 100 条规则。");
  const seen = new Set();
  for (const r of pack.rules) {
    const allowed = { required: ["whenPresent"], unique: [], range: ["min", "max"], formula: [] };
    if (
      !r ||
      !Object.hasOwn(allowed, r.type) ||
      !word(r.field) ||
      !keys(r, ["type", "field", ...allowed[r.type]])
    ) {
      fail("规则条目含有无效类型、列名或未识别的选项。");
    }
    if (r.whenPresent !== undefined && !word(r.whenPresent)) fail("条件必填规则须指定有效的触发列名。");
    if (r.type === "range" && (!Number.isFinite(r.min) || !Number.isFinite(r.max) || r.min > r.max)) {
      fail("数值规则须指定有效的最小值和最大值。");
    }
    const signature = JSON.stringify([r.type, r.field, r.whenPresent ?? ""]);
    if (seen.has(signature)) fail("同一字段的同类规则重复，请合并。");
    seen.add(signature);
  }
  return pack;
}
function colName(n) {
  let letters = "";
  while (n > 0) {
    n--;
    letters = String.fromCharCode(65 + (n % 26)) + letters;
    n = Math.floor(n / 26);
  }
  return letters;
}
const empty = Object.freeze({ value: "", kind: "empty", formula: false });
function present(cell) {
  return cell.formula || String(cell.value).trim() !== "";
}
function shown(cell) {
  if (cell.formula) return "公式";
  if (cell.kind === "date") return "日期或时间";
  const s = String(cell.value).trim();
  return s.length > 60 ? s.slice(0, 60) + "…" : s;
}
function headerMap(rows, pack) {
  const needed = new Set(pack.recordFields);
  for (const rule of pack.rules) {
    needed.add(rule.field);
    if (rule.whenPresent) needed.add(rule.whenPresent);
  }
  const cols = new Map();
  for (const [col, cell] of rows.get(pack.headerRow) || []) {
    const name = String(cell.value).trim();
    if (!needed.has(name) || cell.formula) continue;
    if (cols.has(name)) fail("第 " + pack.headerRow + " 行的表头「" + name + "」重复，无法定位。");
    cols.set(name, col);
  }
  const missing = [...needed].filter((field) => !cols.has(field));
  if (missing.length) fail("第 " + pack.headerRow + " 行缺少表头：" + missing.join("、") + "。");
  return cols;
}
function checkRows(rows, pack) {
  const cols = headerMap(rows, pack);
  const issues = [],
    uniqueGroups = new Map();
  let records = 0;
  function report(rule, rn, reason) {
    if (issues.length >= 12000) fail("单份表的问题超过 12000 处，请拆分后重查。");
    issues.push({
      sheet: pack.sheet,
      row: rn,
      cell: colName(cols.get(rule.field)) + rn,
      type: rule.type,
      field: rule.field,
      reason,
    });
  }
  for (const [rn, row] of rows) {
    if (rn <= pack.headerRow) continue;
    const get = (field) => row.get(cols.get(field)) || empty;
    if (!pack.recordFields.some((field) => present(get(field)))) continue;
    records++;
    for (const rule of pack.rules) {
      const cell = get(rule.field);
      const inputIssue = cell.formula || cell.kind === "error";
      switch (rule.type) {
        case "required":
          if (rule.whenPresent && !present(get(rule.whenPresent))) break;
          if (!present(cell)) {
            const msg = rule.whenPresent ? "已填写" + rule.whenPresent + "，请补填" : "请补填";
            report(rule, rn, msg + rule.field + "。");
          } else if (inputIssue) report(rule, rn, "该必填栏含公式或错误值，请核对并填入有效内容。");
          break;
        case "range":
          if (!present(cell)) break;
          if (cell.kind !== "number" || cell.formula) {
            report(
              rule,
              rn,
              "请填入 Excel 数值，范围为 " +
                rule.min +
                " 至 " +
                rule.max +
                "。当前内容为" +
                (cell.formula ? "公式" : cell.kind === "text" ? "文本" : "其他类型") +
                "。"
            );
          } else if (cell.value < rule.min || cell.value > rule.max) {
            report(
              rule,
              rn,
              "当前为 " + shown(cell) + "，允许范围为 " + rule.min + " 至 " + rule.max + "（含两端）。"
            );
          }
          break;
        case "formula":
          if (!cell.formula)
            report(
              rule,
              rn,
              (present(cell) ? "当前为固定值「" + shown(cell) + "」" : "当前为空") +
                "，请按模板恢复" +
                rule.field +
                "公式。"
            );
          break;
        case "unique": {
          if (!present(cell)) break;
          if (inputIssue) {
            report(rule, rn, "该值无法用于查重，请填入固定的标识值。");
            break;
          }
          if (!uniqueGroups.has(rule)) uniqueGroups.set(rule, new Map());
          const groups = uniqueGroups.get(rule),
            key = String(cell.value).trim();
          if (!groups.has(key)) groups.set(key, []);
          groups.get(key).push(rn);
          break;
        }
      }
    }
  }
  if (!records) fail("表头已匹配，但未找到可校验的数据行。请检查填报内容或规则包的数据行识别列。");
  for (const [rule, groups] of uniqueGroups) {
    for (const group of groups.values()) {
      if (group.length < 2) continue;
      const refs = group
        .slice(0, 4)
        .map((n) => colName(cols.get(rule.field)) + n)
        .join("、");
      const reason =
        "同表中有 " +
        group.length +
        " 处" +
        rule.field +
        "相同，请核对 " +
        refs +
        (group.length > 4 ? " 等位置。" : "。");
      for (const rn of group) report(rule, rn, reason);
    }
  }
  issues.sort((a, b) => a.row - b.row || cols.get(a.field) - cols.get(b.field));
  return { records, issues };
}
export function blocked(file, reason) {
  return { file, status: "blocked", records: 0, issues: [], reason };
}
export function checkWorkbook(bytes, name, pack = defaultPack) {
  validatePack(pack);
  const file =
    String(name || "workbook.xlsx")
      .split(/[\\/]/)
      .pop() || "workbook.xlsx";
  if (!/\.xlsx$/i.test(file)) return blocked(file, "请选择 .xlsx 文件。");
  try {
    const { records, issues } = checkRows(workbookRows(bytes, pack), pack);
    return { file, status: issues.length ? "review" : "clear", records, issues, reason: "" };
  } catch (error) {
    return blocked(
      file,
      error instanceof InputError ? error.message : "无法解析工作簿，请确认文件完整并另存为 .xlsx 后重试。"
    );
  }
}
export function summarize(files) {
  const s = { files: files.length, clear: 0, review: 0, blocked: 0, records: 0, issues: 0 };
  for (const f of files) {
    s[f.status]++;
    s.records += f.records;
    s.issues += f.issues.length;
  }
  return s;
}
function csvCell(value) {
  let text = String(value ?? "");
  if (/^[\s\uFEFF]*[=+\-@＝＋－＠]/u.test(text) || /^[\t\r\n]/u.test(text)) text = "'" + text;
  return '"' + text.replace(/"/g, '""') + '"';
}
export function reportCsv(files, packName) {
  const rows = [
    ["序号", "文件", "规则包", "状态", "已检数据行", "工作表", "单元格", "检查类别", "字段", "原因"],
  ];
  files.forEach((f, index) => {
    const base = [index + 1, f.file, packName, statusLabels[f.status], f.records];
    if (f.issues.length) {
      for (const i of f.issues)
        rows.push([...base, i.sheet, i.cell, ruleLabels[i.type], i.field, i.reason]);
    } else rows.push([...base, "", "", "", "", f.reason || "本规则包未发现问题。"]);
  });
  return "\uFEFF" + rows.map((row) => row.map(csvCell).join(",")).join("\r\n") + "\r\n";
}
