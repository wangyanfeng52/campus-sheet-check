import test from "node:test";
import assert from "node:assert/strict";
import { readFileSync } from "node:fs";
import { createHash } from "node:crypto";
import { zipSync, strToU8 } from "fflate";
import engine from "../api/engine.cjs";
import serverModule from "../api/server.cjs";

const { checkWorkbook, validatePack, defaultPack, reportCsv } = engine;
const demo = readFileSync(new URL("../examples/yucai-demo.xlsx", import.meta.url));
const fields = ["成果编号", "成果名称", "自评分", "权重", "加权分", "佐证编号"];
const formula = { formula: "C6*D6", cache: 42 };
const record = ["DEMO-001", "示例成果", 84, 0.5, formula, "EVD-001"];
const letters = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";
const ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
const office = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const rels = "http://schemas.openxmlformats.org/package/2006/relationships";
const escape = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/"/g, "&quot;");
const row = (rn, values) =>
  '<row r="' +
  rn +
  '">' +
  values
    .map((v, col) => {
      if (v === undefined || v === null) return "";
      const ref = ' r="' + letters[col] + rn + '"';
      if (typeof v === "number") return "<c" + ref + "><v>" + v + "</v></c>";
      if (v.formula !== undefined)
        return "<c" + ref + "><f>" + escape(v.formula) + "</f><v>" + v.cache + "</v></c>";
      if (v.xml) return "<c" + ref + " " + v.xml + "</c>";
      return "<c" + ref + ' t="inlineStr"><is><t>' + escape(v) + "</t></is></c>";
    })
    .join("") +
  "</row>";
function fixture(
  records = [record],
  { headers = fields, sheet = "成果自评", hidden = false, macro = false, style = false } = {}
) {
  const type = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml";
  const parts = {
    "[Content_Types].xml":
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="' +
      (macro ? "application/vnd.ms-excel.sheet.macroEnabled.main+xml" : type) +
      '"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>',
    "_rels/.rels":
      '<Relationships xmlns="' +
      rels +
      '"><Relationship Id="wb" Type="' +
      office +
      '/officeDocument" Target="xl/workbook.xml"/></Relationships>',
    "xl/workbook.xml":
      '<workbook xmlns="' +
      ns +
      '" xmlns:r="' +
      office +
      '"><sheets><sheet name="' +
      escape(sheet) +
      '" sheetId="1" r:id="ws"' +
      (hidden ? ' state="hidden"' : "") +
      "/></sheets></workbook>",
    "xl/_rels/workbook.xml.rels":
      '<Relationships xmlns="' +
      rels +
      '"><Relationship Id="ws" Type="' +
      office +
      '/worksheet" Target="worksheets/sheet1.xml"/>' +
      (style ? '<Relationship Id="style" Type="' + office + '/styles" Target="styles.xml"/>' : "") +
      "</Relationships>",
    "xl/worksheets/sheet1.xml":
      '<worksheet xmlns="' +
      ns +
      '"><sheetData>' +
      row(5, headers) +
      records.map((v, i) => row(i + 6, v)).join("") +
      "</sheetData></worksheet>",
  };
  if (style)
    parts["xl/styles.xml"] =
      '<styleSheet xmlns="' +
      ns +
      '"><cellXfs count="2"><xf numFmtId="0"/><xf numFmtId="14"/></cellXfs></styleSheet>';
  return zipSync(Object.fromEntries(Object.entries(parts).map(([key, value]) => [key, strToU8(value)])));
}
const check = (records, options, pack) => checkWorkbook(fixture(records, options), "虚构.xlsx", pack);
const replace = (col, value, source = record) => source.map((v, i) => (i === col ? value : v));
const hash = (bytes) => createHash("sha256").update(bytes).digest("hex");
test("公开样例逐格命中且输入字节保持一致", () => {
  const before = hash(demo),
    r = checkWorkbook(demo, "demo.xlsx");
  assert.equal(r.records, 10);
  assert.equal(r.status, "review");
  assert.deepEqual(
    r.issues.map((i) => [i.cell, i.type]),
    [
      ["D8", "range"],
      ["F12", "formula"],
      ["G15", "required"],
    ]
  );
  assert.equal(hash(demo), before);
});
test("单表内同一编号的所有位置均可追溯", () => {
  const r = check([record, replace(0, " DEMO-001 "), replace(0, "001")]);
  assert.deepEqual(
    r.issues.map((i) => [i.cell, i.type]),
    [
      ["A6", "unique"],
      ["A7", "unique"],
    ]
  );
  assert.ok(r.issues.every((i) => i.reason.includes("A6、A7")));
});
test("编号缺失时，部分填写的行仍会检查", () => {
  const r = check([replace(0, null)]);
  assert.deepEqual(
    r.issues.map((i) => [i.cell, i.type]),
    [["A6", "required"]]
  );
});
test("数值区间含端点，空值、文本数值、日期和负数分别处理", () => {
  for (const score of [0, 100]) assert.equal(check([replace(2, score)]).status, "clear");
  for (const score of ["80", 101, -1, { xml: 's="1"><v>42</v>' }, { formula: "1+2", cache: 3 }]) {
    assert.ok(
      check([replace(2, score)], { style: true }).issues.some((i) => i.cell === "C6" && i.type === "range")
    );
  }
  assert.deepEqual(
    check([replace(2, null)]).issues.map((i) => i.type),
    ["required"]
  );
});
test("已填成果才触发佐证必填，空白字符也视为缺填", () => {
  const pack = structuredClone(defaultPack);
  pack.rules = pack.rules.filter((r) => !(r.type === "required" && r.field === "成果名称"));
  assert.equal(check([[...record.slice(0, 5), "　"]], {}, pack).issues[0].cell, "F6");
  assert.equal(check([replace(5, null, replace(1, null))], {}, pack).status, "clear");
});
test("公式各态与数字结果相等时仍可区分", () => {
  assert.equal(check().status, "clear");
  for (const literal of [42, "=C6*D6", null])
    assert.deepEqual(
      check([replace(4, literal)]).issues.map((i) => i.type),
      ["formula"]
    );
  assert.equal(check([replace(4, { xml: '><f t="shared" si="0"/><v>42</v>' })]).status, "clear");
});
test("表头换列后按实际地址报告", () => {
  const order = [2, 4, 3, 1, 5, 0];
  const r = check([order.map((i) => replace(2, 101)[i])], { headers: order.map((i) => fields[i]) });
  assert.equal(r.issues[0].cell, "A6");
});
test("缺表、隐藏表、表头缺失或重复、仅剩空模板均不能通过", () => {
  for (const options of [
    { sheet: "其他" },
    { hidden: true },
    { headers: fields.slice(1) },
    { headers: [...fields, fields[0]] },
  ]) {
    assert.equal(check([record], options).status, "blocked");
  }
  assert.equal(check([]).status, "blocked");
  assert.equal(check([[null, null, null, 0.4, formula, null]]).status, "blocked");
});
test("拒绝损坏文件、宏工作簿及未知规则，错误不伪装成通过", () => {
  assert.equal(checkWorkbook(new Uint8Array([1, 2]), "bad.xlsx").status, "blocked");
  assert.equal(checkWorkbook(demo, "book.xls").status, "blocked");
  assert.equal(check([record], { macro: true }).status, "blocked");
  assert.throws(() => validatePack({ ...defaultPack, typo: true }));
  assert.throws(() =>
    validatePack({ ...defaultPack, rules: [{ type: "range", field: "自评分", min: 5, max: 2 }] })
  );
});
test("CSV 带 BOM，含通过和未完成状态，并按文本转义公式前缀", () => {
  const csv = reportCsv([checkWorkbook(demo, '=示例,"一".xlsx'), check(), check([])], defaultPack.name);
  assert.ok(csv.startsWith("\uFEFF"));
  assert.ok(csv.includes('"\u0027=示例,""一"".xlsx"'));
  assert.ok(csv.includes('"通过"'));
  assert.ok(csv.includes('"未完成校验"'));
});
test("单份和批量 API 使用同一规则，并隔离无法读取的文件", async (t) => {
  const server = serverModule.createServer();
  await new Promise((resolve) => server.listen(0, "127.0.0.1", resolve));
  t.after(
    () =>
      new Promise((resolve) => {
        server.close(resolve);
        server.closeAllConnections();
      })
  );
  const url = "http://127.0.0.1:" + server.address().port;
  assert.equal((await (await fetch(url + "/v1/health")).json()).status, "ok");
  const one = await fetch(url + "/v1/check?name=demo.xlsx", {
    method: "POST",
    headers: { "Content-Type": "application/octet-stream" },
    body: demo,
  });
  assert.equal(one.status, 200);
  assert.equal((await one.json()).issues.length, 3);
  const plain = Buffer.from(fixture()).toString("base64"),
    broken = Buffer.from("invalid").toString("base64");
  const files = Array.from({ length: 20 }, (_, i) => ({
    name: "batch-" + (i + 1) + ".xlsx",
    base64: i < 10 ? demo.toString("base64") : i < 18 ? plain : broken,
  }));
  const res = await fetch(url + "/v1/batch", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({ files }),
  });
  const batch = await res.json();
  assert.equal(res.status, 200);
  assert.deepEqual(batch.summary, {
    files: 20,
    clear: 8,
    review: 10,
    blocked: 2,
    records: 108,
    issues: 30,
  });
  assert.equal(
    (
      await fetch(url + "/v1/check", {
        method: "POST",
        headers: { "Content-Type": "application/octet-stream" },
        body: "invalid",
      })
    ).status,
    422
  );
  assert.equal(
    (
      await fetch(url + "/v1/batch", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: '{"files":[]}',
      })
    ).status,
    400
  );
});
