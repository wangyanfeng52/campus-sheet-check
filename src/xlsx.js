import { unzipSync } from "fflate";
import sax from "sax";

export const MAX_BYTES = 8 * 1024 * 1024;
const MAX_INFLATED = 48 * 1024 * 1024;
const MAX_CELLS = 200_000;
const MAX_RECORDS = 20_000;

export class InputError extends Error {}
export function fail(message) {
  throw new InputError(message);
}

function openArchive(bytes) {
  if (!(bytes instanceof Uint8Array) || bytes.length > MAX_BYTES) fail("单份文件上限为 8 MiB。");
  if (bytes[0] !== 0x50 || bytes[1] !== 0x4b || bytes[2] !== 3 || bytes[3] !== 4) {
    fail("请使用未加密的 .xlsx 工作簿。旧版 .xls、加密文件和损坏文件无法读取。");
  }
  const members = new Map();
  let total = 0;
  unzipSync(bytes, {
    filter(entry) {
      total += entry.originalSize;
      if (total > MAX_INFLATED || members.size >= 2500) fail("工作簿展开后过大或部件过多，请拆分文件。");
      if (members.has(entry.name)) fail("工作簿含有重名部件，请重新另存为 .xlsx。");
      members.set(entry.name, entry.originalSize);
      return false;
    },
  });
  return function readPart(name) {
    if (!members.has(name)) fail("工作簿缺少必要部件，请在 Excel 中重新另存。");
    const raw = unzipSync(bytes, { filter: (entry) => entry.name === name })[name];
    if (!raw || raw.length !== members.get(name)) fail("工作簿部件不完整。");
    const utf16 =
      raw[0] === 0xff && raw[1] === 0xfe
        ? "utf-16le"
        : raw[0] === 0xfe && raw[1] === 0xff
          ? "utf-16be"
          : "utf-8";
    return new TextDecoder(utf16, { fatal: true }).decode(raw);
  };
}

// Read only named package relationships. External relationship targets are never opened.
function partPath(source, target) {
  if (!target || /[\\?#]|\w+:/.test(target)) fail("工作簿内部部件地址不受支持。");
  const parts = target.startsWith("/") ? [] : source.split("/").slice(0, -1);
  for (const token of target.split("/")) {
    if (!token || token === ".") continue;
    if (token === "..") {
      if (!parts.length) fail("工作簿内部部件地址无效。");
      parts.pop();
    } else parts.push(token);
  }
  return parts.join("/");
}

function visit(xml, events) {
  const parser = sax.parser(true, { strictEntities: true, xmlns: true });
  const stack = [];
  parser.onerror = () => fail("工作簿 XML 格式有误，请重新另存为 .xlsx。");
  parser.ondoctype = () => fail("工作簿含有不受支持的 XML 文档类型。");
  parser.onopentag = (tag) => {
    if (stack.length > 96) fail("工作簿 XML 层级过深。");
    const attrs = Object.create(null);
    for (const attr of Object.values(tag.attributes)) attrs[attr.name] = attr.value;
    stack.push(tag.local);
    events.open?.(tag.local, attrs, stack, tag);
  };
  parser.ontext = parser.oncdata = (text) => events.text?.(text, stack);
  parser.onclosetag = () => {
    events.close?.(stack[stack.length - 1], stack);
    stack.pop();
  };
  parser.write(xml).close();
}

function relationships(read, source) {
  const cut = source.lastIndexOf("/") + 1;
  const path = source.slice(0, cut) + "_rels/" + source.slice(cut) + ".rels";
  const result = new Map();
  visit(read(path), {
    open(name, a) {
      if (name !== "Relationship" || a.TargetMode === "External") return;
      if (result.has(a.Id)) fail("工作簿部件索引重复。");
      result.set(a.Id, { type: a.Type?.split("/").pop(), target: a.Target });
    },
  });
  return result;
}

function strings(xml) {
  const list = [];
  let item = null;
  visit(xml, {
    open(name) {
      if (name === "si") item = "";
    },
    text(text, stack) {
      if (item !== null && stack.at(-1) === "t" && !stack.includes("rPh")) item += text;
    },
    close(name) {
      if (name !== "si") return;
      if (list.length >= MAX_CELLS) fail("共享文本条目过多，请拆分文件。");
      list.push(item);
      item = null;
    },
  });
  return list;
}

function dateStyles(xml) {
  const custom = new Map();
  const styles = new Set();
  let index = 0;
  visit(xml, {
    open(name, a, stack) {
      if (name === "numFmt") custom.set(Number(a.numFmtId), a.formatCode || "");
      if (name !== "xf" || stack.at(-2) !== "cellXfs") return;
      const id = Number(a.numFmtId);
      const fmt = (custom.get(id) || "").replace(/"[^"]*"|\\.|_.|\*.|\[(?![hms]+\])[^\]]*\]/gi, "");
      if (
        (id >= 14 && id <= 22) ||
        (id >= 27 && id <= 36) ||
        (id >= 45 && id <= 47) ||
        (id >= 50 && id <= 58) ||
        /[ydhms]/i.test(fmt)
      )
        styles.add(index);
      index++;
    },
  });
  return styles;
}

function decodedValue(cell, shared, dates) {
  const raw = cell.raw;
  switch (cell.type) {
    case "inlineStr":
      return { value: cell.inline, kind: "text" };
    case "s": {
      if (!/^\d+$/.test(raw) || Number(raw) >= shared.length) fail("共享文本索引无效。");
      return { value: shared[Number(raw)], kind: "text" };
    }
    case "str":
      return { value: raw, kind: "text" };
    case "b":
      return { value: raw === "1" ? "TRUE" : "FALSE", kind: "boolean" };
    case "e":
      return { value: raw || "#ERROR!", kind: "error" };
    case "d":
      return { value: raw, kind: "date" };
    case "n":
    case undefined: {
      if (!raw.trim()) return { value: "", kind: "empty" };
      const number = Number(raw);
      if (!Number.isFinite(number)) fail("单元格含有无法读取的数值。");
      return { value: number, kind: dates.has(cell.style) ? "date" : "number" };
    }
    default:
      fail("遇到不受支持的单元格数据类型。");
  }
}

function readRows(xml, shared, dates, headerRow) {
  const rows = new Map();
  let rowNumber = 0,
    nextColumn = 1,
    row = null,
    cell = null,
    count = 0;
  visit(xml, {
    open(name, a, stack) {
      if (name === "row" && stack.at(-2) === "sheetData") {
        const number = a.r === undefined ? rowNumber + 1 : Number(a.r);
        if (!Number.isInteger(number) || number <= rowNumber || number > 1048576) fail("工作表行号无效。");
        rowNumber = number;
        nextColumn = 1;
        row = new Map();
      } else if (name === "c" && row && stack.at(-2) === "row") {
        if (++count > MAX_CELLS) fail("目标工作表超过 20 万个单元格，请拆分文件。");
        let col = nextColumn;
        if (a.r) {
          const ref = /^([A-Z]{1,3})([1-9]\d*)$/.exec(a.r);
          if (!ref || Number(ref[2]) !== rowNumber) fail("单元格地址与行号不一致。");
          col = [...ref[1]].reduce((n, c) => n * 26 + c.charCodeAt(0) - 64, 0);
        }
        if (col < nextColumn || col > 16384) fail("目标工作表含有无效或重复的单元格地址。");
        nextColumn = col + 1;
        cell = { col, raw: "", inline: "", formula: false, type: a.t, style: Number(a.s || 0) };
      } else if (name === "f" && cell && stack.at(-2) === "c") cell.formula = true;
    },
    text(text, stack) {
      if (!cell) return;
      if (stack.at(-1) === "v" && stack.at(-2) === "c") cell.raw += text;
      if (stack.at(-1) === "t" && stack.includes("is") && !stack.includes("rPh")) cell.inline += text;
    },
    close(name, stack) {
      if (name === "c" && cell && stack.at(-2) === "row") {
        if (rowNumber >= headerRow) {
          const value = decodedValue(cell, shared, dates);
          if (cell.formula || value.value !== "") row.set(cell.col, { ...value, formula: cell.formula });
        }
        cell = null;
      } else if (name === "row" && row && stack.at(-2) === "sheetData") {
        if (rowNumber >= headerRow && row.size) {
          if (rows.size > MAX_RECORDS) fail("目标工作表超过 2 万行，请拆分文件。");
          rows.set(rowNumber, row);
        }
        row = null;
      }
    },
  });
  return rows;
}

export function workbookRows(bytes, pack) {
  const read = openArchive(bytes);
  const root = relationships(read, "");
  const main = [...root.values()].find((r) => r.type === "officeDocument");
  if (!main) fail("文件没有 Excel 工作簿结构。");
  const book = partPath("", main.target);
  let defaultType, overrideType;
  const extension = book.split(".").pop().toLowerCase();
  visit(read("[Content_Types].xml"), {
    open(n, a) {
      if (n === "Default" && a.Extension?.toLowerCase() === extension) defaultType = a.ContentType;
      if (n === "Override" && a.PartName === "/" + book) overrideType = a.ContentType;
    },
  });
  if (
    (overrideType ?? defaultType) !==
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
  )
    fail("只支持普通 .xlsx 工作簿，请将该文件另存为 .xlsx。");
  let selected;
  visit(read(book), {
    open(n, a, stack, tag) {
      if (n !== "sheet" || stack.at(-2) !== "sheets" || a.name !== pack.sheet) return;
      if (selected) fail("目标工作表名称重复。");
      const relId = Object.values(tag.attributes).find(
        (attr) => attr.local === "id" && attr.uri.endsWith("/relationships")
      );
      selected = { id: relId?.value, hidden: a.state === "hidden" || a.state === "veryHidden" };
    },
  });
  if (!selected) fail("找不到工作表「" + pack.sheet + "」，请核对规则包和工作表名称。");
  if (selected.hidden) fail("规则指定的工作表已隐藏，请确认报表版本后重试。");
  const rels = relationships(read, book);
  const worksheet = rels.get(selected.id);
  if (worksheet?.type !== "worksheet") fail("目标工作表部件无效。");
  const findPart = (type) => [...rels.values()].find((r) => r.type === type);
  const sst = findPart("sharedStrings"),
    styles = findPart("styles");
  return readRows(
    read(partPath(book, worksheet.target)),
    sst ? strings(read(partPath(book, sst.target))) : [],
    styles ? dateStyles(read(partPath(book, styles.target))) : new Set(),
    pack.headerRow
  );
}
