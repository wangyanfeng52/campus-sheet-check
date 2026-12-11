(() => {
  "use strict";
  const {
    checkWorkbook,
    validatePack,
    defaultPack,
    blocked,
    summarize,
    reportCsv,
    ruleLabels,
    statusLabels,
    MAX_FILES,
    MAX_BYTES,
  } = CampusCheck;
  const el = (id) => document.getElementById(id);
  const PAGE_SIZE = 50;
  let selectedPack = defaultPack,
    reportPack = defaultPack,
    results = [],
    page = 0,
    busy = false;
  function node(tag, text, css) {
    const n = document.createElement(tag);
    if (text !== undefined) n.textContent = text;
    if (css) n.className = css;
    return n;
  }
  function setBusy(value) {
    busy = value;
    for (const id of ["pick", "demo", "importRules", "resetRules"]) el(id).disabled = value;
  }
  function packView() {
    el("packName").textContent = selectedPack.name;
    el("packScope").textContent =
      "工作表「" + selectedPack.sheet + "」，表头在第 " + selectedPack.headerRow + " 行。";
    el("ruleList").replaceChildren(
      ...selectedPack.rules.map((r) => {
        let note = ruleLabels[r.type];
        if (r.type === "formula") note = "保留 Excel 公式";
        if (r.type === "required") note = r.whenPresent ? "填写" + r.whenPresent + "后必填" : "必填";
        if (r.type === "unique") note = "同一工作表内唯一";
        if (r.type === "range") note = r.min + " 至 " + r.max + "，含两端";
        return node("li", r.field + "：" + note);
      })
    );
    el("resetRules").hidden = selectedPack === defaultPack;
  }
  function resultView() {
    const any = results.length > 0;
    el("empty").hidden = any;
    el("output").hidden = !any;
    el("csv").disabled = !any || busy;
    if (!any) return;
    const s = summarize(results);
    for (const [id, n] of Object.entries({
      total: s.files,
      review: s.review,
      issueCount: s.issues,
      blocked: s.blocked,
    }))
      el(id).textContent = n;
    el("reportScope").textContent =
      reportPack.name + "，已检查 " + s.records + " 条记录，" + s.clear + " 份通过。";
    const filter = el("fileFilter").value,
      status = el("statusFilter").value;
    const lines = [];
    results.forEach((f, index) => {
      if ((filter !== "" && filter !== String(index)) || (status && f.status !== status)) return;
      if (f.issues.length) f.issues.forEach((i) => lines.push({ f, i, index }));
      else lines.push({ f, index });
    });
    page = Math.min(page, Math.max(0, Math.ceil(lines.length / PAGE_SIZE) - 1));
    const start = page * PAGE_SIZE,
      end = Math.min(start + PAGE_SIZE, lines.length);
    const rows = [];
    for (const { f, i, index } of lines.slice(start, end)) {
      const tr = node("tr"),
        position = node("td"),
        type = node("td");
      position.append(
        node("strong", i ? i.sheet + "!" + i.cell : statusLabels[f.status]),
        node("small", index + 1 + ". " + f.file)
      );
      type.append(node("span", i ? ruleLabels[i.type] : statusLabels[f.status], "tag " + f.status));
      if (i) type.append(node("small", i.field));
      tr.append(position, type, node("td", i ? i.reason : f.reason || "本规则包未发现问题。"));
      rows.push(tr);
    }
    if (!rows.length) {
      const tr = node("tr"),
        td = node("td", "没有符合筛选条件的记录。");
      td.colSpan = 3;
      tr.append(td);
      rows.push(tr);
    }
    el("bodyRows").replaceChildren(...rows);
    el("count").textContent = lines.length
      ? "第 " + (start + 1) + " 至 " + end + " 条，共 " + lines.length + " 条"
      : "0 条";
    el("previous").disabled = page === 0;
    el("next").disabled = end >= lines.length;
  }
  function fillFiles() {
    const options = [new Option("全部文件", "")];
    results.forEach((item, index) => options.push(new Option(index + 1 + ". " + item.file, String(index))));
    el("fileFilter").replaceChildren(...options);
    el("statusFilter").value = "";
    page = 0;
  }
  function demoBytes() {
    return Uint8Array.from(atob(sampleBase64), (c) => c.charCodeAt(0));
  }
  function download(data, filename, type) {
    const url = URL.createObjectURL(new Blob([data], { type }));
    const a = node("a");
    a.href = url;
    a.download = filename;
    document.body.append(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
  }
  async function run(files, pack) {
    if (busy || !files.length) return;
    if (files.length > MAX_FILES) {
      el("progress").textContent = "每批最多支持 50 份，请分批选择。";
      return;
    }
    setBusy(true);
    results = [];
    reportPack = pack;
    resultView();
    try {
      for (let n = 0; n < files.length; n++) {
        const f = files[n];
        el("progress").textContent = "正在校验第 " + (n + 1) + " / " + files.length + " 份";
        await new Promise((done) => setTimeout(done, 0));
        if (f.size > MAX_BYTES) {
          results.push(blocked(f.name, "单份文件上限为 8 MiB。"));
          continue;
        }
        try {
          results.push(checkWorkbook(new Uint8Array(await f.arrayBuffer()), f.name, pack));
        } catch {
          results.push(blocked(f.name, "无法读取文件，请检查文件是否可访问。"));
        }
      }
      el("progress").textContent = "";
    } finally {
      setBusy(false);
      fillFiles();
      resultView();
    }
  }
  function changePack(pack) {
    selectedPack = pack;
    results = [];
    packView();
    fillFiles();
    resultView();
    el("progress").textContent = "已切换规则包，请重新选择报表。";
  }
  el("pick").onclick = () => el("files").click();
  el("files").onchange = (e) => {
    const list = [...e.target.files];
    e.target.value = "";
    run(list, selectedPack);
  };
  el("drop").ondragover = (e) => {
    e.preventDefault();
    el("drop").classList.add("drag");
  };
  el("drop").ondragleave = () => el("drop").classList.remove("drag");
  el("drop").ondrop = (e) => {
    e.preventDefault();
    el("drop").classList.remove("drag");
    run([...e.dataTransfer.files], selectedPack);
  };
  window.addEventListener("dragover", (e) => e.preventDefault());
  window.addEventListener("drop", (e) => e.preventDefault());
  el("demo").onclick = () => run([new File([demoBytes()], "育才自评（虚构样例）.xlsx")], defaultPack);
  el("sample").onclick = () =>
    download(
      demoBytes(),
      "育才自评（虚构样例）.xlsx",
      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    );
  el("importRules").onclick = () => el("ruleFile").click();
  el("ruleFile").onchange = async (e) => {
    const f = e.target.files[0];
    e.target.value = "";
    if (!f || busy) return;
    setBusy(true);
    try {
      if (f.size > 65536) throw Error("规则包超过 64 KiB。");
      const pack = validatePack(JSON.parse((await f.text()).replace(/^\uFEFF/, "")));
      changePack(pack);
    } catch (err) {
      el("progress").textContent =
        "规则包未载入。" + (err instanceof SyntaxError ? "请检查 JSON 格式。" : err.message);
    } finally {
      setBusy(false);
      resultView();
    }
  };
  el("resetRules").onclick = () => changePack(defaultPack);
  for (const id of ["fileFilter", "statusFilter"])
    el(id).onchange = () => {
      page = 0;
      resultView();
    };
  el("previous").onclick = () => {
    page--;
    resultView();
  };
  el("next").onclick = () => {
    page++;
    resultView();
  };
  el("csv").onclick = () =>
    download(reportCsv(results, reportPack.name), "报表校验报告.csv", "text/csv;charset=utf-8");
  packView();
  resultView();
})();
