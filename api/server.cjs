"use strict";
const http = require("node:http");
const fs = require("node:fs");
const path = require("node:path");
const {
  checkWorkbook,
  defaultPack,
  validatePack,
  blocked,
  summarize,
  MAX_FILES,
  MAX_BYTES,
} = require("./engine.cjs");
const HOST = "127.0.0.1";
const MAX_BATCH_BODY = 48 * 1024 * 1024;
class HttpError extends Error {
  constructor(status, message) {
    super(message);
    this.status = status;
  }
}
async function body(req, limit) {
  if (Number(req.headers["content-length"]) > limit) throw new HttpError(413, "请求体超过大小限制。");
  const chunks = [];
  let total = 0;
  for await (const buf of req) {
    total += buf.length;
    if (total > limit) throw new HttpError(413, "请求体超过大小限制。");
    chunks.push(buf);
  }
  return Buffer.concat(chunks, total);
}
function fileName(value) {
  return (
    typeof value === "string" &&
    value.length > 0 &&
    value.length <= 255 &&
    !/[\u0000-\u001f]/.test(value) &&
    !/[\\/]/.test(value)
  );
}
function checkBatchItem(item, pack, index) {
  if (!item || !fileName(item.name))
    return blocked("第 " + (index + 1) + " 份", "须提供不含路径的文件名。");
  if (
    typeof item.base64 !== "string" ||
    !item.base64.length ||
    item.base64.length % 4 !== 0 ||
    item.base64.length > 4 * Math.ceil(MAX_BYTES / 3) ||
    !/^[A-Za-z0-9+/]*={0,2}$/.test(item.base64)
  ) {
    return blocked(item.name, "文件编码无效或单份文件超过 8 MiB。");
  }
  return checkWorkbook(Buffer.from(item.base64, "base64"), item.name, pack);
}
function createServer(pack = defaultPack) {
  validatePack(pack);
  const homepage = fs.readFileSync(path.join(__dirname, "..", "index.html"));
  const server = http.createServer(async (req, res) => {
    res.setHeader("Cache-Control", "no-store");
    res.setHeader("X-Content-Type-Options", "nosniff");
    res.setHeader("Referrer-Policy", "no-referrer");
    res.setHeader("X-Frame-Options", "DENY");
    function json(status, data) {
      res.writeHead(status, { "Content-Type": "application/json; charset=utf-8" });
      res.end(JSON.stringify(data));
    }
    try {
      const port = server.address().port;
      const hosts = [HOST + ":" + port, "localhost:" + port];
      if (port === 80) hosts.push(HOST, "localhost");
      if (
        !hosts.includes(req.headers.host) ||
        (req.headers.origin && req.headers.origin !== "http://" + req.headers.host)
      ) {
        throw new HttpError(403, "仅接受本机同源请求。");
      }
      const url = new URL(req.url, "http://" + req.headers.host);
      if (req.method === "GET") {
        if (url.pathname === "/") {
          res.writeHead(200, { "Content-Type": "text/html; charset=utf-8" });
          res.end(homepage);
          return;
        }
        if (url.pathname === "/v1/health") {
          json(200, { status: "ok", version: "0.1.0" });
          return;
        }
        if (url.pathname === "/v1/rules") {
          json(200, pack);
          return;
        }
      }
      if (req.method !== "POST" || !["/v1/check", "/v1/batch"].includes(url.pathname)) {
        throw new HttpError(404, "没有此接口。");
      }
      const type = (req.headers["content-type"] || "").split(";")[0].trim().toLowerCase();
      if (url.pathname === "/v1/check") {
        if (
          ![
            "application/octet-stream",
            "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
          ].includes(type)
        ) {
          throw new HttpError(415, "请用 application/octet-stream 发送 .xlsx 原始字节。");
        }
        const name = url.searchParams.get("name") ?? "workbook.xlsx";
        if (!fileName(name)) throw new HttpError(400, "请提供不含路径的文件名。");
        const report = checkWorkbook(await body(req, MAX_BYTES), name, pack);
        json(report.status === "blocked" ? 422 : 200, { rulePack: pack.name, ...report });
        return;
      }
      if (type !== "application/json") throw new HttpError(415, "批量接口需要 application/json。");
      let batch;
      const raw = await body(req, MAX_BATCH_BODY);
      try {
        batch = JSON.parse(raw.toString("utf8"));
      } catch {
        throw new HttpError(400, "JSON 格式无效。");
      }
      if (!Array.isArray(batch?.files) || !batch.files.length || batch.files.length > MAX_FILES) {
        throw new HttpError(400, "files 须包含 1 至 50 份文件。");
      }
      const files = batch.files.map((item, i) => checkBatchItem(item, pack, i));
      json(200, { rulePack: pack.name, summary: summarize(files), files });
    } catch (err) {
      if (!res.headersSent && !res.destroyed)
        json(err instanceof HttpError ? err.status : 500, {
          error: err instanceof HttpError ? err.message : "处理请求失败。",
        });
      if (!req.complete) req.resume();
    }
  });
  server.requestTimeout = 60000;
  server.headersTimeout = 10000;
  return server;
}
module.exports = { createServer };

if (require.main === module) {
  const { parseArgs } = require("node:util");
  try {
    const { values } = parseArgs({
      options: { port: { type: "string", default: "8765" }, rules: { type: "string" } },
    });
    const port = Number(values.port);
    if (!Number.isInteger(port) || port < 1 || port > 65535) throw Error("请指定 1 至 65535 的端口。");
    let pack = defaultPack;
    if (values.rules) {
      if (fs.statSync(values.rules).size > 65536) throw Error("规则包超过 64 KiB。");
      pack = validatePack(JSON.parse(fs.readFileSync(values.rules, "utf8").replace(/^\uFEFF/, "")));
    }
    const server = createServer(pack);
    server.on("error", (e) => {
      console.error(
        e.code === "EADDRINUSE" ? "端口已占用，可用 --port 选择其他端口。" : "本机 API 启动失败。"
      );
      process.exitCode = 1;
    });
    server.listen(port, HOST, () =>
      console.log("本机校验 API 已启动 http://" + HOST + ":" + port + "  按 Ctrl+C 关闭。")
    );
  } catch (err) {
    console.error("启动失败。" + err.message);
    process.exitCode = 1;
  }
}
