import { build } from "esbuild";
import { readFile, writeFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";
const root = fileURLToPath(new URL("../", import.meta.url));
const read = (p, encoding = "utf8") => readFile(new URL("../" + p, import.meta.url), encoding);
const save = (p, value) => writeFile(new URL("../" + p, import.meta.url), value);
const notices = (
  await Promise.all(
    [
      ["fflate", "LICENSE"],
      ["sax", "LICENSE.md"],
    ].map(async ([name, file]) => {
      const pkg = JSON.parse(await read("node_modules/" + name + "/package.json"));
      return name + " " + pkg.version + "\n" + (await read("node_modules/" + name + "/" + file));
    })
  )
).join("\n\n");
const options = {
  absWorkingDir: root,
  entryPoints: ["src/validator.js"],
  bundle: true,
  charset: "utf8",
  minify: false,
  target: "es2022",
  write: false,
  legalComments: "inline",
};
const [browser, api] = await Promise.all([
  build({ ...options, platform: "browser", format: "iife", globalName: "CampusCheck" }),
  build({ ...options, platform: "node", format: "cjs" }),
]);
const sample = await read("examples/yucai-demo.xlsx", null);
const [template, style, app] = await Promise.all(
  ["web/template.html", "web/style.css", "web/app.js"].map((p) => read(p))
);
// A data URL keeps XML parser literals and comments opaque to the HTML tokenizer.
const sampleScript = 'const sampleBase64="' + sample.toString("base64") + '";';
const script = Buffer.from([browser.outputFiles[0].text, sampleScript, app].join("\n")).toString("base64");
let html = template.replace("/*__STYLE__*/", () => style).replace("__SCRIPT_BASE64__", () => script);
html = html.replace(
  "<!--__LICENSES__-->",
  () =>
    '<template id="third-party-licenses">' +
    notices.replace(/&/g, "&amp;").replace(/</g, "&lt;") +
    "</template>"
);
await save("index.html", html);
await save(
  "api/engine.cjs",
  "/* Third-party licenses: see THIRD_PARTY_NOTICES.txt */\n" + api.outputFiles[0].text
);
await save("THIRD_PARTY_NOTICES.txt", notices.trim() + "\n");
console.log("Built index.html and api/engine.cjs");
