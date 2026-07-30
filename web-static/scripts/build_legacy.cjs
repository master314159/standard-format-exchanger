const fs = require("fs");
const path = require("path");
const Babel = require("@babel/standalone");

const sourceRoot = path.resolve(process.argv[2]);
const distRoot = path.resolve(process.argv[3]);
if (!sourceRoot || !distRoot) throw new Error("usage: node build_legacy.cjs <src> <dist>");

function read(name) { return fs.readFileSync(path.join(sourceRoot, name), "utf8"); }
function write(name, value) { fs.writeFileSync(path.join(distRoot, name), value, "utf8"); }
function transform(name) {
  const output = Babel.transform(read(name), {
    sourceType: "script",
    presets: [["env", { targets: { ie: "11" }, modules: false, bugfixes: true }]],
    comments: true,
    compact: false
  }).code;
  if (/\basync\s+function\b|=>|\b(?:const|let)\s+/.test(output)) {
    throw new Error(name + " was not fully converted for IE 11");
  }
  write(name, output);
  return output;
}

const engine = transform("engine.js");
const app = transform("app.js");
const compat = read("compat-bootstrap.js");
const css = read("styles.css") + "\n" + read("styles-legacy.css");
const promise = fs.readFileSync(path.join(distRoot, "vendor", "promise-polyfill.min.js"), "utf8");
const jszip = fs.readFileSync(path.join(distRoot, "vendor", "jszip.min.js"), "utf8");
const fonts = fs.readFileSync(path.join(distRoot, "private-fonts.js"), "utf8");
const xiaoyao = fs.readFileSync(path.join(sourceRoot, "assets", "li-xiaoyao-chibi.png")).toString("base64");

function safeScript(value) { return value.replace(/<\/script/gi, "<\\/script"); }
let standalone = read("index.html");
standalone = standalone.replace("<!doctype html>", "<!doctype html>\n<!-- saved from url=(0014)about:internet -->");
standalone = standalone.replace(/\s*<link rel="stylesheet" href="styles\.css">\s*<link rel="stylesheet" href="styles-legacy\.css">/, "\n  <style>" + css + "</style>");
standalone = standalone.replace(/\s*<script src="compat-bootstrap\.js"><\/script>[\s\S]*?<script src="app\.js"><\/script>/,
  "\n  <script>" + safeScript(compat) + "</script>" +
  "\n  <script>" + safeScript(promise) + "</script>" +
  "\n  <script>" + safeScript(jszip) + "</script>" +
  "\n  <script>" + safeScript(fonts) + "</script>" +
  "\n  <script>" + safeScript(engine) + "</script>" +
  "\n  <script>" + safeScript(app) + "</script>");
standalone = standalone.replace('src="assets/li-xiaoyao-chibi.png"', 'src="data:image/png;base64,' + xiaoyao + '"');
write("gongwen-formatter-offline-compatible.html", standalone);

console.log(JSON.stringify({
  engineBytes: Buffer.byteLength(engine),
  appBytes: Buffer.byteLength(app),
  standaloneBytes: Buffer.byteLength(standalone)
}, null, 2));
