import assert from "node:assert/strict";
import fs from "node:fs";
import path from "node:path";
import vm from "node:vm";
import { webcrypto } from "node:crypto";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";

const [buildRootArg, sourceArg, outputArg, templateArg] = process.argv.slice(2);
if (!buildRootArg || !sourceArg || !outputArg) {
  throw new Error("usage: node integration.mjs <build-root> <source.docx> <output-dir>");
}
const buildRoot = path.resolve(buildRootArg);
const source = path.resolve(sourceArg);
const outputDir = path.resolve(outputArg);
fs.mkdirSync(outputDir, { recursive: true });

const window = { crypto: webcrypto };
const context = vm.createContext({ window, globalThis: window, crypto: webcrypto, DOMParser, XMLSerializer, JSZip, Blob, ArrayBuffer, Uint8Array, TextEncoder, TextDecoder, atob, btoa, console, Set });
vm.runInContext(fs.readFileSync(path.join(buildRoot, "private-fonts.js"), "utf8"), context);
vm.runInContext(fs.readFileSync(path.join(buildRoot, "engine.js"), "utf8"), context);

const sourceBytes = fs.readFileSync(source);
const file = {
  name: path.basename(source),
  size: sourceBytes.length,
  arrayBuffer: async () => sourceBytes.buffer.slice(sourceBytes.byteOffset, sourceBytes.byteOffset + sourceBytes.byteLength)
};
const inspection = await window.GongwenEngine.inspect(file);
let template = null;
if (templateArg) {
  const templatePath = path.resolve(templateArg);
  const templateBytes = fs.readFileSync(templatePath);
  template = await window.GongwenEngine.inspectTemplate({
    name: path.basename(templatePath),
    size: templateBytes.length,
    arrayBuffer: async () => templateBytes.buffer.slice(templateBytes.byteOffset, templateBytes.byteOffset + templateBytes.byteLength)
  });
}
const result = await window.GongwenEngine.process(inspection, "", template, () => {});
const outputBytes = Buffer.from(await result.outputBlob.arrayBuffer());
const outputDocx = path.join(outputDir, result.outputName);
const outputReport = path.join(outputDir, result.reportName);
fs.writeFileSync(outputDocx, outputBytes);
fs.writeFileSync(outputReport, result.reportHtml, "utf8");

const zip = await JSZip.loadAsync(outputBytes);
const names = Object.keys(zip.files);
assert.equal(names.filter((name) => /^word\/fonts\/web-font-\d+\.odttf$/.test(name)).length, template ? 6 : 5);
const settings = await zip.file("word/settings.xml").async("string");
assert.match(settings, /embedTrueTypeFonts/);
assert.doesNotMatch(settings, /saveSubsetFonts/);
const fontTable = await zip.file("word/fontTable.xml").async("string");
assert.ok((fontTable.match(/embedRegular/g) || []).length >= 5);
assert.match(fontTable, /w:name="方正楷体_GB2312"/);
assert.match(fontTable, /w:name="FZXiaoBiaoSong-B05"/);
assert.match(fontTable, /w:name="FZFangSong-Z02"/);
const documentXml = await zip.file("word/document.xml").async("string");
if (inspection.analysis.tableCount) assert.match(documentXml, /tblHeader/);
assert.match(documentXml, /w:eastAsia="方正楷体_GB2312"/);
assert.match(documentXml, /outlineLvl[^>]+w:val="0"/);
assert.match(documentXml, /outlineLvl[^>]+w:val="1"/);
assert.ok(result.changedCount > 0);
if (template) assert.ok(result.findings.some((item) => item.code === "standard_template_used"));
if (template) assert.match(fontTable, /w:name="仿宋_GB2312"/);
if (inspection.analysis.tableCount) assert.ok(result.findings.some((item) => item.code === "table_formatted"));
console.log(JSON.stringify({ outputDocx, outputReport, changed: result.changedCount, warnings: result.warningCount, bytes: outputBytes.length }, null, 2));
