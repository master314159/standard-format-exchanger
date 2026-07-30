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
const embeddedFontParts = names.filter((name) => /^word\/fonts\/web-font-\d+\.odttf$/.test(name)).length;
assert.ok(embeddedFontParts >= 5 && embeddedFontParts <= 6);
const settings = await zip.file("word/settings.xml").async("string");
assert.match(settings, /embedTrueTypeFonts/);
assert.doesNotMatch(settings, /saveSubsetFonts/);
const fontTable = await zip.file("word/fontTable.xml").async("string");
assert.ok((fontTable.match(/embedRegular/g) || []).length >= 5);
assert.match(fontTable, /w:name="方正楷体_GB2312"/);
assert.match(fontTable, /w:name="FZXiaoBiaoSong-B05"/);
assert.match(fontTable, /w:name="仿宋_GB2312"/);
const documentXml = await zip.file("word/document.xml").async("string");
if (inspection.analysis.tableCount) {
  assert.match(documentXml, /tblHeader/);
  assert.match(documentXml, /cantSplit/);
  const documentDom = new DOMParser().parseFromString(documentXml, "application/xml");
  const firstTable = documentDom.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "tbl")[0];
  const tableProperties = Array.from(firstTable.childNodes).find((node) => node.localName === "tblPr");
  const property = (name) => Array.from(tableProperties.childNodes).find((node) => node.localName === name);
  const tableWidth = Number(property("tblW").getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "w"));
  const sectionUsableWidths = Array.from(documentDom.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "sectPr")).map((section) => {
    const children = Array.from(section.childNodes);
    const pgSz = children.find((node) => node.localName === "pgSz");
    const pgMar = children.find((node) => node.localName === "pgMar");
    const value = (node, name) => Number(node && node.getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", name) || 0);
    return value(pgSz, "w") - value(pgMar, "left") - value(pgMar, "right") - value(pgMar, "gutter");
  });
  assert.equal(property("jc").getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "val"), "center");
  assert.equal(property("tblInd").getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "w"), "0");
  assert.equal(property("tblLayout").getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "type"), "fixed");
  assert.ok(tableWidth <= Math.max(...sectionUsableWidths));
  assert.equal(firstTable.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "noWrap").length, 0);
  assert.equal(firstTable.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "tcFitText").length, 0);
  assert.equal(property("tblpPr"), undefined);
  if (path.basename(source).startsWith("09_")) assert.ok(tableWidth > 9072);
  const indents = firstTable.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "ind");
  for (const indent of Array.from(indents)) {
    for (const name of ["firstLine", "firstLineChars", "hanging", "hangingChars", "left", "leftChars", "right", "rightChars"]) {
      assert.equal(indent.hasAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", name), false);
    }
  }
}
assert.match(documentXml, /w:eastAsia="仿宋_GB2312"/);
assert.match(documentXml, /outlineLvl[^>]+w:val="0"/);
if (path.basename(source).startsWith("01_")) {
  assert.match(documentXml, /w:eastAsia="方正楷体_GB2312"/);
  assert.match(documentXml, /outlineLvl[^>]+w:val="1"/);
}
assert.ok(result.changedCount > 0);
if (template) assert.ok(result.findings.some((item) => item.code === "standard_template_used"));
if (inspection.analysis.tableCount) assert.ok(result.findings.some((item) => item.code === "table_formatted"));
if (path.basename(source).startsWith("08_") || path.basename(source).startsWith("09_")) {
  assert.ok(result.findings.some((item) => item.code === "table_width_fitted"));
  assert.ok(result.findings.some((item) => item.code === "table_ultra_wide_compacted"));
}
console.log(JSON.stringify({ outputDocx, outputReport, changed: result.changedCount, warnings: result.warningCount, bytes: outputBytes.length }, null, 2));
