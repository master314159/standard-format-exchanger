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
  const documentDom = new DOMParser().parseFromString(documentXml, "application/xml");
  const allTables = Array.from(documentDom.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "tbl"));
  const topTables = allTables.filter((table) => {
    for (let parent = table.parentNode; parent; parent = parent.parentNode) {
      if (parent.localName === "tbl") return false;
    }
    return true;
  });
  const formattedTable = topTables.find((table) => table.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "tblHeader").length);
  assert.ok(formattedTable, "at least one ordinary data table should be formatted");
  assert.ok(formattedTable.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "cantSplit").length);
  const tableProperties = Array.from(formattedTable.childNodes).find((node) => node.localName === "tblPr");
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
  assert.equal(formattedTable.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "noWrap").length, 0);
  assert.equal(formattedTable.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "tcFitText").length, 0);
  assert.equal(property("tblpPr"), undefined);
  if (path.basename(source).startsWith("09_")) assert.ok(tableWidth > 9072);
  const indents = formattedTable.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "ind");
  for (const indent of Array.from(indents)) {
    for (const name of ["firstLine", "firstLineChars", "hanging", "hangingChars", "left", "leftChars", "right", "rightChars"]) {
      assert.equal(indent.hasAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", name), false);
    }
  }
}
assert.match(documentXml, /w:eastAsia="仿宋_GB2312"/);
if (result.findings.some((item) => item.code === "outline_level_applied")) {
  assert.match(documentXml, /outlineLvl[^>]+w:val="[0-3]"/);
  assert.match(documentXml, /keepNext/);
  assert.match(documentXml, /keepLines/);
}
if (path.basename(source).startsWith("01_")) {
  assert.match(documentXml, /w:eastAsia="方正楷体_GB2312"/);
  assert.match(documentXml, /outlineLvl[^>]+w:val="0"/);
  assert.match(documentXml, /outlineLvl[^>]+w:val="1"/);
}
if (path.basename(source).startsWith("10_")) {
  assert.match(documentXml, /<w:hyperlink/);
  assert.match(documentXml, /<w:ins/);
}
if (path.basename(source).startsWith("13_")) {
  assert.ok(result.findings.some((item) => item.code === "technical_token_left_aligned"));
  assert.match(documentXml, /<w:jc w:val="left"\/>/);
}
if (path.basename(source).startsWith("14_")) {
  assert.ok(result.findings.some((item) => item.code === "table_complex_preserved"));
  assert.ok(result.findings.some((item) => item.code === "table_formatted"));
  assert.ok((documentXml.match(/<w:tbl>/g) || []).length > 2);
}
if (path.basename(source).startsWith("15_")) {
  assert.match(documentXml, /<w:vMerge/);
  assert.match(documentXml, /<w:gridCol w:w="[1-9][0-9]*"/);
}
if (path.basename(source).startsWith("16_")) {
  assert.ok(result.findings.some((item) => item.code === "automatic_number_spacing_normalized"));
  const numberingXml = await zip.file("word/numbering.xml").async("string");
  const numberingDom = new DOMParser().parseFromString(numberingXml, "application/xml");
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const number = Array.from(numberingDom.getElementsByTagNameNS(W, "num")).find((item) => item.getAttributeNS(W, "numId") === "42");
  const abstractId = number.getElementsByTagNameNS(W, "abstractNumId")[0].getAttributeNS(W, "val");
  assert.notEqual(abstractId, "42");
  const abstract = Array.from(numberingDom.getElementsByTagNameNS(W, "abstractNum")).find((item) => item.getAttributeNS(W, "abstractNumId") === abstractId);
  assert.equal(abstract.getElementsByTagNameNS(W, "suff")[0].getAttributeNS(W, "val"), "space");
  assert.equal(abstract.getElementsByTagNameNS(W, "tabs").length, 0);
  assert.equal(abstract.getElementsByTagNameNS(W, "ind").length, 0);
}
assert.ok(result.changedCount > 0);
if (template) assert.ok(result.findings.some((item) => item.code === "standard_template_used"));
if (inspection.analysis.tableCount) assert.ok(result.findings.some((item) => item.code === "table_formatted"));
if (path.basename(source).startsWith("08_") || path.basename(source).startsWith("09_")) {
  assert.ok(result.findings.some((item) => item.code === "table_width_fitted"));
  assert.ok(result.findings.some((item) => item.code === "table_ultra_wide_compacted"));
}
console.log(JSON.stringify({ outputDocx, outputReport, changed: result.changedCount, warnings: result.warningCount, bytes: outputBytes.length }, null, 2));
