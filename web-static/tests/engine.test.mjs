import assert from "node:assert/strict";
import fs from "node:fs";
import vm from "node:vm";
import { webcrypto } from "node:crypto";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import JSZip from "jszip";

const window = { crypto: webcrypto };
const context = vm.createContext({ window, globalThis: window, crypto: webcrypto, DOMParser, XMLSerializer, JSZip, Blob, ArrayBuffer, Uint8Array, TextEncoder, TextDecoder, atob, btoa, console, Set });
vm.runInContext(fs.readFileSync(new URL("../src/engine.js", import.meta.url), "utf8"), context);
const test = window.GongwenEngine._test;

assert.deepEqual(JSON.parse(JSON.stringify(window.GongwenEngine.builtInProfiles.map((item) => item.id))), ["network_college", "gbt9704", "academic", "legal"]);

assert.equal(test.templateRole("一级标题：使用黑体三号字。"), "heading_1");
assert.equal(test.templateRole("正文内容应使用仿宋_GB2312三号字。"), "body");
assert.equal(test.fontName({ family: "FZKai-Z03S", displayFamily: "方正楷体_GB2312" }), "方正楷体_GB2312");
assert.equal(test.exactTemplateFontRole("仿宋_GB2312", {
  body: { family: "FZFangSong-Z02", displayFamily: "FZFangSong-Z02" },
  template_fangsong_gb2312: { family: "FangSong_GB2312", displayFamily: "仿宋_GB2312" }
}), "template_fangsong_gb2312");
assert.equal(test.exactTemplateFontRole("仿宋_GB2312", {
  body: { family: "FZFangSong-Z02", displayFamily: "FZFangSong-Z02" }
}), "");
assert.equal(test.exactTemplateFontRole("黑体", {
  hei: { family: "SimHei", displayFamily: "SimHei" }
}), "hei");
assert.equal(test.detectRole("培训市场洞察报告", 0, 20).role, "title");
assert.equal(test.detectRole("基于成飞对外培训业务的五看三定分析", 1, 20).role, "subtitle");
assert.equal(test.detectRole("第一部分 市场洞察", 2, 20).role, "heading_1");
assert.equal(test.detectRole("第一节 总体情况", 3, 20).role, "heading_2");
assert.equal(test.detectRole("资料来源", 18, 20).role, "heading_1");
assert.equal(test.detectRole("一、工作安排", 3, 20).role, "heading_1");
assert.equal(test.detectRole("（一）总体要求", 4, 20).role, "heading_2");
assert.equal(test.detectRole("1. 主要任务", 5, 20).role, "heading_3");
assert.equal(test.detectRole("1、一级内容", 2, 20, null, { arabicTop: true }).role, "heading_1");
assert.equal(test.detectRole("3.2 二级内容", 3, 20, null, { arabicTop: true }).role, "heading_2");
assert.equal(test.detectRole("3.2.1 三级内容", 4, 20, null, { arabicTop: true }).role, "heading_3");
const explicitHeadingXml = new DOMParser().parseFromString('<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:pStyle w:val="Heading2"/></w:pPr><w:r><w:t>1、显式二级标题</w:t></w:r></w:p>', 'application/xml');
assert.equal(test.detectRole("1、显式二级标题", 2, 20, explicitHeadingXml.documentElement, { arabicTop: true }).role, "heading_2");
const misleadingHeadingXml = new DOMParser().parseFromString('<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:pStyle w:val="Heading3"/></w:pPr><w:r><w:t>1.编制依据：需说明文件编号、文件名称以及文件来源（公司文件、外来文件或用户要求等）</w:t></w:r></w:p>', 'application/xml');
const downgradedRole = test.detectRole("1.编制依据：需说明文件编号、文件名称以及文件来源（公司文件、外来文件或用户要求等）", 5, 20, misleadingHeadingXml.documentElement, { arabicTop: false });
assert.equal(downgradedRole.role, "body");
assert.equal(downgradedRole.outlineDowngraded, true);
const punctuatedHeadingXml = new DOMParser().parseFromString('<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>一、工作安排。</w:t></w:r></w:p>', 'application/xml');
assert.equal(test.detectRole("一、工作安排。", 5, 20, punctuatedHeadingXml.documentElement, { arabicTop: false }).role, "heading_1");
assert.equal(test.detectRole("1. 这是正文列表内容，包含完整句子和句号，不应被程序误加粗。", 5, 20).role, "body");
assert.equal(test.detectRole("（1）这是另一条正文说明；同样不属于四级标题。", 6, 20).role, "body");
assert.equal(test.detectRole("附件1：课程大纲模板", 0, 20).role, "attachment");

const frontMatterXml = new DOMParser().parseFromString('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>附件1：课程大纲模板</w:t></w:r></w:p><w:tbl><w:tr><w:tc><w:p><w:r><w:t>课程名称</w:t></w:r></w:p></w:tc></w:tr></w:tbl><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>《****（课程名称）》课程大纲（宋体三号，加粗，居中）</w:t></w:r></w:p></w:body></w:document>', 'application/xml');
const frontMatterParagraphs = Array.from(frontMatterXml.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "p")).map((element) => ({ element, text: test.visibleText(element) }));
assert.equal(test.visibleText(test.primaryTitleElement(frontMatterParagraphs)), "《****（课程名称）》课程大纲（宋体三号，加粗，居中）");

const autoHeadingDocument = new DOMParser().parseFromString('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="51"/></w:numPr></w:pPr><w:r><w:t>课程结构</w:t></w:r></w:p><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="52"/></w:numPr></w:pPr><w:r><w:t>***技术与工具</w:t></w:r></w:p><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="53"/></w:numPr></w:pPr><w:r><w:t>编制依据：需说明文件编号、文件名称以及文件来源（公司文件、外来文件或用户要求等）。</w:t></w:r></w:p></w:body></w:document>', 'application/xml');
const autoHeadingNumbering = new DOMParser().parseFromString('<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="51"><w:lvl w:ilvl="0"><w:numFmt w:val="chineseCounting"/><w:lvlText w:val="（%1）"/></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="52"><w:lvl w:ilvl="0"><w:numFmt w:val="chineseCounting"/><w:lvlText w:val="第%1章："/></w:lvl></w:abstractNum><w:abstractNum w:abstractNumId="53"><w:lvl w:ilvl="0"><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum><w:num w:numId="51"><w:abstractNumId w:val="51"/></w:num><w:num w:numId="52"><w:abstractNumId w:val="52"/></w:num><w:num w:numId="53"><w:abstractNumId w:val="53"/></w:num></w:numbering>', 'application/xml');
const autoHeadingParagraphs = Array.from(autoHeadingDocument.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "p")).map((element) => ({ element, text: test.visibleText(element) }));
const autoHeadingRoles = test.automaticNumberingRoleMap(autoHeadingNumbering, null, autoHeadingParagraphs);
assert.equal(autoHeadingRoles.get(autoHeadingParagraphs[0].element).role, "heading_2");
assert.equal(autoHeadingRoles.get(autoHeadingParagraphs[1].element).role, "heading_1");
assert.equal(autoHeadingRoles.has(autoHeadingParagraphs[2].element), false);

const stylesForRepair = new DOMParser().parseFromString('<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:style w:type="paragraph" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:pPr><w:numPr><w:numId w:val="88"/></w:numPr><w:ind w:firstLineChars="0"/></w:pPr><w:rPr><w:rFonts w:eastAsia="宋体"/><w:sz w:val="20"/></w:rPr></w:style></w:styles>', 'application/xml');
const repairedProfile = {
  title: { familyRole: "title", size: 22, align: "center", first: 0, line: 30, bold: false },
  subtitle: { familyRole: "kai", size: 16, align: "center", first: 0, line: 30, bold: false },
  recipient: { familyRole: "body", size: 16, align: "left", first: 0, line: 30, bold: false },
  body: { familyRole: "body", size: 16, align: "both", first: 2, line: 30, bold: false },
  heading_1: { familyRole: "hei", size: 16, align: "left", first: 2, line: 30, bold: false },
  heading_2: { familyRole: "kai", size: 16, align: "left", first: 2, line: 30, bold: false },
  heading_3: { familyRole: "body", size: 16, align: "left", first: 2, line: 30, bold: false },
  heading_4: { familyRole: "body", size: 16, align: "left", first: 2, line: 30, bold: false },
  attachment: { familyRole: "body", size: 16, align: "left", first: 0, line: 30, bold: false },
  signature: { familyRole: "body", size: 16, align: "center", first: 0, line: 30, bold: false },
  date: { familyRole: "body", size: 16, align: "center", first: 0, line: 30, bold: false },
  other: { familyRole: "body", size: 16, align: "left", first: 0, line: 30, bold: false }
};
const repairedStyles = test.ensureDocumentStyles(stylesForRepair, repairedProfile, {
  title: { family: "FZXiaoBiaoSong-B05", displayFamily: "方正小标宋_GBK" },
  body: { family: "FZFangSong-Z02", displayFamily: "方正仿宋_GBK" },
  hei: { family: "SimHei", displayFamily: "黑体" },
  kai: { family: "FZKai-Z03S", displayFamily: "方正楷体_GB2312" },
  fallback: { family: "Noto Serif CJK SC", displayFamily: "思源宋体" }
});
const repairedHeading1 = Array.from(stylesForRepair.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "style")).find((style) => style.getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "styleId") === repairedStyles.heading_1);
assert.equal(repairedHeading1.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "numPr").length, 0);
assert.equal(repairedHeading1.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "outlineLvl")[0].getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "val"), "0");
assert.equal(repairedHeading1.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "ind")[0].getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "firstLineChars"), "200");
assert.equal(repairedHeading1.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "rFonts")[0].getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "eastAsia"), "黑体");
assert.equal(repairedHeading1.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "qFormat").length, 1);

const formGridXml = new DOMParser().parseFromString('<w:tbl xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:tr><w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>课程名称</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc><w:tc><w:p><w:r><w:rPr><w:b/></w:rPr><w:t>课程编码</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr><w:tr><w:tc><w:p><w:r><w:t>编修单位</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc><w:tc><w:p><w:r><w:t>编修人</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>', 'application/xml');
assert.equal(test.tableHasHeaderRow(formGridXml.documentElement, Array.from(formGridXml.documentElement.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "tr"))), false);
assert.equal(test.detectDocumentType("年度工作报告.docx", []).type, "报告");
assert.equal(test.sha256Fallback(new TextEncoder().encode("abc")), "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad");
const conflictingBoldXml = new DOMParser().parseFromString('<w:r xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:rPr><w:b w:val="0"/><w:bCs w:val="true"/></w:rPr><w:t>正文</w:t></w:r>', 'application/xml');
assert.equal(test.explicitRunBold(conflictingBoldXml.documentElement), false);
const headingXml = new DOMParser().parseFromString('<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>3.2 二级内容</w:t></w:r></w:p>', 'application/xml');
assert.equal(test.normalizeSimpleParagraph(headingXml.documentElement, "heading_2").newText, "（二）二级内容");
for (const [role, source, expected] of [
  ["heading_1", "一、      工作安排", "一、工作安排"],
  ["heading_2", "（一）\t总体要求", "（一）总体要求"],
  ["heading_3", "1.　　具体任务", "1.具体任务"],
  ["heading_4", "（1）   落实措施", "（1）落实措施"]
]) {
  const paragraph = new DOMParser().parseFromString(`<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>${source}</w:t></w:r></w:p>`, 'application/xml');
  assert.equal(test.normalizeSimpleParagraph(paragraph.documentElement, role).newText, expected);
}
const numberedDocument = new DOMParser().parseFromString('<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="42"/></w:numPr></w:pPr><w:r><w:t>自动编号内容</w:t></w:r></w:p></w:body></w:document>', 'application/xml');
const numberingXml = new DOMParser().parseFromString('<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="42"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:suff w:val="tab"/><w:pPr><w:tabs><w:tab w:val="num" w:pos="2880"/></w:tabs><w:ind w:left="2880" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="42"><w:abstractNumId w:val="42"/></w:num></w:numbering>', 'application/xml');
const numberedParagraph = numberedDocument.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "p")[0];
const numberingFindings = [];
const numberingRules = new Map([[numberedParagraph, { size: 16, first: 2, left: 0, right: 0 }]]);
test.normalizeAutomaticNumberingSpacing(numberingXml, null, [numberedDocument], [numberedParagraph], numberingFindings, numberingRules);
const number = Array.from(numberingXml.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "num")).find((item) => item.getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "numId") === "42");
const normalizedAbstractId = number.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "abstractNumId")[0].getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "val");
assert.notEqual(normalizedAbstractId, "42");
const normalizedAbstract = Array.from(numberingXml.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "abstractNum")).find((item) => item.getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "abstractNumId") === normalizedAbstractId);
assert.equal(normalizedAbstract.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "suff")[0].getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "val"), "space");
assert.equal(normalizedAbstract.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "tabs").length, 0);
assert.equal(normalizedAbstract.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "ind").length, 0);
const paragraphIndent = numberedParagraph.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "ind")[0];
assert.equal(paragraphIndent.getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "left"), "0");
assert.equal(paragraphIndent.getAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "firstLine"), "640");
assert.equal(paragraphIndent.hasAttributeNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "firstLineChars"), false);
assert.ok(numberingFindings.some((item) => item.code === "automatic_number_spacing_normalized" && item.applied));
const revisionXml = new DOMParser().parseFromString('<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>正文</w:t></w:r><w:hyperlink><w:r><w:t>链接</w:t></w:r></w:hyperlink><w:ins><w:hyperlink><w:r><w:t>新增</w:t></w:r></w:hyperlink></w:ins><w:del><w:r><w:t>删除</w:t></w:r></w:del><w:moveFrom><w:r><w:t>移出</w:t></w:r></w:moveFrom><w:moveTo><w:r><w:t>移入</w:t></w:r></w:moveTo></w:p>', 'application/xml');
assert.equal(test.visibleText(revisionXml.documentElement), "正文链接新增移入");
assert.equal(test.containsLongTechnicalToken("访问 https://internal.example.test/departments/training/report?id=2026 查看详情"), true);
assert.equal(test.containsLongTechnicalToken("路径 C:\\department\\training\\report 与邮箱 training-office@example.test 请保留"), true);
assert.equal(test.containsLongTechnicalToken("普通中文短句"), false);
const paginationXml = new DOMParser().parseFromString('<w:p xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:r><w:t>一级标题</w:t></w:r></w:p>', 'application/xml');
test.setPaginationControls(paginationXml.documentElement, "heading_1");
assert.equal(paginationXml.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "keepNext").length, 1);
assert.equal(paginationXml.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "keepLines").length, 1);
assert.equal(paginationXml.getElementsByTagNameNS("http://schemas.openxmlformats.org/wordprocessingml/2006/main", "widowControl").length, 1);

const primary = { coverageRanges: [[65, 66]] };
const fallback = { coverageRanges: [[0x4e2d, 0x4e2d]] };
const segmented = test.segmentText("A中▪B", primary, fallback);
assert.deepEqual(JSON.parse(JSON.stringify(segmented.segments)), [
  { kind: "primary", text: "A" },
  { kind: "fallback", text: "中" },
  { kind: "unavailable", text: "▪" },
  { kind: "primary", text: "B" }
]);
assert.deepEqual(Array.from(segmented.missing), ["▪"]);

const input = Uint8Array.from({ length: 40 }, (_, index) => index);
const output = test.obfuscateFont(input, "00112233-4455-6677-8899-aabbccddeeff");
assert.notDeepEqual(Array.from(output.slice(0, 32)), Array.from(input.slice(0, 32)));
assert.deepEqual(Array.from(output.slice(32)), Array.from(input.slice(32)));

// Simulate a file:// office-network browser where Web Crypto and
// File.arrayBuffer are unavailable.  The pure-JS digest and FileReader path
// must still allow the embedded font bundle to be validated and loaded.
const legacyWindow = {};
class LegacyFileReader {
  readAsArrayBuffer(file) { this.result = file.payload; this.onload(); }
}
const legacyContext = vm.createContext({ window: legacyWindow, globalThis: legacyWindow, DOMParser, XMLSerializer, JSZip, Blob, ArrayBuffer, Uint8Array, TextEncoder, TextDecoder, atob, btoa, console, Set, Promise, FileReader: LegacyFileReader });
vm.runInContext(fs.readFileSync(new URL("../src/engine.js", import.meta.url), "utf8"), legacyContext);
const legacyTest = legacyWindow.GongwenEngine._test;
const legacyFontBytes = await legacyTest.loadFontBytes({ family: "Legacy Test", base64: "YWJj", sha256: "ba7816bf8f01cfea414140de5dae2223b00361a396177a9cb410ff61f20015ad" });
assert.deepEqual(Array.from(legacyFontBytes), [97, 98, 99]);
const legacyFileBuffer = await legacyTest.fileToArrayBuffer({ payload: Uint8Array.from([1, 2, 3]).buffer });
assert.deepEqual(Array.from(new Uint8Array(legacyFileBuffer)), [1, 2, 3]);

console.log("static web engine tests passed");
