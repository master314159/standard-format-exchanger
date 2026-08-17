(function (global) {
  "use strict";

  var W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  var R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  var REL = "http://schemas.openxmlformats.org/package/2006/relationships";
  var CT = "http://schemas.openxmlformats.org/package/2006/content-types";
  var XML = "http://www.w3.org/XML/1998/namespace";
  var FONT_REL = R + "/font";
  var FONT_TABLE_REL = R + "/fontTable";
  var FONT_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.obfuscatedFont";
  var MAX_SOURCE = 100 * 1024 * 1024;
  var MAX_EXPANDED = 500 * 1024 * 1024;
  var MAX_ENTRIES = 5000;

  var GBT_PROFILE = {
    title: { familyRole: "title", size: 22, align: "center", first: 0, line: 35, bold: false },
    subtitle: { familyRole: "body", size: 16, align: "center", first: 0, line: 28.95, bold: false },
    recipient: { familyRole: "body", size: 16, align: "left", first: 0, line: 28.95, bold: null },
    body: { familyRole: "body", size: 16, align: "both", first: 2, line: 28.95, bold: null },
    heading_1: { familyRole: "hei", size: 16, align: "left", first: 0, line: 28.95, bold: false },
    heading_2: { familyRole: "kai", size: 16, align: "left", first: 0, line: 28.95, bold: false },
    heading_3: { familyRole: "body", size: 16, align: "left", first: 0, line: 28.95, bold: true },
    heading_4: { familyRole: "body", size: 16, align: "left", first: 0, line: 28.95, bold: true },
    attachment: { familyRole: "body", size: 16, align: "left", first: 0, line: 28.95, bold: null },
    signature: { familyRole: "body", size: 16, align: "right", first: 0, line: 28.95, bold: null },
    date: { familyRole: "body", size: 16, align: "right", first: 0, line: 28.95, bold: null },
    other: { familyRole: "body", size: 16, align: "both", first: 0, line: 28.95, bold: null }
  };
  var PROFILE = {
    title: { familyRole: "title", size: 22, align: "center", first: 0, line: 30, bold: false },
    subtitle: { familyRole: "kai", size: 16, align: "center", first: 0, line: 30, bold: false },
    recipient: { familyRole: "body", size: 16, align: "left", first: 0, line: 30, bold: null },
    body: { familyRole: "body", size: 16, align: "both", first: 2, line: 30, bold: null },
    heading_1: { familyRole: "hei", size: 16, align: "left", first: 2, line: 30, bold: false },
    heading_2: { familyRole: "kai", size: 16, align: "left", first: 2, line: 30, bold: false },
    heading_3: { familyRole: "body", size: 16, align: "left", first: 2, line: 30, bold: false },
    heading_4: { familyRole: "body", size: 16, align: "left", first: 2, line: 30, bold: false },
    attachment: { familyRole: "body", size: 16, align: "left", first: 0, line: 30, bold: null },
    signature: { familyRole: "body", size: 16, align: "center", first: 0, line: 30, bold: null },
    date: { familyRole: "body", size: 16, align: "center", first: 0, line: 30, bold: null },
    other: { familyRole: "body", size: 16, align: "left", first: 0, line: 30, bold: null }
  };
  var BUILTIN_PROFILES = {
    network_college: {
      id: "network_college",
      name: "网络学院文本材料格式规范（默认）",
      page: { top: 1440, bottom: 1440, left: 1440, right: 1440, linePitch: 600 },
      rules: PROFILE
    },
    gbt9704: {
      id: "gbt9704",
      name: "GB/T 9704-2012—内置授权字体版",
      page: { top: 2098, bottom: 1984, left: 1587, right: 1474, linePitch: 579 },
      rules: GBT_PROFILE
    },
    academic: {
      id: "academic",
      name: "学术论文常用格式（离线字体版）",
      page: { top: 1417, bottom: 1417, left: 1417, right: 1417, linePitch: 480 },
      rules: {
        title: { familyRole: "hei", size: 18, align: "center", first: 0, line: 30, bold: true },
        subtitle: { familyRole: "fallback", size: 12, align: "center", first: 0, line: 24, bold: false },
        recipient: { familyRole: "fallback", size: 12, align: "left", first: 0, line: 24, bold: null },
        body: { familyRole: "fallback", size: 12, align: "both", first: 2, line: 24, bold: null },
        heading_1: { familyRole: "hei", size: 15, align: "left", first: 0, line: 26, bold: true },
        heading_2: { familyRole: "hei", size: 14, align: "left", first: 0, line: 25, bold: true },
        heading_3: { familyRole: "hei", size: 12, align: "left", first: 0, line: 24, bold: false },
        heading_4: { familyRole: "fallback", size: 12, align: "left", first: 0, line: 24, bold: false },
        attachment: { familyRole: "fallback", size: 12, align: "left", first: 0, line: 24, bold: null },
        signature: { familyRole: "fallback", size: 12, align: "right", first: 0, line: 24, bold: null },
        date: { familyRole: "fallback", size: 12, align: "right", first: 0, line: 24, bold: null },
        other: { familyRole: "fallback", size: 12, align: "left", first: 0, line: 24, bold: null }
      }
    },
    legal: {
      id: "legal",
      name: "法律文书常用格式（离线字体版）",
      page: { top: 1701, bottom: 1417, left: 1701, right: 1417, linePitch: 520 },
      rules: {
        title: { familyRole: "fallback", size: 22, align: "center", first: 0, line: 32, bold: true },
        subtitle: { familyRole: "fallback", size: 14, align: "center", first: 0, line: 26, bold: false },
        recipient: { familyRole: "fallback", size: 14, align: "left", first: 0, line: 26, bold: null },
        body: { familyRole: "fallback", size: 14, align: "both", first: 2, line: 26, bold: null },
        heading_1: { familyRole: "hei", size: 14, align: "left", first: 0, line: 26, bold: false },
        heading_2: { familyRole: "hei", size: 14, align: "left", first: 0, line: 26, bold: false },
        heading_3: { familyRole: "fallback", size: 14, align: "left", first: 0, line: 26, bold: false },
        heading_4: { familyRole: "fallback", size: 14, align: "left", first: 0, line: 26, bold: false },
        attachment: { familyRole: "fallback", size: 14, align: "left", first: 0, line: 26, bold: null },
        signature: { familyRole: "fallback", size: 14, align: "right", first: 0, line: 26, bold: null },
        date: { familyRole: "fallback", size: 14, align: "right", first: 0, line: 26, bold: null },
        other: { familyRole: "fallback", size: 14, align: "left", first: 0, line: 26, bold: null }
      }
    }
  };
  var OUTLINE_LEVELS = { heading_1: 0, heading_2: 1, heading_3: 2, heading_4: 3 };
  var ROLE_STYLE_IDS = {
    title: "GWFTitle", subtitle: "GWFSubtitle", recipient: "GWFRecipient", body: "GWFBody",
    heading_1: "Heading1", heading_2: "Heading2", heading_3: "Heading3", heading_4: "Heading4",
    attachment: "GWFAttachment", signature: "GWFSignature", date: "GWFDate", other: "GWFOther"
  };

  function cloneProfile(profile) {
    return JSON.parse(JSON.stringify(profile));
  }

  function normalizedFontNames(value) {
    var raw = String(value || "").toLowerCase().replace(/[\s_\-]+/g, "");
    var values = {};
    function add(name) { if (name) values[name] = true; }
    add(raw);
    add(raw.replace(/仿宋/g, "fangsong").replace(/楷体/g, "kaiti").replace(/黑体/g, "heiti").replace(/小标宋/g, "xiaobiaosong"));
    if (raw === "黑体" || raw === "simhei" || raw === "heiti") {
      add("黑体"); add("simhei"); add("heiti");
    }
    return values;
  }

  function exactTemplateFontRole(requestedFamily, fonts) {
    if (!requestedFamily) return "";
    var requested = normalizedFontNames(requestedFamily);
    var keys = Object.keys(fonts || {});
    for (var index = 0; index < keys.length; index += 1) {
      var key = keys[index], font = fonts[key];
      var candidates = [font.family, font.displayFamily].concat(font.aliases || []);
      for (var candidateIndex = 0; candidateIndex < candidates.length; candidateIndex += 1) {
        var normalized = normalizedFontNames(candidates[candidateIndex]);
        var names = Object.keys(normalized);
        for (var nameIndex = 0; nameIndex < names.length; nameIndex += 1) {
          if (requested[names[nameIndex]]) return key;
        }
      }
    }
    return "";
  }

  function templateRole(text) {
    var value = String(text || "").replace(/\s+/g, "");
    var patterns = [
      ["heading_1", /(?:一级|一层|第一层)标题/],
      ["heading_2", /(?:二级|二层|第二层)标题/],
      ["heading_3", /(?:三级|三层|第三层)标题/],
      ["heading_4", /(?:四级|四层|第四层)标题/],
      ["recipient", /主送机关/],
      ["attachment", /附件(?:说明|格式)/],
      ["signature", /(?:发文机关)?署名/],
      ["date", /(?:成文)?日期/],
      ["title", /(?:公文|文件|文章)?标题/],
      ["body", /正文(?:内容|文字|格式|段落)?/]
    ];
    for (var index = 0; index < patterns.length; index += 1) {
      if (patterns[index][1].test(value)) return patterns[index][0];
    }
    return "";
  }

  function parseTemplateSize(text) {
    var match = String(text || "").match(/(\d+(?:\.\d+)?)\s*(?:磅|pt)/i);
    if (match) return Number(match[1]);
    var sizes = [["初号",42],["小初",36],["一号",26],["小一",24],["二号",22],["小二",18],["三号",16],["3号",16],["小三",15],["四号",14],["4号",14],["小四",12],["五号",10.5],["5号",10.5],["小五",9]];
    for (var index = 0; index < sizes.length; index += 1) if (String(text || "").indexOf(sizes[index][0]) >= 0) return sizes[index][1];
    return null;
  }

  function templateRunFormat(paragraph) {
    var runs = directChildren(paragraph, "r").filter(function (run) { return visibleText(run).trim(); });
    runs.sort(function (left, right) { return visibleText(right).replace(/\s+/g, "").length - visibleText(left).replace(/\s+/g, "").length; });
    var run = runs.length ? runs[0] : null;
    var rPr = run ? directChild(run, "rPr") : null;
    var family = "", size = null, bold = null;
    if (rPr) {
      var rFonts = directChild(rPr, "rFonts");
      if (rFonts) family = getW(rFonts, "eastAsia") || getW(rFonts, "ascii") || getW(rFonts, "hAnsi") || getW(rFonts, "cs");
      var sz = directChild(rPr, "sz");
      if (sz && getW(sz, "val")) size = Number(getW(sz, "val")) / 2;
      var b = directChild(rPr, "b");
      if (b) {
        var bValue = String(getW(b, "val") || "true").toLowerCase();
        bold = bValue !== "0" && bValue !== "false" && bValue !== "off" && bValue !== "no";
      }
    }
    return { family: family, size: size, bold: bold };
  }

  function templateParagraphRule(paragraph, baseRule) {
    var rule = JSON.parse(JSON.stringify(baseRule));
    var text = visibleText(paragraph);
    var run = templateRunFormat(paragraph);
    if (run.size != null && run.size >= 5 && run.size <= 72) rule.size = run.size;
    else {
      var describedSize = parseTemplateSize(text);
      if (describedSize != null) rule.size = describedSize;
    }
    if (run.bold != null) rule.bold = run.bold;
    var pPr = directChild(paragraph, "pPr");
    if (pPr) {
      var jc = directChild(pPr, "jc");
      if (jc) {
        var align = getW(jc, "val");
        if (align === "both" || align === "distribute") rule.align = "both";
        else if (align === "left" || align === "center" || align === "right") rule.align = align;
      }
      var ind = directChild(pPr, "ind");
      if (ind && rule.size) {
        if (getW(ind, "firstLineChars")) rule.first = Number(getW(ind, "firstLineChars")) / 100;
        else if (getW(ind, "firstLine")) rule.first = (Number(getW(ind, "firstLine")) / 20 / rule.size);
      }
      var spacing = directChild(pPr, "spacing");
      if (spacing && getW(spacing, "line")) {
        var lineRule = getW(spacing, "lineRule") || "auto";
        rule.line = lineRule === "exact" || lineRule === "atLeast" ? Number(getW(spacing, "line")) / 20 : Number(getW(spacing, "line")) / 240 * rule.size;
      }
    }
    rule.requestedFamily = run.family;
    return rule;
  }

  function parseXml(text) {
    var doc = new DOMParser().parseFromString(text, "application/xml");
    var errors = doc.getElementsByTagName("parsererror");
    if (errors.length) throw new Error("XML 结构损坏，无法安全解析");
    return doc;
  }

  function serializeXml(doc) {
    var body = new XMLSerializer().serializeToString(doc);
    return body.indexOf("<?xml") === 0 ? body : "<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>" + body;
  }

  function directChildren(element, localName) {
    var result = [];
    for (var node = element.firstChild; node; node = node.nextSibling) {
      if (node.nodeType === 1 && (!localName || node.localName === localName)) result.push(node);
    }
    return result;
  }

  function directChild(element, localName) {
    var children = directChildren(element, localName);
    return children.length ? children[0] : null;
  }

  function createW(doc, localName) {
    return doc.createElementNS(W, "w:" + localName);
  }

  function ensureDirect(element, localName, first) {
    var found = directChild(element, localName);
    if (found) return found;
    found = createW(element.ownerDocument, localName);
    if (first && element.firstChild) element.insertBefore(found, element.firstChild);
    else element.appendChild(found);
    return found;
  }

  function setW(element, name, value) {
    element.setAttributeNS(W, "w:" + name, String(value));
  }

  function getW(element, name) {
    return element.getAttributeNS(W, name) || element.getAttribute("w:" + name) || "";
  }

  function removeDirect(element, localName) {
    directChildren(element, localName).forEach(function (node) { element.removeChild(node); });
  }

  function removeW(element, name) {
    element.removeAttributeNS(W, name);
    element.removeAttribute("w:" + name);
  }

  function numberIdFromPPr(pPr) {
    if (!pPr) return "";
    var numPr = directChild(pPr, "numPr");
    var numId = numPr && directChild(numPr, "numId");
    var value = numId && getW(numId, "val");
    return value && Number(value) > 0 ? String(Number(value)) : "";
  }

  function numberInfoFromPPr(pPr) {
    if (!pPr) return null;
    var numPr = directChild(pPr, "numPr");
    var numId = numPr && directChild(numPr, "numId");
    var value = numId && getW(numId, "val");
    if (!value || Number(value) <= 0) return null;
    var ilvl = numPr && directChild(numPr, "ilvl");
    return { numId: String(Number(value)), ilvl: Math.max(0, Number(ilvl && getW(ilvl, "val")) || 0) };
  }

  function styleNumberingInfoMap(stylesXml) {
    var raw = {}, resolved = {};
    if (!stylesXml) return resolved;
    var styles = stylesXml.getElementsByTagNameNS(W, "style");
    for (var index = 0; index < styles.length; index += 1) {
      var style = styles[index], basedOn = directChild(style, "basedOn");
      raw[getW(style, "styleId")] = {
        direct: numberInfoFromPPr(directChild(style, "pPr")),
        parent: basedOn ? getW(basedOn, "val") : ""
      };
    }
    function resolve(styleId, seen) {
      if (!styleId) return null;
      if (Object.prototype.hasOwnProperty.call(resolved, styleId)) return resolved[styleId];
      seen = seen || {};
      if (seen[styleId]) return null;
      seen[styleId] = true;
      var item = raw[styleId] || {};
      var value = item.direct || resolve(item.parent, seen);
      resolved[styleId] = value || null;
      return value || null;
    }
    Object.keys(raw).forEach(function (styleId) { resolve(styleId, {}); });
    return resolved;
  }

  function effectiveNumberInfo(paragraph, styleNumbers) {
    var pPr = directChild(paragraph, "pPr");
    var direct = numberInfoFromPPr(pPr);
    if (direct) return direct;
    var style = pPr && directChild(pPr, "pStyle");
    return style ? (styleNumbers[getW(style, "val")] || null) : null;
  }

  function manualHeadingPrefix(text) {
    return /^(?:[一二三四五六七八九十百]+[、．.]|[（(][一二三四五六七八九十百0-9]+[）)]|\d{1,3}(?:[.．、]|\s+)|\d{1,3}(?:\.\d{1,3}){1,3}(?:[.．、]|\s+|(?=[^\d.]))|第[一二三四五六七八九十百零〇0-9]+(?:章|节|部分|篇))\s*/.test(String(text || "").trim());
  }

  function automaticNumberingRoleMap(numberingXml, stylesXml, paragraphs) {
    var result = new Map();
    if (!numberingXml) return result;
    var root = numberingXml.documentElement, abstractById = {}, descriptions = {};
    directChildren(root, "abstractNum").forEach(function (node) { abstractById[getW(node, "abstractNumId")] = node; });
    directChildren(root, "num").forEach(function (num) {
      var ref = directChild(num, "abstractNumId"), abstract = ref && abstractById[getW(ref, "val")];
      if (!abstract) return;
      var levels = {};
      directChildren(abstract, "lvl").forEach(function (level) { levels[Number(getW(level, "ilvl")) || 0] = level; });
      directChildren(num, "lvlOverride").forEach(function (override) {
        var level = directChild(override, "lvl");
        if (level) levels[Number(getW(override, "ilvl")) || 0] = level;
      });
      Object.keys(levels).forEach(function (levelIndex) {
        var level = levels[levelIndex], levelText = directChild(level, "lvlText"), numFmt = directChild(level, "numFmt");
        descriptions[getW(num, "numId") + ":" + levelIndex] = {
          pattern: levelText ? getW(levelText, "val") : "",
          format: numFmt ? getW(numFmt, "val") : ""
        };
      });
    });
    var styleNumbers = styleNumberingInfoMap(stylesXml);
    (paragraphs || []).forEach(function (item) {
      var text = item.text.trim();
      if (manualHeadingPrefix(text)) return;
      var info = effectiveNumberInfo(item.element, styleNumbers);
      var description = info && descriptions[info.numId + ":" + info.ilvl];
      if (!description) return;
      var compact = text.replace(/\s+/g, ""), pattern = description.pattern.replace(/\s+/g, ""), role = "";
      if (!compact || compact.length > 80 || /[。！？；;]/.test(text)) return;
      if (/第%\d+(?:章|部分|篇)/.test(pattern)) role = "heading_1";
      else if (/第%\d+节/.test(pattern)) role = "heading_2";
      else if (/^[（(]%\d+[）)]/.test(pattern)) role = description.format === "decimal" ? "heading_4" : "heading_2";
      else if (/^%\d+[、．.]/.test(pattern) && /^(?:chineseCounting|chineseCountingThousand|chineseLegalSimplified|ideographTraditional)$/.test(description.format)) role = "heading_1";
      else if (/^%\d+[、．.]/.test(pattern) && compact.length <= 30 && !/[：:，,、]/.test(compact)) role = "heading_3";
      if (role) result.set(item.element, { role: role, pattern: description.pattern, confidence: 0.96 });
    });
    return result;
  }

  function styleNumberingMap(stylesXml) {
    var raw = {}, resolved = {};
    if (!stylesXml) return resolved;
    var styles = stylesXml.getElementsByTagNameNS(W, "style");
    for (var index = 0; index < styles.length; index += 1) {
      var style = styles[index];
      var basedOn = directChild(style, "basedOn");
      raw[getW(style, "styleId")] = {
        direct: numberIdFromPPr(directChild(style, "pPr")),
        parent: basedOn ? getW(basedOn, "val") : ""
      };
    }
    function resolve(styleId, seen) {
      if (!styleId) return "";
      if (Object.prototype.hasOwnProperty.call(resolved, styleId)) return resolved[styleId];
      seen = seen || {};
      if (seen[styleId]) return "";
      seen[styleId] = true;
      var item = raw[styleId] || {};
      var value = item.direct || resolve(item.parent, seen);
      resolved[styleId] = value;
      return value;
    }
    Object.keys(raw).forEach(function (styleId) { resolve(styleId, {}); });
    return resolved;
  }

  function effectiveNumberId(paragraph, styleNumbers) {
    var pPr = directChild(paragraph, "pPr");
    var direct = numberIdFromPPr(pPr);
    if (direct) return direct;
    var style = pPr && directChild(pPr, "pStyle");
    return style ? (styleNumbers[getW(style, "val")] || "") : "";
  }

  function normalizeNumberingLevelSpacing(level) {
    var suffix = directChild(level, "suff");
    if (!suffix) {
      suffix = createW(level.ownerDocument, "suff");
      var levelText = directChild(level, "lvlText");
      if (levelText) level.insertBefore(suffix, levelText);
      else level.appendChild(suffix);
    }
    setW(suffix, "val", "space");
    var pPr = directChild(level, "pPr");
    if (!pPr) return;
    removeDirect(pPr, "tabs");
    var indent = directChild(pPr, "ind");
    if (!indent) return;
    ["firstLine", "hanging", "firstLineChars", "hangingChars", "left", "start", "right", "end", "leftChars", "rightChars"].forEach(function (name) {
      removeW(indent, name);
    });
    if (!indent.attributes.length && !indent.childNodes.length) pPr.removeChild(indent);
  }

  function setWordCompatibleNumberedIndent(paragraph, rule) {
    var pPr = ensureDirect(paragraph, "pPr", true);
    removeDirect(pPr, "ind");
    var indent = createW(paragraph.ownerDocument, "ind");
    var twipsPerCharacter = Math.max(1, Math.round(Number(rule.size || 0) * 20));
    setW(indent, "left", Math.round(Number(rule.left || 0) * twipsPerCharacter));
    setW(indent, "firstLine", Math.round(Number(rule.first || 0) * twipsPerCharacter));
    if (rule.right) setW(indent, "right", Math.round(Number(rule.right) * twipsPerCharacter));
    pPr.appendChild(indent);
  }

  function normalizeAutomaticNumberingSpacing(numberingXml, stylesXml, storyRoots, formattedParagraphs, findings, paragraphRules) {
    if (!formattedParagraphs.length) return;
    var target = new Set(formattedParagraphs);
    var styleNumbers = styleNumberingMap(stylesXml);
    var usage = {};
    (storyRoots || []).forEach(function (root) {
      var paragraphs = root.getElementsByTagNameNS(W, "p");
      for (var index = 0; index < paragraphs.length; index += 1) {
        var numId = effectiveNumberId(paragraphs[index], styleNumbers);
        if (numId) (usage[numId] || (usage[numId] = [])).push(paragraphs[index]);
      }
    });
    var targetNumbers = {};
    formattedParagraphs.forEach(function (paragraph) {
      var numId = effectiveNumberId(paragraph, styleNumbers);
      if (numId) {
        targetNumbers[numId] = true;
        var rule = paragraphRules && paragraphRules.get(paragraph);
        if (rule) {
          setWordCompatibleNumberedIndent(paragraph, rule);
          findings.push(finding("info", "automatic_number_word_indent_applied", "自动编号已写入 Word/WPS 兼容的物理首行缩进；换行后回到正文左边界", "文档", visibleText(paragraph), true));
        }
      }
    });
    if (!Object.keys(targetNumbers).length) return;
    if (!numberingXml) {
      findings.push(finding("warning", "automatic_number_spacing_preserved_missing_definition", "检测到自动编号，但文档缺少可安全读取的编号定义；编号间距保持原样，其余内容继续处理", "文档"));
      return;
    }
    var root = numberingXml.documentElement;
    var abstractById = {}, numById = {}, maximumAbstractId = 0;
    directChildren(root, "abstractNum").forEach(function (element) {
      var value = getW(element, "abstractNumId");
      abstractById[value] = element;
      maximumAbstractId = Math.max(maximumAbstractId, Number(value) || 0);
    });
    directChildren(root, "num").forEach(function (element) { numById[getW(element, "numId")] = element; });

    Object.keys(targetNumbers).sort(function (a, b) { return Number(a) - Number(b); }).forEach(function (numId) {
      var usedBy = usage[numId] || [];
      if (!usedBy.length || usedBy.some(function (paragraph) { return !target.has(paragraph); })) {
        findings.push(finding("warning", "automatic_number_spacing_preserved_shared", "自动编号与未处理或受保护内容共用同一编号定义；为避免影响表格、页眉页脚或复杂内容，编号间距保持原样", "文档", "编号 " + numId));
        return;
      }
      var num = numById[numId];
      var abstractRef = num && directChild(num, "abstractNumId");
      var abstract = abstractRef && abstractById[getW(abstractRef, "val")];
      if (!num || !abstract) {
        findings.push(finding("warning", "automatic_number_spacing_preserved_missing_definition", "自动编号定义不完整，编号间距保持原样，其余内容继续处理", "文档", "编号 " + numId));
        return;
      }
      maximumAbstractId += 1;
      var clone = abstract.cloneNode(true);
      setW(clone, "abstractNumId", maximumAbstractId);
      var levels = clone.getElementsByTagNameNS(W, "lvl");
      for (var levelIndex = 0; levelIndex < levels.length; levelIndex += 1) normalizeNumberingLevelSpacing(levels[levelIndex]);
      var firstNum = directChild(root, "num");
      if (firstNum) root.insertBefore(clone, firstNum);
      else root.appendChild(clone);
      setW(abstractRef, "val", maximumAbstractId);
      var overrides = directChildren(num, "lvlOverride");
      overrides.forEach(function (override) {
        var overrideLevel = directChild(override, "lvl");
        if (overrideLevel) normalizeNumberingLevelSpacing(overrideLevel);
      });
      findings.push(finding("info", "automatic_number_spacing_normalized", "自动编号与后文之间已统一为一个正常空格，并清除造成大段空白的编号制表位和悬挂缩进", "文档", "编号 " + numId, true));
    });
  }

  function hasAncestor(node, localName, stop) {
    for (var current = node.parentNode; current && current !== stop; current = current.parentNode) {
      if (current.nodeType === 1 && current.localName === localName) return true;
    }
    return false;
  }

  function visibleText(element) {
    var values = [];
    var nodes = element.getElementsByTagNameNS(W, "t");
    for (var i = 0; i < nodes.length; i += 1) {
      if (!hasAncestor(nodes[i], "del", element) && !hasAncestor(nodes[i], "moveFrom", element)) {
        values.push(nodes[i].textContent || "");
      }
    }
    return values.join("");
  }

  function excerpt(value, limit) {
    value = String(value || "").replace(/\s+/g, " ").trim();
    limit = limit || 42;
    return value.length > limit ? value.slice(0, limit) + "…" : value;
  }

  function escapeHtml(value) {
    return String(value == null ? "" : value)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
  }

  function bytesToHex(bytes) {
    return Array.prototype.map.call(bytes, function (item) {
      var value = item.toString(16);
      return value.length < 2 ? "0" + value : value;
    }).join("");
  }

  function sha256Fallback(buffer) {
    var constants = [
      0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,
      0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,
      0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,
      0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,
      0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,
      0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,
      0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,
      0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2
    ];
    var input = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    var bitLength = input.length * 8;
    var paddedLength = Math.ceil((input.length + 9) / 64) * 64;
    var data = new Uint8Array(paddedLength);
    data.set(input); data[input.length] = 0x80;
    var high = Math.floor(bitLength / 0x100000000), low = bitLength >>> 0;
    for (var lengthIndex = 0; lengthIndex < 4; lengthIndex += 1) {
      data[paddedLength - 8 + lengthIndex] = (high >>> (24 - lengthIndex * 8)) & 255;
      data[paddedLength - 4 + lengthIndex] = (low >>> (24 - lengthIndex * 8)) & 255;
    }
    var hash = [0x6a09e667,0xbb67ae85,0x3c6ef372,0xa54ff53a,0x510e527f,0x9b05688c,0x1f83d9ab,0x5be0cd19];
    var words = new Uint32Array(64);
    function rotate(value, count) { return (value >>> count) | (value << (32 - count)); }
    for (var offset = 0; offset < data.length; offset += 64) {
      for (var index = 0; index < 16; index += 1) {
        var position = offset + index * 4;
        words[index] = ((data[position] << 24) | (data[position + 1] << 16) | (data[position + 2] << 8) | data[position + 3]) >>> 0;
      }
      for (var wordIndex = 16; wordIndex < 64; wordIndex += 1) {
        var s0 = rotate(words[wordIndex - 15], 7) ^ rotate(words[wordIndex - 15], 18) ^ (words[wordIndex - 15] >>> 3);
        var s1 = rotate(words[wordIndex - 2], 17) ^ rotate(words[wordIndex - 2], 19) ^ (words[wordIndex - 2] >>> 10);
        words[wordIndex] = (words[wordIndex - 16] + s0 + words[wordIndex - 7] + s1) >>> 0;
      }
      var a=hash[0],b=hash[1],c=hash[2],d=hash[3],e=hash[4],f=hash[5],g=hash[6],h=hash[7];
      for (var round = 0; round < 64; round += 1) {
        var upper1 = rotate(e,6) ^ rotate(e,11) ^ rotate(e,25);
        var choice = (e & f) ^ ((~e) & g);
        var temp1 = (h + upper1 + choice + constants[round] + words[round]) >>> 0;
        var upper0 = rotate(a,2) ^ rotate(a,13) ^ rotate(a,22);
        var majority = (a & b) ^ (a & c) ^ (b & c);
        var temp2 = (upper0 + majority) >>> 0;
        h=g;g=f;f=e;e=(d+temp1)>>>0;d=c;c=b;b=a;a=(temp1+temp2)>>>0;
      }
      hash[0]=(hash[0]+a)>>>0;hash[1]=(hash[1]+b)>>>0;hash[2]=(hash[2]+c)>>>0;hash[3]=(hash[3]+d)>>>0;
      hash[4]=(hash[4]+e)>>>0;hash[5]=(hash[5]+f)>>>0;hash[6]=(hash[6]+g)>>>0;hash[7]=(hash[7]+h)>>>0;
    }
    var output = new Uint8Array(32);
    for (var hashIndex = 0; hashIndex < hash.length; hashIndex += 1) {
      output[hashIndex*4]=(hash[hashIndex]>>>24)&255;output[hashIndex*4+1]=(hash[hashIndex]>>>16)&255;
      output[hashIndex*4+2]=(hash[hashIndex]>>>8)&255;output[hashIndex*4+3]=hash[hashIndex]&255;
    }
    return bytesToHex(output);
  }

  function sha256(buffer) {
    if (global.crypto && global.crypto.subtle) {
      return global.crypto.subtle.digest("SHA-256", buffer).then(function (digest) {
        return bytesToHex(new Uint8Array(digest));
      }, function () { return sha256Fallback(buffer); });
    }
    return Promise.resolve(sha256Fallback(buffer));
  }

  function fileToArrayBuffer(file) {
    if (file && typeof file.arrayBuffer === "function") return file.arrayBuffer();
    return new Promise(function (resolve, reject) {
      if (typeof FileReader === "undefined") { reject(new Error("当前浏览器不支持读取本地文件")); return; }
      var reader = new FileReader();
      reader.onload = function () { resolve(reader.result); };
      reader.onerror = function () { reject(new Error("读取本地文件失败")); };
      reader.readAsArrayBuffer(file);
    });
  }

  function fileStem(name) {
    return name.replace(/\.docx$/i, "");
  }

  function finding(severity, code, message, location, sample, applied) {
    return { severity: severity, code: code, message: message, location: location || "文档", excerpt: excerpt(sample), applied: !!applied };
  }

  function detectDocumentType(name, paragraphs) {
    var sample = (name + " " + paragraphs.slice(0, 6).map(function (p) { return p.text; }).join(" ")).replace(/\s+/g, "");
    var types = ["通知", "请示", "报告", "函", "纪要"];
    for (var i = 0; i < types.length; i += 1) {
      if (sample.indexOf(types[i]) >= 0) return { type: types[i], confidence: 0.94 };
    }
    return { type: "通用材料", confidence: 0.72 };
  }

  function existingOutlineRole(paragraph) {
    if (!paragraph) return "";
    var pPr = directChildren(paragraph, "pPr")[0];
    if (pPr) {
      var outline = directChildren(pPr, "outlineLvl")[0];
      var value = outline ? Number(getW(outline, "val")) : 9;
      if (value >= 0 && value <= 3) return "heading_" + (value + 1);
      var style = directChildren(pPr, "pStyle")[0];
      var styleName = style ? String(getW(style, "val") || "") : "";
      var match = styleName.match(/(?:heading|标题|標題)[ _-]*([1-4])/i);
      if (match) return "heading_" + match[1];
    }
    return "";
  }

  function paragraphCentered(paragraph) {
    var pPr = paragraph && directChild(paragraph, "pPr");
    var jc = pPr && directChild(pPr, "jc");
    return !!(jc && getW(jc, "val") === "center");
  }

  function primaryTitleElement(nonEmpty) {
    if (!nonEmpty || !nonEmpty.length) return null;
    var leadingAttachment = /^附件(?:\s*\d+)?\s*[:：]?/.test(nonEmpty[0].text.trim());
    for (var index = 0; index < Math.min(6, nonEmpty.length); index += 1) {
      var item = nonEmpty[index], value = item.text.trim(), compact = value.replace(/\s+/g, "");
      if (!compact || /^附件(?:\s*\d+)?\s*[:：]?/.test(value)) continue;
      if (index > 2 && !leadingAttachment) break;
      if (paragraphCentered(item.element) && compact.length >= 4 && compact.length <= 100 && !manualHeadingPrefix(value)) return item.element;
    }
    return null;
  }

  function detectRole(text, index, total, paragraph, context) {
    var value = text.trim();
    function headingText(maxLength) { return value.replace(/\s+/g, "").length <= maxLength && !/[。！？；;]/.test(value); }
    function explanatoryBody() {
      var compact = value.replace(/\s+/g, "");
      var numbered = /^\d+(?:[.．、]|\s+)|^[（(]\d+[）)]/.test(value);
      if (/[。！？；;]$/.test(compact)) return compact.length >= 25 || (numbered && /[：:，,、]/.test(compact));
      if (!numbered) return false;
      var punctuation = compact.match(/[，,、]/g) || [];
      if (compact.length >= 45 && punctuation.length >= 2) return true;
      var pieces = compact.split(/[：:]/, 2);
      return pieces.length > 1 && compact.length >= 30 && /(?:需|应|必须|包括|用于|说明|要求|例如|如|等)/.test(pieces[1]);
    }
    if (/^附件(?:\s*\d+)?\s*[:：]?/.test(value)) return { role: "attachment", confidence: 0.98 };
    if (context && context.titleElement === paragraph) return { role: "title", confidence: 0.96 };
    var automaticRole = context && context.automaticRoles && context.automaticRoles.get(paragraph);
    if (automaticRole) return { role: automaticRole.role, confidence: automaticRole.confidence, automaticPattern: automaticRole.pattern };
    var existingRole = existingOutlineRole(paragraph);
    var rejectedExistingOutline = !!(existingRole && (value.replace(/\s+/g, "").length > 100 || explanatoryBody()));
    if (existingRole && !rejectedExistingOutline) return { role: existingRole, confidence: 0.97 };
    if (rejectedExistingOutline) return { role: "body", confidence: 0.9, outlineDowngraded: true };
    if (/^第[一二三四五六七八九十百零〇0-9]+节\s*/.test(value) && headingText(100)) return { role: "heading_2", confidence: 0.95 };
    if (/^第[一二三四五六七八九十百零〇0-9]+(?:章|部分|篇)\s*/.test(value) && headingText(100)) return { role: "heading_1", confidence: 0.95 };
    var decimal = value.match(/^(\d{1,3}(?:\.\d{1,3}){1,3})(?:[.．、]|\s+|(?=[^\d.]))\s*/);
    if (decimal && headingText(100)) {
      var depth = Math.min(4, decimal[1].split(".").length);
      return { role: "heading_" + depth, confidence: 0.96 };
    }
    if (/^[一二三四五六七八九十百]+[、.．]/.test(value) && headingText(80)) return { role: "heading_1", confidence: 0.98 };
    if (/^[（(][一二三四五六七八九十百]+[）)]/.test(value) && headingText(80)) return { role: "heading_2", confidence: 0.98 };
    if (/^\d+(?:[.．、]|\s+)/.test(value) && headingText(80)) return { role: context && context.arabicTop ? "heading_1" : "heading_3", confidence: 0.96 };
    if (/^[（(]\d+[）)]/.test(value) && headingText(60)) return { role: "heading_4", confidence: 0.96 };
    if (/^(?:前言|引言|概述|概况|结语|结论|资料来源|参考资料|附录)$/.test(value)) return { role: "heading_1", confidence: 0.9 };
    if (index === 0 && value.length >= 4 && value.length <= 80) return { role: "title", confidence: 0.9 };
    if (/^(?:\d{4}[年\-/.]\d{1,2}[月\-/.]\d{1,2}日?|[〇○零一二三四五六七八九十]{4}年)/.test(value)) return { role: "date", confidence: 0.95 };
    if (index < 8 && value.length <= 45 && /[:：]$/.test(value)) return { role: "recipient", confidence: 0.9 };
    if (
      index === 1 &&
      value.length >= 4 &&
      value.length <= 80 &&
      context &&
      context.visibleTexts &&
      /[:：]$/.test(context.visibleTexts[index + 1] || "")
    ) return { role: "subtitle", confidence: 0.9 };
    if (index === 1 && value.length >= 4 && value.length <= 80) return { role: "subtitle", confidence: 0.82 };
    if (index >= total - 5 && value.length <= 40 && /(单位|公司|委员会|人民政府|办公室|局|院|中心)$/.test(value)) return { role: "signature", confidence: 0.86 };
    return { role: "body", confidence: 0.88 };
  }

  function normalizeSimpleParagraph(paragraph, role) {
    var runs = directChildren(paragraph, "r");
    if (runs.length !== 1) return null;
    var run = runs[0];
    var allowed = { rPr: true, t: true };
    var children = directChildren(run);
    if (children.some(function (child) { return !allowed[child.localName]; })) return null;
    var textNodes = directChildren(run, "t");
    if (textNodes.length !== 1) return null;
    var oldText = textNodes[0].textContent || "";
    if (/https?:\/\/|\b[\w.+-]+@[\w.-]+\b|[A-Za-z]:\\/.test(oldText)) return null;
    var newText = oldText.replace(/^[ \t\u3000]+/, "");
    var decimal = newText.match(/^(\d{1,3}(?:\.\d{1,3}){1,3})(?:[.．、]|\s+|(?=[^\d.]))\s*/);
    if (role === "heading_1") {
      newText = newText.replace(/^(\d{1,3})(?:[、.．]|\s+)\s*/, function (_all, value) { return chineseNumber(Number(value)) + "、"; });
    }
    if (role === "heading_2" && decimal) newText = "（" + chineseNumber(Number(decimal[1].split(".").pop())) + "）" + newText.slice(decimal[0].length);
    if (role === "heading_3" && decimal) newText = Number(decimal[1].split(".").pop()) + "." + newText.slice(decimal[0].length);
    if (role === "heading_4" && decimal) newText = "（" + Number(decimal[1].split(".").pop()) + "）" + newText.slice(decimal[0].length);
    if (role === "heading_1") newText = newText.replace(/^([一二三四五六七八九十百]+)[.．、]\s*/, "$1、");
    if (role === "heading_2") newText = newText.replace(/^[（(]([一二三四五六七八九十百]+)[）)]\s*/, "（$1）");
    if (role === "heading_3") newText = newText.replace(/^(\d+)[.、．]\s*/, "$1.");
    if (role === "heading_4") newText = newText.replace(/^[（(](\d+)[）)]\s*/, "（$1）");
    if (role === "attachment") newText = newText.replace(/^附件\s*:/, "附件：");
    if (role === "date") newText = newText.replace(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})$/, "$1年$2月$3日");
    if (newText !== oldText) {
      textNodes[0].textContent = newText;
      if (/^\s|\s$/.test(newText)) textNodes[0].setAttributeNS(XML, "xml:space", "preserve");
      return { oldText: oldText, newText: newText };
    }
    return null;
  }

  function chineseNumber(value) {
    var digits = "零一二三四五六七八九";
    if (value < 10) return digits.charAt(value);
    if (value < 100) {
      var tens = Math.floor(value / 10), ones = value % 10;
      return (tens === 1 ? "" : digits.charAt(tens)) + "十" + (ones ? digits.charAt(ones) : "");
    }
    if (value < 1000) {
      var hundreds = Math.floor(value / 100), remainder = value % 100;
      if (!remainder) return digits.charAt(hundreds) + "百";
      if (remainder < 10) return digits.charAt(hundreds) + "百零" + digits.charAt(remainder);
      return digits.charAt(hundreds) + "百" + chineseNumber(remainder);
    }
    return String(value);
  }

  function hasComplexContent(element) {
    var names = ["drawing", "pict", "txbxContent", "fldChar", "instrText", "object", "oleObject", "sdt", "moveFrom", "moveTo"];
    for (var i = 0; i < names.length; i += 1) {
      if (element.getElementsByTagNameNS(W, names[i]).length) return true;
    }
    return false;
  }

  function coverageHas(font, codepoint) {
    var ranges = font.coverageRanges || [];
    var low = 0, high = ranges.length - 1;
    while (low <= high) {
      var middle = (low + high) >> 1;
      var range = ranges[middle];
      if (codepoint < range[0]) high = middle - 1;
      else if (codepoint > range[1]) low = middle + 1;
      else return true;
    }
    return false;
  }

  function stringCharacters(text) {
    var result = [];
    for (var index = 0; index < text.length; index += 1) {
      var first = text.charCodeAt(index);
      if (first >= 0xD800 && first <= 0xDBFF && index + 1 < text.length) {
        var second = text.charCodeAt(index + 1);
        if (second >= 0xDC00 && second <= 0xDFFF) {
          result.push(text.slice(index, index + 2)); index += 1; continue;
        }
      }
      result.push(text.charAt(index));
    }
    return result;
  }

  function characterCodepoint(character) {
    var first = character.charCodeAt(0);
    if (character.length > 1 && first >= 0xD800 && first <= 0xDBFF) {
      return ((first - 0xD800) * 0x400) + (character.charCodeAt(1) - 0xDC00) + 0x10000;
    }
    return first;
  }

  function paddedHex(value, width) {
    var output = value.toString(16).toUpperCase();
    while (output.length < width) output = "0" + output;
    return output;
  }

  function segmentText(text, primary, fallback) {
    var segments = [], missing = [], currentKind = "", currentText = "";
    stringCharacters(text).forEach(function (character) {
      var codepoint = characterCodepoint(character);
      var kind = coverageHas(primary, codepoint) ? "primary" : (coverageHas(fallback, codepoint) ? "fallback" : "unavailable");
      if (kind === "unavailable") missing.push(character);
      if (currentText && kind !== currentKind) {
        segments.push({ kind: currentKind, text: currentText });
        currentText = "";
      }
      currentKind = kind;
      currentText += character;
    });
    if (currentText) segments.push({ kind: currentKind, text: currentText });
    return { segments: segments, missing: missing };
  }

  function setToggle(rPr, name, value) {
    if (value == null) return;
    removeDirect(rPr, name);
    var node = createW(rPr.ownerDocument, name);
    setW(node, "val", value ? "true" : "false");
    rPr.appendChild(node);
  }

  function explicitRunBold(run) {
    var rPr = directChildren(run, "rPr")[0];
    if (!rPr) return false;
    var bold = directChildren(rPr, "b")[0];
    var boldCs = directChildren(rPr, "bCs")[0];
    function enabled(node) {
      if (!node) return false;
      var value = String(getW(node, "val") || "true").toLowerCase();
      return value !== "0" && value !== "false" && value !== "off" && value !== "no";
    }
    // If ordinary and complex-script flags disagree, the ordinary flag is
    // authoritative.  This avoids Word 2003 treating a stale bCs=true as
    // visible bold when the original paragraph was not bold.
    return bold ? enabled(bold) : enabled(boldCs);
  }

  function setRunFont(run, family, sizePt, bold) {
    var rPr = ensureDirect(run, "rPr", true);
    removeDirect(rPr, "rFonts");
    var rFonts = createW(run.ownerDocument, "rFonts");
    ["ascii", "hAnsi", "eastAsia", "cs"].forEach(function (name) { setW(rFonts, name, family); });
    rPr.insertBefore(rFonts, rPr.firstChild);
    ["sz", "szCs"].forEach(function (name) {
      removeDirect(rPr, name);
      var node = createW(run.ownerDocument, name);
      setW(node, "val", Math.round(sizePt * 2));
      rPr.appendChild(node);
    });
    removeDirect(rPr, "color");
    var color = createW(run.ownerDocument, "color");
    setW(color, "val", "000000");
    rPr.appendChild(color);
    setToggle(rPr, "b", bold);
    setToggle(rPr, "bCs", bold);
  }

  function fontName(font) {
    return font.displayFamily || font.family;
  }

  function replaceRunText(run, text) {
    directChildren(run, "t").forEach(function (node) { run.removeChild(node); });
    var node = createW(run.ownerDocument, "t");
    node.textContent = text;
    if (/^\s|\s$/.test(text)) node.setAttributeNS(XML, "xml:space", "preserve");
    run.appendChild(node);
  }

  function formatRuns(paragraph, font, fallback, size, bold, findings, location) {
    var runs = Array.prototype.slice.call(paragraph.getElementsByTagNameNS(W, "r"));
    runs.forEach(function (run) {
      if (hasAncestor(run, "del", paragraph) || hasAncestor(run, "moveFrom", paragraph) || hasAncestor(run, "txbxContent", paragraph)) return;
      var textNodes = directChildren(run, "t");
      var targetBold = bold == null ? explicitRunBold(run) : bold;
      var simple = textNodes.length === 1 && directChildren(run).every(function (node) { return node.localName === "rPr" || node.localName === "t"; });
      var text = textNodes.map(function (node) { return node.textContent || ""; }).join("");
      if (!text) {
        if (!simple) setRunFont(run, fontName(font), size, targetBold);
        return;
      }
      var parts = segmentText(text, font, fallback);
      if (!simple && (parts.segments.length > 1 || parts.missing.length)) {
        findings.push(finding("warning", "complex_run_preserved", "运行中包含域、换行或其他复杂结构，已保留该运行原格式，其余内容继续处理", location, text, false));
        return;
      }
      if (!simple || (parts.segments.length === 1 && parts.segments[0].kind === "primary")) {
        setRunFont(run, fontName(font), size, targetBold);
        return;
      }
      var parent = run.parentNode;
      var reference = run;
      parts.segments.forEach(function (part, index) {
        var target = index === 0 ? run : run.cloneNode(true);
        replaceRunText(target, part.text);
        if (part.kind === "primary") setRunFont(target, fontName(font), size, targetBold);
        else if (part.kind === "fallback") setRunFont(target, fontName(fallback), size, targetBold);
        if (index > 0) {
          if (reference.nextSibling) parent.insertBefore(target, reference.nextSibling);
          else parent.appendChild(target);
          reference = target;
        }
      });
      var fallbackText = parts.segments.filter(function (part) { return part.kind === "fallback"; }).map(function (part) { return part.text; }).join("");
      if (fallbackText) findings.push(finding("warning", "font_fallback", "主字体缺少部分字符，已仅对这些字符使用内置备用字体", location, fallbackText, true));
      if (parts.missing.length) {
        var unique = [];
        parts.missing.forEach(function (character) { if (unique.indexOf(character) < 0) unique.push(character); });
        var labels = unique.map(function (character) { return character + " (U+" + paddedHex(characterCodepoint(character), 4) + ")"; }).join("、");
        findings.push(finding("warning", "font_missing_preserved", "主字体和备用字体均不含部分字符；已仅保留这些字符原格式，其余内容继续处理", location, labels, false));
      }
    });
  }

  function setParagraphFormat(paragraph, rule, alignOverride, lineOverride) {
    var pPr = ensureDirect(paragraph, "pPr", true);
    removeDirect(pPr, "jc");
    var jc = createW(paragraph.ownerDocument, "jc");
    setW(jc, "val", alignOverride || rule.align);
    pPr.appendChild(jc);
    removeDirect(pPr, "spacing");
    var spacing = createW(paragraph.ownerDocument, "spacing");
    setW(spacing, "before", "0"); setW(spacing, "after", "0");
    setW(spacing, "line", Math.round((lineOverride || rule.line) * 20)); setW(spacing, "lineRule", "exact");
    pPr.appendChild(spacing);
    removeDirect(pPr, "ind");
    var ind = createW(paragraph.ownerDocument, "ind");
    if (rule.first) setW(ind, "firstLineChars", Math.round(rule.first * 100));
    pPr.appendChild(ind);
  }

  function findParagraphStyle(stylesXml, styleId) {
    if (!stylesXml) return null;
    var styles = stylesXml.getElementsByTagNameNS(W, "style");
    for (var index = 0; index < styles.length; index += 1) {
      if (getW(styles[index], "type") === "paragraph" && getW(styles[index], "styleId") === styleId) return styles[index];
    }
    return null;
  }

  function ensureDocumentStyles(stylesXml, activeProfile, fonts) {
    var resolved = {};
    if (!stylesXml) return resolved;
    var root = stylesXml.documentElement;
    Object.keys(ROLE_STYLE_IDS).forEach(function (role) {
      var rule = activeProfile[role] || activeProfile.other;
      if (!rule) return;
      var styleId = ROLE_STYLE_IDS[role], style = findParagraphStyle(stylesXml, styleId), created = false;
      if (!style) {
        style = createW(stylesXml, "style");
        setW(style, "type", "paragraph"); setW(style, "styleId", styleId);
        root.appendChild(style); created = true;
      }
      resolved[role] = styleId;
      var name = directChild(style, "name");
      if (!name) { name = createW(stylesXml, "name"); style.insertBefore(name, style.firstChild); }
      if (created) setW(name, "val", Object.prototype.hasOwnProperty.call(OUTLINE_LEVELS, role) ? "标题 " + (OUTLINE_LEVELS[role] + 1) : "GWF " + role);
      var basedOn = ensureDirect(style, "basedOn"); setW(basedOn, "val", "Normal");
      var pPr = ensureDirect(style, "pPr");
      ["numPr", "tabs", "jc", "spacing", "ind", "outlineLvl"].forEach(function (tag) { removeDirect(pPr, tag); });
      var jc = createW(stylesXml, "jc"); setW(jc, "val", rule.align); pPr.appendChild(jc);
      var spacing = createW(stylesXml, "spacing");
      setW(spacing, "before", "0"); setW(spacing, "after", "0"); setW(spacing, "line", Math.round(Number(rule.line || 30) * 20)); setW(spacing, "lineRule", "exact"); pPr.appendChild(spacing);
      var indent = createW(stylesXml, "ind");
      if (rule.first) setW(indent, "firstLineChars", Math.round(Number(rule.first) * 100));
      if (rule.left) setW(indent, "leftChars", Math.round(Number(rule.left) * 100));
      if (rule.right) setW(indent, "rightChars", Math.round(Number(rule.right) * 100));
      pPr.appendChild(indent);
      var outline = createW(stylesXml, "outlineLvl"); setW(outline, "val", Object.prototype.hasOwnProperty.call(OUTLINE_LEVELS, role) ? OUTLINE_LEVELS[role] : 9); pPr.appendChild(outline);
      var rPr = ensureDirect(style, "rPr");
      ["rFonts", "sz", "szCs", "color", "b", "bCs"].forEach(function (tag) { removeDirect(rPr, tag); });
      var font = fonts[rule.familyRole] || fonts.body || fonts.fallback, family = fontName(font);
      var rFonts = createW(stylesXml, "rFonts"); ["ascii", "hAnsi", "eastAsia", "cs"].forEach(function (key) { setW(rFonts, key, family); }); rPr.appendChild(rFonts);
      ["sz", "szCs"].forEach(function (tag) { var size = createW(stylesXml, tag); setW(size, "val", Math.round(Number(rule.size) * 2)); rPr.appendChild(size); });
      var color = createW(stylesXml, "color"); setW(color, "val", "000000"); rPr.appendChild(color);
      ["b", "bCs"].forEach(function (tag) { var bold = createW(stylesXml, tag); setW(bold, "val", rule.bold ? "true" : "false"); rPr.appendChild(bold); });
      ["semiHidden", "hidden", "locked"].forEach(function (tag) { removeDirect(style, tag); });
      if (Object.prototype.hasOwnProperty.call(OUTLINE_LEVELS, role)) {
        ensureDirect(style, "qFormat"); ensureDirect(style, "unhideWhenUsed");
      }
    });
    ["title", "subtitle", "heading_1", "heading_2", "heading_3", "heading_4"].forEach(function (role) {
      var style = findParagraphStyle(stylesXml, resolved[role]);
      if (!style || !resolved.body) return;
      var next = ensureDirect(style, "next"); setW(next, "val", resolved.body);
    });
    return resolved;
  }

  function setParagraphStyle(paragraph, styleId) {
    if (!styleId) return;
    var pPr = ensureDirect(paragraph, "pPr", true);
    removeDirect(pPr, "pStyle");
    var style = createW(paragraph.ownerDocument, "pStyle"); setW(style, "val", styleId);
    pPr.insertBefore(style, pPr.firstChild);
  }

  function preserveSourceNumberingMode(paragraph, text, sourceInfo, findings, location) {
    if (!sourceInfo) return;
    var pPr = ensureDirect(paragraph, "pPr", true), directInfo = numberInfoFromPPr(pPr);
    if (manualHeadingPrefix(text)) {
      removeDirect(pPr, "numPr");
      findings.push(finding("info", "manual_numbering_preserved", "段落已含手工输入的标题序号，已保持为手工编号并隔离旧样式的自动编号，避免重复或部分段落突然自动编号", location, text, true));
      return;
    }
    if (directInfo) return;
    var numPr = createW(paragraph.ownerDocument, "numPr"), ilvl = createW(paragraph.ownerDocument, "ilvl"), numId = createW(paragraph.ownerDocument, "numId");
    setW(ilvl, "val", sourceInfo.ilvl); setW(numId, "val", sourceInfo.numId); numPr.appendChild(ilvl); numPr.appendChild(numId); pPr.insertBefore(numPr, pPr.firstChild);
    findings.push(finding("info", "style_numbering_materialized", "原段落的自动编号来自旧样式；已将编号直接保存在段落中，避免应用新格式后编号丢失", location, text, true));
  }

  function setParagraphBoolean(paragraph, localName, enabled) {
    var pPr = ensureDirect(paragraph, "pPr", true);
    removeDirect(pPr, localName);
    if (enabled) pPr.appendChild(createW(paragraph.ownerDocument, localName));
  }

  function setPaginationControls(paragraph, role) {
    var keepNext = ["title", "subtitle", "recipient", "heading_1", "heading_2", "heading_3", "heading_4", "attachment", "signature"].indexOf(role) >= 0;
    var keepLines = keepNext || role === "date";
    setParagraphBoolean(paragraph, "keepNext", keepNext);
    setParagraphBoolean(paragraph, "keepLines", keepLines);
    setParagraphBoolean(paragraph, "widowControl", true);
  }

  function containsLongTechnicalToken(text) {
    var tokens = String(text || "").match(/(?:https?:\/\/|www\.|[A-Za-z]:\\|\\\\|[\w.+-]+@)\S+|[A-Za-z0-9_./\\:?=&,%+-]{20,}/g) || [];
    var total = 0;
    for (var index = 0; index < tokens.length; index += 1) {
      total += tokens[index].length;
      if (tokens[index].length >= 32) return true;
    }
    return tokens.length >= 2 && total >= 36;
  }

  function setOutlineLevel(paragraph, role) {
    var pPr = ensureDirect(paragraph, "pPr", true);
    removeDirect(pPr, "outlineLvl");
    var outline = createW(paragraph.ownerDocument, "outlineLvl");
    setW(outline, "val", Object.prototype.hasOwnProperty.call(OUTLINE_LEVELS, role) ? OUTLINE_LEVELS[role] : 9);
    pPr.appendChild(outline);
  }

  function formatParagraph(paragraph, role, rule, fonts, findings, location, styleId) {
    var technicalLeft = (role === "body" || role === "other") && rule.align === "both" && containsLongTechnicalToken(visibleText(paragraph));
    setParagraphFormat(paragraph, rule, technicalLeft ? "left" : null);
    setPaginationControls(paragraph, role);
    setOutlineLevel(paragraph, role);
    setParagraphStyle(paragraph, styleId);
    formatRuns(paragraph, fonts[rule.familyRole], fonts.fallback, rule.size, rule.bold, findings, location);
    if (technicalLeft) {
      findings.push(finding("warning", "technical_token_left_aligned", "段落含长网址、邮箱、文件路径或连续英文编号，为避免两端对齐造成异常拉伸，已改为左对齐", location, visibleText(paragraph), true));
    }
  }

  function applyPageGeometry(documentXml, findings, page) {
    if (documentXml.getElementsByTagNameNS("http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing", "anchor").length) {
      findings.push(finding("warning", "page_geometry_preserved", "检测到锚定绘图，为避免红头、印章或浮动对象位移，页面参数保持原样"));
      return;
    }
    var sections = documentXml.getElementsByTagNameNS(W, "sectPr");
    var changed = 0;
    for (var i = 0; i < sections.length; i += 1) {
      var pgSz = ensureDirect(sections[i], "pgSz");
      var width = Number(getW(pgSz, "w") || 0), height = Number(getW(pgSz, "h") || 0);
      if (getW(pgSz, "orient") === "landscape" || (width && height && width > height)) {
        findings.push(finding("warning", "landscape_preserved", "第 " + (i + 1) + " 节为横向页面，页面参数保持原样"));
        continue;
      }
      setW(pgSz, "w", 11906); setW(pgSz, "h", 16838); pgSz.removeAttributeNS(W, "orient");
      var pgMar = ensureDirect(sections[i], "pgMar");
      setW(pgMar, "top", page.top); setW(pgMar, "bottom", page.bottom); setW(pgMar, "left", page.left); setW(pgMar, "right", page.right); setW(pgMar, "gutter", 0);
      var grid = ensureDirect(sections[i], "docGrid");
      setW(grid, "type", "linesAndChars"); setW(grid, "linePitch", page.linePitch); setW(grid, "charSpace", 0);
      changed += 1;
    }
    if (changed) findings.push(finding("info", "page_geometry", "已对 " + changed + " 个纵向节应用所选模板的 A4 页面参数", "文档", "", true));
  }

  function tableRows(table) { return directChildren(table, "tr"); }
  function rowCells(row) { return directChildren(row, "tc"); }

  function tableIsComplex(table) {
    if (table.getElementsByTagNameNS(W, "tbl").length > 0) return true;
    return hasComplexContent(table) || ["ins", "del", "commentRangeStart", "commentReference"].some(function (name) {
      return table.getElementsByTagNameNS(W, name).length > 0;
    });
  }

  function shortCell(text) {
    var compact = text.replace(/\s+/g, "");
    return /^[+\-]?[0-9０-９][0-9０-９.,，％%/：:年月日时分秒—-]*$/.test(compact) || (compact.length > 0 && compact.length <= 12 && !/[。；;！？!?]/.test(compact));
  }

  function tableHasHeaderRow(table, rows) {
    if (!rows.length) return false;
    var first = rows[0], trPr = directChild(first, "trPr"), marker = trPr && directChild(trPr, "tblHeader");
    if (marker && !/^(?:0|false|off)$/i.test(getW(marker, "val") || "true")) return true;
    var cells = rowCells(first), nonempty = cells.filter(function (cell) { return visibleText(cell).replace(/\s+/g, ""); });
    if (!nonempty.length) return false;
    var filledRatio = nonempty.length / Math.max(1, cells.length), explicit = 0;
    nonempty.forEach(function (cell) {
      var tcPr = directChild(cell, "tcPr"), shading = tcPr && directChild(tcPr, "shd"), fill = shading ? String(getW(shading, "fill") || "").toUpperCase() : "";
      var runs = Array.prototype.slice.call(cell.getElementsByTagNameNS(W, "r")).filter(function (run) { return visibleText(run).trim(); });
      if ((fill && fill !== "AUTO" && fill !== "FFFFFF") || (runs.length && runs.every(explicitRunBold))) explicit += 1;
    });
    if (filledRatio >= 0.75 && explicit >= Math.max(1, Math.ceil(nonempty.length / 2))) return true;
    return rows.length >= 2 && nonempty.length >= 2 && filledRatio >= 0.75 && nonempty.every(function (cell) { return visibleText(cell).replace(/\s+/g, "").length <= 24; });
  }

  function clearTableRunEmphasis(paragraph) {
    var runs = paragraph.getElementsByTagNameNS(W, "r");
    for (var index = 0; index < runs.length; index += 1) {
      var rPr = ensureDirect(runs[index], "rPr", true);
      ["i", "iCs"].forEach(function (tag) { removeDirect(rPr, tag); });
      if (!hasAncestor(runs[index], "hyperlink", paragraph)) removeDirect(rPr, "u");
    }
  }

  function markHeader(row) {
    var trPr = ensureDirect(row, "trPr", true);
    var marker = ensureDirect(trPr, "tblHeader");
    setW(marker, "val", "true");
  }

  function preventRowSplit(row) {
    var trPr = ensureDirect(row, "trPr", true);
    var marker = ensureDirect(trPr, "cantSplit");
    setW(marker, "val", "true");
  }

  function gridSpan(cell) {
    var tcPr = directChild(cell, "tcPr");
    var span = tcPr && directChild(tcPr, "gridSpan");
    return Math.max(1, Number(span && getW(span, "val") || 1) || 1);
  }

  function gridBefore(row) {
    var trPr = directChild(row, "trPr");
    var before = trPr && directChild(trPr, "gridBefore");
    return Math.max(0, Number(before && getW(before, "val") || 0) || 0);
  }

  function displayUnits(text) {
    var units = 0;
    String(text || "").replace(/\s+/g, "").split("").forEach(function (character) {
      units += character.charCodeAt(0) > 255 ? 1 : 0.5;
    });
    return units;
  }

  function sectionUsableWidthForTable(documentXml, table, fallbackWidth) {
    var sections = Array.prototype.slice.call(documentXml.getElementsByTagNameNS(W, "sectPr"));
    var widths = sections.map(function (section) {
      var pgSz = directChild(section, "pgSz"), pgMar = directChild(section, "pgMar");
      var pageWidth = Number(pgSz && getW(pgSz, "w") || 0);
      var left = Number(pgMar && getW(pgMar, "left") || 0);
      var right = Number(pgMar && getW(pgMar, "right") || 0);
      var gutter = Number(pgMar && getW(pgMar, "gutter") || 0);
      return Math.max(1134, pageWidth - left - right - gutter) || fallbackWidth;
    });
    if (!widths.length) widths.push(fallbackWidth);
    var body = documentXml.getElementsByTagNameNS(W, "body")[0];
    if (!body || table.parentNode !== body) return fallbackWidth;
    var sectionIndex = 0;
    for (var i = 0; i < body.childNodes.length; i += 1) {
      var child = body.childNodes[i];
      if (child === table) return widths[Math.min(sectionIndex, widths.length - 1)] || fallbackWidth;
      if (child.nodeType === 1 && child.localName === "p") {
        var pPr = directChild(child, "pPr");
        if (pPr && directChild(pPr, "sectPr")) sectionIndex += 1;
      }
    }
    return fallbackWidth;
  }

  function tableFitMetrics(table, rows, usableWidth) {
    var grid = directChild(table, "tblGrid");
    var originalWidth = 0;
    if (grid) directChildren(grid, "gridCol").forEach(function (column) {
      originalWidth += Math.max(0, Number(getW(column, "w") || 0) || 0);
    });
    var gridCount = grid ? directChildren(grid, "gridCol").length : 0;
    var columnCount = gridCount, maxCellUnits = 0;
    rows.forEach(function (row) {
      var count = gridBefore(row);
      rowCells(row).forEach(function (cell) {
        count += gridSpan(cell);
        maxCellUnits = Math.max(maxCellUnits, displayUnits(visibleText(cell)));
      });
      columnCount = Math.max(columnCount, count);
    });
    var overflow = !!originalWidth && originalWidth > usableWidth;
    var ultraWide = columnCount >= 10 || originalWidth > usableWidth * 1.35 ||
      (columnCount >= 8 && maxCellUnits >= 24);
    return {
      columnCount: columnCount,
      originalWidth: originalWidth,
      maxCellUnits: maxCellUnits,
      overflow: overflow,
      ultraWide: ultraWide,
      wide: overflow || ultraWide || columnCount >= 7
    };
  }

  function makeTableInlineAndWrappable(table) {
    var changed = 0, tblPr = ensureDirect(table, "tblPr", true);
    if (directChild(tblPr, "tblpPr")) { removeDirect(tblPr, "tblpPr"); changed += 1; }
    Array.prototype.slice.call(table.getElementsByTagNameNS(W, "tc")).forEach(function (cell) {
      var tcPr = ensureDirect(cell, "tcPr", true);
      ["noWrap", "tcFitText"].forEach(function (name) {
        if (directChild(tcPr, name)) { removeDirect(tcPr, name); changed += 1; }
      });
    });
    return changed;
  }

  function setTableGeometry(table, rows, usableWidth, compactLevel) {
    var grid = directChild(table, "tblGrid");
    var gridCount = grid ? directChildren(grid, "gridCol").length : 0;
    var columnCount = gridCount;
    rows.forEach(function (row) {
      var count = gridBefore(row);
      rowCells(row).forEach(function (cell) { count += gridSpan(cell); });
      columnCount = Math.max(columnCount, count);
    });
    if (!columnCount) return { width: 0, columns: [] };

    var weights = [], maxCellUnits = 0;
    for (var wi = 0; wi < columnCount; wi += 1) weights.push(4);
    rows.forEach(function (row) {
      var position = gridBefore(row);
      rowCells(row).forEach(function (cell) {
        var span = gridSpan(cell);
        var units = Math.max(1, displayUnits(visibleText(cell)));
        maxCellUnits = Math.max(maxCellUnits, units);
        var perColumn = Math.min(80, units) / span;
        for (var ci = position; ci < Math.min(columnCount, position + span); ci += 1) {
          weights[ci] = Math.max(weights[ci], perColumn);
        }
        position += span;
      });
    });

    var widthRatio = Math.min(1, Math.max(0.65, 0.50 + 0.10 * columnCount + Math.min(0.25, maxCellUnits / 160)));
    var targetWidth = Math.max(1, Math.round(usableWidth * widthRatio));
    var minimumColumn = Math.min(900, Math.max(360, Math.floor(targetWidth / Math.max(1, columnCount * 3))));
    var remaining = Math.max(0, targetWidth - minimumColumn * columnCount);
    var totalWeight = weights.reduce(function (total, value) { return total + value; }, 0) || columnCount;
    var widths = weights.map(function (weight) {
      return minimumColumn + Math.round(remaining * weight / totalWeight);
    });
    widths[widths.length - 1] += targetWidth - widths.reduce(function (total, value) { return total + value; }, 0);

    var tblPr = ensureDirect(table, "tblPr", true);
    [
      ["tblW", { type: "dxa", w: targetWidth }],
      ["jc", { val: "center" }],
      ["tblInd", { type: "dxa", w: 0 }],
      ["tblLayout", { type: "fixed" }]
    ].forEach(function (definition) {
      removeDirect(tblPr, definition[0]);
      var node = createW(table.ownerDocument, definition[0]);
      Object.keys(definition[1]).forEach(function (name) { setW(node, name, definition[1][name]); });
      tblPr.appendChild(node);
    });
    removeDirect(tblPr, "tblCellMar");
    var cellMargins = createW(table.ownerDocument, "tblCellMar");
    var verticalMargin = compactLevel >= 2 ? 35 : 60;
    var horizontalMargin = compactLevel >= 2 ? 30 : compactLevel === 1 ? 50 : 80;
    [["top", verticalMargin], ["left", horizontalMargin], ["bottom", verticalMargin], ["right", horizontalMargin]].forEach(function (item) {
      var node = createW(table.ownerDocument, item[0]);
      setW(node, "w", item[1]); setW(node, "type", "dxa");
      cellMargins.appendChild(node);
    });
    tblPr.appendChild(cellMargins);

    if (!grid) {
      grid = createW(table.ownerDocument, "tblGrid");
      var firstRow = directChildren(table, "tr")[0];
      table.insertBefore(grid, firstRow || null);
    } else {
      while (grid.firstChild) grid.removeChild(grid.firstChild);
    }
    widths.forEach(function (width) {
      var column = createW(table.ownerDocument, "gridCol");
      setW(column, "w", width);
      grid.appendChild(column);
    });

    rows.forEach(function (row) {
      var position = gridBefore(row);
      rowCells(row).forEach(function (cell) {
        var span = gridSpan(cell), width = 0;
        for (var ci = position; ci < Math.min(columnCount, position + span); ci += 1) width += widths[ci];
        var tcPr = ensureDirect(cell, "tcPr", true);
        removeDirect(tcPr, "tcW");
        var tcW = createW(table.ownerDocument, "tcW");
        setW(tcW, "type", "dxa"); setW(tcW, "w", width || targetWidth);
        tcPr.insertBefore(tcW, tcPr.firstChild);
        position += span;
      });
    });
    return { width: targetWidth, columns: widths };
  }

  function formatTables(documentXml, fonts, findings, activeProfile, page) {
    var tables = Array.prototype.slice.call(documentXml.getElementsByTagNameNS(W, "tbl"));
    var topTables = tables.filter(function (table) { return !hasAncestor(table, "tbl", documentXml); });
    var defaultUsableWidth = Math.max(1134, 11906 - Number(page.left || 0) - Number(page.right || 0));
    topTables.forEach(function (table, tableIndex) {
      var rows = tableRows(table);
      var usableWidth = sectionUsableWidthForTable(documentXml, table, defaultUsableWidth);
      var fit = tableFitMetrics(table, rows, usableWidth);
      var cols = fit.columnCount;
      var label = "表 " + (tableIndex + 1);
      if (rows.length === 1 && cols === 1) {
        findings.push(finding("warning", "table_layout_preserved", label + " 为单单元格布局框，已保持原样"));
        return;
      }
      if (tableIsComplex(table)) {
        findings.push(finding("warning", "table_complex_preserved", label + " 含对象、域、修订或其他复杂结构，已保持原样；其他内容继续处理"));
        return;
      }
      var compactLevel = fit.ultraWide ? 2 : fit.wide ? 1 : 0;
      var hasHeader = tableHasHeaderRow(table, rows);
      var releasedConstraints = makeTableInlineAndWrappable(table);
      var geometry = setTableGeometry(table, rows, usableWidth, compactLevel);
      var maxChars = 0;
      rows.forEach(function (row) { rowCells(row).forEach(function (cell) { maxChars = Math.max(maxChars, visibleText(cell).replace(/\s+/g, "").length); }); });
      var dense = cols >= 5 || maxChars >= 80;
      var size = fit.ultraWide ? 8 : dense ? 9 : 10.5;
      // Preserve the normal 15 pt rhythm unless the table is truly
      // ultra-wide.  This avoids pulling the final data rows forward and
      // orphaning a following signature date on an otherwise blank page.
      var tableLineSpacing = fit.ultraWide ? Math.max(size + 3, Math.min(15, 12)) : 15;
      if (hasHeader && rows.length) markHeader(rows[0]);
      var exactHeights = table.getElementsByTagNameNS(W, "trHeight");
      for (var h = 0; h < exactHeights.length; h += 1) if (getW(exactHeights[h], "hRule") === "exact") setW(exactHeights[h], "hRule", "atLeast");
      rows.forEach(function (row, rowIndex) {
        preventRowSplit(row);
        rowCells(row).forEach(function (cell, cellIndex) {
          var tcPr = ensureDirect(cell, "tcPr", true);
          removeDirect(tcPr, "vAlign");
          var valign = createW(cell.ownerDocument, "vAlign"); setW(valign, "val", "center"); tcPr.appendChild(valign);
          var isHeader = hasHeader && rowIndex === 0;
          var bodyRole = activeProfile.body && activeProfile.body.familyRole || "body";
          var headerRole = activeProfile.heading_1 && activeProfile.heading_1.familyRole || "hei";
          var font = isHeader ? fonts[headerRole] : fonts[bodyRole];
          var align = isHeader || shortCell(visibleText(cell)) ? "center" : "left";
          var paragraphs = Array.prototype.slice.call(cell.getElementsByTagNameNS(W, "p"));
          paragraphs.forEach(function (paragraph, paragraphIndex) {
            var rule = { align: align, first: 0, line: tableLineSpacing };
            setParagraphFormat(paragraph, rule, align, tableLineSpacing);
            formatRuns(paragraph, font, fonts.fallback, size, isHeader ? !!activeProfile.heading_1.bold : false, findings,
              label + " 第 " + (rowIndex + 1) + " 行第 " + (cellIndex + 1) + " 列第 " + (paragraphIndex + 1) + " 段");
            clearTableRunEmphasis(paragraph);
          });
        });
      });
      findings.push(finding("info", "table_formatted", label + "（" + rows.length + " 行×" + cols + " 列）已按所在页面的实际版心宽度计算，水平居中并安全调整为 " + (geometry.width / 567).toFixed(1) + " 厘米宽；表内段落已清除首行、悬挂及左右缩进，同时规范字体、字号、对齐、段距和垂直居中；数据行已设置为不跨页拆分；合并、边框、底纹及内容保持不变" + (releasedConstraints ? "，并解除 " + releasedConstraints + " 处浮动/强制不换行设置" : ""), "文档", "", true));
      if (!hasHeader) findings.push(finding("info", "table_form_grid_detected", label + " 首行不是完整数据表头，已按表单型表格统一处理全部单元格，未擅自把第一行改成黑体表头", "文档", "", true));
      if (fit.overflow) findings.push(finding("warning", "table_width_fitted", label + " 原始宽度约 " + (fit.originalWidth / 567).toFixed(1) + " 厘米，超过本节 " + (usableWidth / 567).toFixed(1) + " 厘米版心，现已完整压缩至版心内并允许单元格自动换行", "文档", "", true));
      if (fit.ultraWide) findings.push(finding("warning", "table_ultra_wide_compacted", label + " 属于超宽表格，已使用全部版心宽度、紧凑单元格边距和 " + size.toFixed(1) + " 磅最低可读字号；内容未删减", "文档", "", true));
      if (dense) findings.push(finding("warning", "table_dense", label + " 列数较多或含长文本，表内字号已安全降至 " + size.toFixed(1) + " 磅", "文档", "", true));
    });
  }

  function base64ToBytes(base64) {
    var binary = atob(base64), bytes = new Uint8Array(binary.length);
    for (var i = 0; i < binary.length; i += 1) bytes[i] = binary.charCodeAt(i);
    return bytes;
  }

  function newUuid() {
    if (global.crypto && global.crypto.randomUUID) return global.crypto.randomUUID();
    var bytes = new Uint8Array(16);
    if (global.crypto && global.crypto.getRandomValues) global.crypto.getRandomValues(bytes);
    else for (var randomIndex = 0; randomIndex < bytes.length; randomIndex += 1) bytes[randomIndex] = Math.floor(Math.random() * 256);
    bytes[6] = (bytes[6] & 15) | 64; bytes[8] = (bytes[8] & 63) | 128;
    var hex = bytesToHex(bytes);
    return hex.slice(0, 8) + "-" + hex.slice(8, 12) + "-" + hex.slice(12, 16) + "-" + hex.slice(16, 20) + "-" + hex.slice(20);
  }

  function obfuscateFont(fontBytes, uuid) {
    var clean = uuid.replace(/-/g, ""), key = [];
    for (var i = 0; i < 32; i += 2) key.push(parseInt(clean.slice(i, i + 2), 16));
    key.reverse();
    var result = new Uint8Array(fontBytes);
    for (var j = 0; j < Math.min(32, result.length); j += 1) result[j] ^= key[j % 16];
    return result;
  }

  async function loadFontBytes(font) {
    if (font.bytes) return font.bytes;
    if (font.archiveBase64) {
      var archive = await JSZip.loadAsync(base64ToBytes(font.archiveBase64));
      var entry = archive.file("font.ttf");
      if (!entry) throw new Error("内置字体压缩数据损坏：" + font.family);
      font.bytes = await entry.async("uint8array");
    } else if (font.base64) {
      font.bytes = base64ToBytes(font.base64);
    } else {
      throw new Error("内置字体数据缺失：" + font.family);
    }
    var digest = await sha256(font.bytes);
    if (digest !== font.sha256) {
      font.bytes = null;
      throw new Error("内置字体校验失败：" + font.family);
    }
    return font.bytes;
  }

  async function readXmlPart(zip, name, fallbackXml) {
    var entry = zip.file(name);
    return parseXml(entry ? await entry.async("string") : fallbackXml);
  }

  function nextRelId(root) {
    var used = {};
    Array.prototype.slice.call(root.getElementsByTagNameNS(REL, "Relationship")).forEach(function (node) { used[node.getAttribute("Id")] = true; });
    var index = 1; while (used["rId" + index]) index += 1;
    return "rId" + index;
  }

  function ensureRelationship(doc, type, target) {
    var root = doc.documentElement;
    var nodes = root.getElementsByTagNameNS(REL, "Relationship");
    for (var i = 0; i < nodes.length; i += 1) if (nodes[i].getAttribute("Type") === type) return nodes[i].getAttribute("Id");
    var id = nextRelId(root);
    var rel = doc.createElementNS(REL, "Relationship");
    rel.setAttribute("Id", id); rel.setAttribute("Type", type); rel.setAttribute("Target", target);
    root.appendChild(rel);
    return id;
  }

  async function embedFonts(zip, fonts, findings, activeProfile) {
    var fontTable = await readXmlPart(zip, "word/fontTable.xml", "<w:fonts xmlns:w=\"" + W + "\" xmlns:r=\"" + R + "\"/>");
    var fontRels = await readXmlPart(zip, "word/_rels/fontTable.xml.rels", "<Relationships xmlns=\"" + REL + "\"/>");
    var docRels = await readXmlPart(zip, "word/_rels/document.xml.rels", "<Relationships xmlns=\"" + REL + "\"/>");
    var contentTypes = await readXmlPart(zip, "[Content_Types].xml", "<Types xmlns=\"" + CT + "\"/>");
    var settings = await readXmlPart(zip, "word/settings.xml", "<w:settings xmlns:w=\"" + W + "\"/>");
    ensureRelationship(docRels, FONT_TABLE_REL, "fontTable.xml");

    var defaults = contentTypes.getElementsByTagNameNS(CT, "Default"), hasFontDefault = false;
    for (var d = 0; d < defaults.length; d += 1) if (defaults[d].getAttribute("Extension") === "odttf") hasFontDefault = true;
    if (!hasFontDefault) {
      var def = contentTypes.createElementNS(CT, "Default"); def.setAttribute("Extension", "odttf"); def.setAttribute("ContentType", FONT_CONTENT_TYPE); contentTypes.documentElement.appendChild(def);
    }
    var overrides = contentTypes.getElementsByTagNameNS(CT, "Override"), hasFontTable = false;
    for (var o = 0; o < overrides.length; o += 1) if (overrides[o].getAttribute("PartName") === "/word/fontTable.xml") hasFontTable = true;
    if (!hasFontTable) {
      var over = contentTypes.createElementNS(CT, "Override"); over.setAttribute("PartName", "/word/fontTable.xml"); over.setAttribute("ContentType", "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"); contentTypes.documentElement.appendChild(over);
    }

    var existingSave = settings.getElementsByTagNameNS(W, "saveSubsetFonts");
    while (existingSave.length) existingSave[0].parentNode.removeChild(existingSave[0]);
    if (!settings.getElementsByTagNameNS(W, "embedTrueTypeFonts").length) settings.documentElement.appendChild(createW(settings, "embedTrueTypeFonts"));

    var list = [fonts.title, fonts.body, fonts.hei, fonts.kai, fonts.fallback];
    var seen = {};
    list.forEach(function (font) { if (font && font.sha256) seen[font.sha256] = true; });
    Object.keys(activeProfile || {}).forEach(function (role) {
      var rule = activeProfile[role];
      var font = rule && fonts[rule.familyRole];
      if (font && font.sha256 && !seen[font.sha256]) {
        seen[font.sha256] = true;
        list.push(font);
      }
    });
    for (var index = 0; index < list.length; index += 1) {
      var font = list[index];
      var displayName = fontName(font);
      var old = fontTable.getElementsByTagNameNS(W, "font");
      for (var f = old.length - 1; f >= 0; f -= 1) {
        var oldName = getW(old[f], "name");
        if (oldName === displayName || oldName === font.family) old[f].parentNode.removeChild(old[f]);
      }
      var relId = nextRelId(fontRels.documentElement);
      var rel = fontRels.createElementNS(REL, "Relationship");
      rel.setAttribute("Id", relId); rel.setAttribute("Type", FONT_REL); rel.setAttribute("Target", "fonts/web-font-" + (index + 1) + ".odttf"); fontRels.documentElement.appendChild(rel);
      var uuid = newUuid();
      var fontNode = createW(fontTable, "font"); setW(fontNode, "name", displayName);
      var alt = createW(fontTable, "altName"); setW(alt, "val", font.family || font.fallback || "SimSun"); fontNode.appendChild(alt);
      var charset = createW(fontTable, "charset"); setW(charset, "val", "86"); fontNode.appendChild(charset);
      var embed = createW(fontTable, "embedRegular"); embed.setAttributeNS(R, "r:id", relId); setW(embed, "fontKey", "{" + uuid.toUpperCase() + "}"); fontNode.appendChild(embed);
      fontTable.documentElement.appendChild(fontNode);
      if (font.family && font.family !== displayName) {
        var aliasNode = createW(fontTable, "font"); setW(aliasNode, "name", font.family);
        var aliasAlt = createW(fontTable, "altName"); setW(aliasAlt, "val", displayName); aliasNode.appendChild(aliasAlt);
        var aliasCharset = createW(fontTable, "charset"); setW(aliasCharset, "val", "86"); aliasNode.appendChild(aliasCharset);
        var aliasEmbed = createW(fontTable, "embedRegular"); aliasEmbed.setAttributeNS(R, "r:id", relId); setW(aliasEmbed, "fontKey", "{" + uuid.toUpperCase() + "}"); aliasNode.appendChild(aliasEmbed);
        fontTable.documentElement.appendChild(aliasNode);
      }
      var fontBytes = await loadFontBytes(font);
      zip.file("word/fonts/web-font-" + (index + 1) + ".odttf", obfuscateFont(fontBytes, uuid), { binary: true });
      findings.push(finding("info", "font_embedded_full", "已完整嵌入字体：" + displayName + (displayName === font.family ? "" : "（内部字体族 " + font.family + "）") + "，SHA-256 " + font.sha256, "字体", "", true));
    }
    zip.file("word/fontTable.xml", serializeXml(fontTable));
    zip.file("word/_rels/fontTable.xml.rels", serializeXml(fontRels));
    zip.file("word/_rels/document.xml.rels", serializeXml(docRels));
    zip.file("[Content_Types].xml", serializeXml(contentTypes));
    zip.file("word/settings.xml", serializeXml(settings));
  }

  async function validateZip(zip, full) {
    var names = Object.keys(zip.files);
    if (names.length > MAX_ENTRIES) throw new Error("包内条目超过 5,000 个，已拒绝处理");
    var forbidden = names.some(function (name) {
      var original = zip.files[name].unsafeOriginalName || name;
      return /(^|[\\/])\.\.([\\/]|$)/.test(original) || /^[A-Za-z]:/.test(original) || /^\//.test(original);
    });
    if (forbidden) throw new Error("检测到不安全的包内路径，已拒绝处理");
    if (!zip.file("word/document.xml") || !zip.file("[Content_Types].xml")) throw new Error("不是完整的普通 DOCX 文件");
    if (names.some(function (name) { return /vbaProject\.bin|EncryptedPackage|EncryptionInfo/i.test(name); })) throw new Error("不支持宏文档或加密文档");
    if (full) {
      var expanded = 0;
      for (var i = 0; i < names.length; i += 1) {
        var entry = zip.files[names[i]];
        if (entry.dir) continue;
        expanded += (await entry.async("uint8array")).length;
        if (expanded > MAX_EXPANDED) throw new Error("解压后内容超过 500 MB，已停止处理");
      }
    }
  }

  function collectTopParagraphs(documentXml) {
    var body = documentXml.getElementsByTagNameNS(W, "body")[0];
    if (!body) throw new Error("DOCX 缺少正文结构");
    return directChildren(body, "p").map(function (paragraph, index) { return { element: paragraph, index: index, text: visibleText(paragraph) }; });
  }

  function buildAnalysis(name, documentXml) {
    var paragraphs = collectTopParagraphs(documentXml).filter(function (item) { return item.text.trim(); });
    var type = detectDocumentType(name, paragraphs);
    var tables = documentXml.getElementsByTagNameNS(W, "tbl").length;
    var protectedItems = [];
    if (documentXml.getElementsByTagNameNS(W, "drawing").length || documentXml.getElementsByTagNameNS(W, "pict").length) protectedItems.push("图片或绘图");
    if (documentXml.getElementsByTagNameNS(W, "txbxContent").length) protectedItems.push("文本框");
    if (documentXml.getElementsByTagNameNS(W, "ins").length || documentXml.getElementsByTagNameNS(W, "del").length) protectedItems.push("修订");
    if (tables) protectedItems.push("表格 " + tables + " 个");
    return { documentType: type.type, confidence: type.confidence, paragraphCount: paragraphs.length, tableCount: tables, protectedItems: protectedItems };
  }

  function reportHtml(result) {
    var rows = result.findings.map(function (item) {
      var level = item.severity === "error" ? "错误" : (item.severity === "warning" ? "提示" : "信息");
      return "<tr><td class='" + item.severity + "'>" + level + "</td><td>" + escapeHtml(item.location) + "</td><td>" + escapeHtml(item.message) + "</td><td>" + escapeHtml(item.excerpt) + "</td><td>" + (item.applied ? "已修改" : "未修改") + "</td></tr>";
    }).join("");
    var profileName = result.templateName ? "标准样稿模板：" + result.templateName : result.profileName;
    return "<!doctype html><html lang='zh-CN'><head><meta charset='utf-8'><title>公文格式检查报告</title><style>body{font-family:Microsoft YaHei,Arial,sans-serif;margin:0;background:#f3f6fa;color:#13233b}.wrap{max-width:1120px;margin:28px auto;padding:0 18px}.card{background:white;border:1px solid #dce4ee;border-radius:16px;padding:24px;margin-bottom:18px}h1{margin-top:0}.ok{color:#167653}.warning{color:#a15c07}.error{color:#b42318}table{width:100%;border-collapse:collapse;font-size:14px}th,td{border-bottom:1px solid #e4e9f0;padding:10px;text-align:left;vertical-align:top}th{background:#f6f8fb}.grid{display:grid;grid-template-columns:repeat(4,1fr);gap:12px}.metric{background:#f6f8fb;border-radius:12px;padding:14px}.metric b{display:block;font-size:22px;margin-top:5px}@media(max-width:760px){.grid{grid-template-columns:1fr 1fr}table{display:block;overflow:auto}}</style></head><body><div class='wrap'><div class='card'><h1>公文格式检查报告</h1><h2 class='ok'>处理成功</h2><p>本报告完全在本地浏览器生成，不包含整篇正文。</p></div><div class='card grid'><div class='metric'>识别文种<b>" + escapeHtml(result.documentType) + "</b></div><div class='metric'>执行修改<b>" + result.changedCount + "</b></div><div class='metric'>提示数量<b>" + result.warningCount + "</b></div><div class='metric'>输出大小<b>" + (result.outputBlob.size / 1024 / 1024).toFixed(1) + " MB</b></div></div><div class='card'><h2>文件信息</h2><p><b>原文件：</b>" + escapeHtml(result.sourceName) + "</p><p><b>源文件 SHA-256：</b>" + escapeHtml(result.sourceSha256) + "</p><p><b>格式方案：</b>" + escapeHtml(profileName) + "</p><p><b>字体名称说明：</b>网络学院默认方案的正文、三级和四级标题、附件及署名日期使用单独内置的仿宋_GB2312（内部字体族 FangSong_GB2312），不再使用方正仿宋_GBK；Word 2003/WPS 可通过两种名称匹配同一份嵌入字体。</p><p><b>说明：</b>一级至四级标题已写入对应大纲级别；普通数据表已居中、限制在版心内且表内无首行缩进；已有页眉页脚和页码保持原样，静态版不新建或重排页码。</p></div><div class='card'><h2>处理记录</h2><table><thead><tr><th>级别</th><th>位置</th><th>说明</th><th>短文本定位</th><th>状态</th></tr></thead><tbody>" + rows + "</tbody></table></div></div></body></html>";
  }

  async function inspect(file) {
    if (!/\.docx$/i.test(file.name)) throw new Error("只接受普通 .docx 文件");
    if (file.size > MAX_SOURCE) throw new Error("文件超过 100 MB 限制");
    var buffer = await fileToArrayBuffer(file);
    var zip = await JSZip.loadAsync(buffer);
    await validateZip(zip, false);
    var documentXml = parseXml(await zip.file("word/document.xml").async("string"));
    return { file: file, buffer: buffer, analysis: buildAnalysis(file.name, documentXml) };
  }

  async function inspectTemplate(file) {
    if (!/\.docx$/i.test(file.name)) throw new Error("标准样稿必须是普通 .docx 文件");
    if (file.size > MAX_SOURCE) throw new Error("标准样稿超过 100 MB 限制");
    var buffer = await fileToArrayBuffer(file);
    var zip = await JSZip.loadAsync(buffer);
    await validateZip(zip, false);
    var documentXml = parseXml(await zip.file("word/document.xml").async("string"));
    var paragraphs = collectTopParagraphs(documentXml).filter(function (item) { return item.text.trim(); });
    var profile = cloneProfile(PROFILE), roles = {}, warnings = [], unresolvedFonts = [];
    var bundledFonts = global.GONGWEN_PRIVATE_FONTS && global.GONGWEN_PRIVATE_FONTS.fonts || {};
    paragraphs.forEach(function (item) {
      var role = templateRole(item.text);
      if (!role || roles[role]) return;
      var rule = templateParagraphRule(item.element, profile[role] || profile.other);
      if (rule.requestedFamily) {
        var exactFontRole = exactTemplateFontRole(rule.requestedFamily, bundledFonts);
        if (exactFontRole) rule.familyRole = exactFontRole;
        else if (unresolvedFonts.indexOf(rule.requestedFamily) < 0) unresolvedFonts.push(rule.requestedFamily);
      }
      profile[role] = rule;
      roles[role] = { excerpt: item.text.replace(/\s+/g, " ").slice(0, 48), family: rule.requestedFamily || "", size: rule.size };
      if (role === "body") {
        ["recipient", "attachment", "signature", "date", "other"].forEach(function (targetRole) {
          var preserved = profile[targetRole];
          profile[targetRole] = JSON.parse(JSON.stringify(rule));
          profile[targetRole].align = preserved.align;
          profile[targetRole].first = preserved.first;
        });
      }
    });
    if (!Object.keys(roles).length) throw new Error("样稿中未识别到“公文标题、正文、一级标题”等格式说明文字");
    var fontTable = zip.file("word/fontTable.xml");
    if (!fontTable) warnings.push("样稿没有字体表；已按段落实际应用的字体名严格匹配页面内置字体");
    else {
      var fontXml = parseXml(await fontTable.async("string"));
      var embeddedCount = fontXml.getElementsByTagNameNS(W, "embedRegular").length;
      if (!embeddedCount) warnings.push("已读取样稿段落实际应用的目标字体；该 DOCX 包内未嵌入字体数据，网页版将严格匹配页面内置的同一字体");
      else warnings.push("检测到样稿嵌入字体；静态网页版仍只使用构建时已验证授权的同名字体文件");
    }
    if (unresolvedFonts.length) warnings.push("页面未内置与样稿完全匹配的字体：" + unresolvedFonts.join("、"));
    return {
      kind: "standard_docx_sample",
      name: file.name,
      sha256: await sha256(buffer),
      profile: profile,
      roles: roles,
      warnings: warnings,
      unresolvedFonts: unresolvedFonts,
      ready: unresolvedFonts.length === 0
    };
  }

  async function process(inspection, overrideType, template, progress, profileId) {
    if (typeof template === "function") { progress = template; template = null; }
    if (!global.GONGWEN_PRIVATE_FONTS || !global.GONGWEN_PRIVATE_FONTS.ready) throw new Error("内置授权字体包不可用");
    if (template && template.ready === false) throw new Error("标准样稿所用字体未全部内置：" + (template.unresolvedFonts || []).join("、"));
    var fonts = global.GONGWEN_PRIVATE_FONTS.fonts;
    if (progress) progress(5, "安全检查");
    var zip = await JSZip.loadAsync(inspection.buffer);
    await validateZip(zip, true);
    var sourceSha = await sha256(inspection.buffer);
    if (progress) progress(18, "结构识别");
    var documentXml = parseXml(await zip.file("word/document.xml").async("string"));
    var analysis = buildAnalysis(inspection.file.name, documentXml);
    if (overrideType) analysis.documentType = overrideType;
    var findings = [];
    var numberingEntry = zip.file("word/numbering.xml");
    var numberingXml = null;
    if (numberingEntry) {
      try { numberingXml = parseXml(await numberingEntry.async("string")); }
      catch (_numberingError) { findings.push(finding("warning", "automatic_number_spacing_preserved_missing_definition", "编号定义无法安全解析；编号间距保持原样，其余内容继续处理", "文档")); }
    }
    var stylesEntry = zip.file("word/styles.xml");
    var stylesXml = null;
    if (stylesEntry) {
      try { stylesXml = parseXml(await stylesEntry.async("string")); }
      catch (_stylesError) { findings.push(finding("warning", "numbering_style_resolution_skipped", "样式定义无法安全解析；仅处理段落直接设置的自动编号", "文档")); }
    }
    var originalStyleNumbering = styleNumberingInfoMap(stylesXml);
    var storyRoots = [documentXml];
    var storyNames = Object.keys(zip.files).filter(function (name) { return /^word\/(?:header|footer)\d+\.xml$/i.test(name); });
    for (var storyIndex = 0; storyIndex < storyNames.length; storyIndex += 1) {
      try { storyRoots.push(parseXml(await zip.file(storyNames[storyIndex]).async("string"))); }
      catch (_storyError) { findings.push(finding("warning", "numbering_story_scan_skipped", "一个页眉或页脚无法安全解析；该部分保持原样，其余内容继续处理", "文档")); }
    }
    var selectedProfile = BUILTIN_PROFILES[profileId] || BUILTIN_PROFILES.network_college;
    var activeProfile = template && template.profile ? template.profile : selectedProfile.rules;
    if (!template && selectedProfile.id === "network_college") {
      if (!fonts.template_fangsong_gb2312) {
        throw new Error("网络学院默认方案缺少必需的内置字体：仿宋_GB2312");
      }
      activeProfile = JSON.parse(JSON.stringify(activeProfile));
      ["recipient", "body", "heading_3", "heading_4", "attachment", "signature", "date", "other"].forEach(function (role) {
        activeProfile[role].familyRole = "template_fangsong_gb2312";
      });
    }
    if (template && template.name) {
      findings.push(finding("info", "standard_template_used", "已采用标准样稿模板：" + template.name + "（源文件 SHA-256 " + String(template.sha256 || "").slice(0, 16) + "）", "文档", "", true));
      (template.warnings || []).forEach(function (message) { findings.push(finding("warning", "standard_template_warning", message)); });
    }
    if (analysis.tableCount) findings.push(finding("info", "tables_detected", "检测到 " + analysis.tableCount + " 个表格；普通数据表执行安全规范化，布局表和复杂表保持原样"));
    analysis.protectedItems.forEach(function (name) { if (name.indexOf("表格") !== 0) findings.push(finding("warning", "protected_feature", "检测到" + name + "，静态版不会执行或重排")); });
    findings.push(finding("warning", "page_number_preserved", "已有页眉页脚和页码保持原样；静态版首版不新建或重排页码"));
    applyPageGeometry(documentXml, findings, selectedProfile.page);
    var paragraphs = collectTopParagraphs(documentXml);
    var nonEmpty = paragraphs.filter(function (item) { return item.text.trim(); });
    var visibleTexts = nonEmpty.map(function (item) { return item.text.trim(); });
    var hasDecimal = visibleTexts.some(function (value) { return /^\d{1,3}(?:\.\d{1,3}){1,3}(?:[.．、]|\s+|(?=[^\d.]))/.test(value); });
    var hasChinese = visibleTexts.some(function (value) { return /^[一二三四五六七八九十百]+[、.．]|^[（(][一二三四五六七八九十百]+[）)]/.test(value); });
    var shortArabic = visibleTexts.filter(function (value) { return /^\d+(?:[.．、]|\s+)/.test(value) && value.replace(/\s+/g, "").length <= 80 && !/[。！？；;]/.test(value); }).length;
    var roleContext = {
      arabicTop: hasDecimal || (!hasChinese && shortArabic >= 2),
      visibleTexts: visibleTexts,
      titleElement: primaryTitleElement(nonEmpty),
      automaticRoles: automaticNumberingRoleMap(numberingXml, stylesXml, nonEmpty)
    };
    var resolvedStyles = ensureDocumentStyles(stylesXml, activeProfile, fonts);
    var formattedParagraphs = [];
    var formattedParagraphRules = new Map();
    if (progress) progress(30, "正文排版");
    nonEmpty.forEach(function (item, roleIndex) {
      var roleInfo = detectRole(item.text, roleIndex, nonEmpty.length, item.element, roleContext);
      var location = "第 " + (item.index + 1) + " 段";
      if (hasComplexContent(item.element)) {
        findings.push(finding("warning", "paragraph_complex_preserved", "段落含图片、文本框、域或其他复杂结构，已保持原样", location, item.text));
        return;
      }
      var normalized = normalizeSimpleParagraph(item.element, roleInfo.role);
      if (normalized) findings.push(finding("info", "text_normalized", "已执行有限文字规范化", location, normalized.newText, true));
      var paragraphRule = activeProfile[roleInfo.role] || activeProfile.other;
      preserveSourceNumberingMode(item.element, item.text, effectiveNumberInfo(item.element, originalStyleNumbering), findings, location);
      formatParagraph(item.element, roleInfo.role, paragraphRule, fonts, findings, location, resolvedStyles[roleInfo.role]);
      formattedParagraphs.push(item.element);
      formattedParagraphRules.set(item.element, paragraphRule);
      if (roleInfo.outlineDowngraded) {
        findings.push(finding("warning", "implausible_existing_outline_downgraded", "原段落带有标题/大纲样式，但内容更像完整说明文字；已按正文处理并从导航大纲移除", location, visibleText(item.element), true));
      }
      if (roleInfo.automaticPattern) {
        findings.push(finding("info", "automatic_numbering_role_inferred", "已根据 Word/WPS 自动编号格式“" + roleInfo.automaticPattern + "”识别为" + roleInfo.role + "；保留原自动编号，不把手工编号强制改成自动编号", location, visibleText(item.element), true));
      }
      findings.push(finding("info", "paragraph_formatted", "已按 " + roleInfo.role + " 角色应用格式", location, visibleText(item.element), true));
      if (Object.prototype.hasOwnProperty.call(OUTLINE_LEVELS, roleInfo.role)) {
        findings.push(finding("info", "outline_level_applied", "已设置为大纲 " + (OUTLINE_LEVELS[roleInfo.role] + 1) + " 级，可在 Word/WPS 导航窗格和目录中识别", location, visibleText(item.element), true));
      }
    });
    normalizeAutomaticNumberingSpacing(numberingXml, stylesXml, storyRoots, formattedParagraphs, findings, formattedParagraphRules);
    if (progress) progress(55, "表格规范化");
    formatTables(documentXml, fonts, findings, activeProfile, selectedProfile.page);
    zip.file("word/document.xml", serializeXml(documentXml));
    if (numberingXml) zip.file("word/numbering.xml", serializeXml(numberingXml));
    if (stylesXml) zip.file("word/styles.xml", serializeXml(stylesXml));
    if (progress) progress(68, "嵌入字体");
    await embedFonts(zip, fonts, findings, activeProfile);
    if (progress) progress(82, "生成文件");
    var outputBlob = await zip.generateAsync({ type: "blob", compression: "DEFLATE", compressionOptions: { level: 6 }, mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document" }, function (meta) {
      if (progress) progress(82 + Math.round(meta.percent * 0.16), "生成文件");
    });
    var result = {
      success: true,
      sourceName: inspection.file.name,
      sourceSha256: sourceSha,
      documentType: analysis.documentType,
      confidence: analysis.confidence,
      findings: findings,
      outputBlob: outputBlob,
      outputName: fileStem(inspection.file.name) + "_已规范.docx",
      profileName: selectedProfile.name + "（静态网页版 v1.3.9）"
    };
    result.templateName = template && template.name ? template.name : "";
    result.changedCount = findings.filter(function (item) { return item.applied; }).length;
    result.warningCount = findings.filter(function (item) { return item.severity === "warning"; }).length;
    result.reportHtml = reportHtml(result);
    result.reportBlob = new Blob([result.reportHtml], { type: "text/html;charset=utf-8" });
    result.reportName = fileStem(inspection.file.name) + "_检查报告.html";
    if (progress) progress(100, "处理完成");
    return result;
  }

  global.GongwenEngine = {
    version: "1.3.9",
    builtInProfiles: Object.keys(BUILTIN_PROFILES).map(function (key) { return { id: BUILTIN_PROFILES[key].id, name: BUILTIN_PROFILES[key].name }; }),
    inspect: inspect,
    inspectTemplate: inspectTemplate,
    process: process,
    reportHtml: reportHtml,
    limits: { sourceBytes: MAX_SOURCE, expandedBytes: MAX_EXPANDED, entries: MAX_ENTRIES },
    _test: { detectRole: detectRole, detectDocumentType: detectDocumentType, normalizeSimpleParagraph: normalizeSimpleParagraph, normalizeAutomaticNumberingSpacing: normalizeAutomaticNumberingSpacing, automaticNumberingRoleMap: automaticNumberingRoleMap, ensureDocumentStyles: ensureDocumentStyles, primaryTitleElement: primaryTitleElement, tableHasHeaderRow: tableHasHeaderRow, segmentText: segmentText, obfuscateFont: obfuscateFont, fontName: fontName, loadFontBytes: loadFontBytes, existingOutlineRole: existingOutlineRole, visibleText: visibleText, containsLongTechnicalToken: containsLongTechnicalToken, setPaginationControls: setPaginationControls, sha256: sha256, sha256Fallback: sha256Fallback, fileToArrayBuffer: fileToArrayBuffer, explicitRunBold: explicitRunBold, templateRole: templateRole, templateParagraphRule: templateParagraphRule, exactTemplateFontRole: exactTemplateFontRole }
  };
})(typeof window !== "undefined" ? window : globalThis);
