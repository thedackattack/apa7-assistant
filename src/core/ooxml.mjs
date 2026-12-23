import { unzipSync, zipSync } from "fflate";
import { planReferenceInsertion, planReferenceSort, replaceText } from "./apa.mjs";

export const maxDocxBytes = 25 * 1024 * 1024;
const maxXmlBytes = 12 * 1024 * 1024;
const maxExpandedBytes = 100 * 1024 * 1024;
const transitional = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
const strict = "http://purl.oclc.org/ooxml/wordprocessingml/main";
const packageNamespace = "http://schemas.microsoft.com/office/2006/xmlPackage";

function isWord(node) {
  return node.namespaceURI === transitional || node.namespaceURI === strict;
}

function children(node, name) {
  return Array.from(node?.childNodes ?? []).filter(child => isWord(child) && (!name || child.localName === name));
}

function child(node, name) {
  return children(node, name)[0];
}

function attr(node, name) {
  return node?.getAttributeNS(node.namespaceURI, name) ?? undefined;
}

function integer(node, name) {
  const value = attr(node, name);
  return value && /^-?\d+$/u.test(value) ? Number(value) : undefined;
}

function onOff(node) {
  if (!node) return undefined;
  return !["0", "false", "off"].includes(attr(node, "val"));
}

function xml(text) {
  if (/<!(?:DOCTYPE|ENTITY)\b/iu.test(text)) throw new Error("Document XML contains unsupported declarations.");
  const result = new DOMParser().parseFromString(text, "application/xml");
  if (result.getElementsByTagName("parsererror").length) throw new Error("Document XML could not be read.");
  return result.documentElement;
}

function readFormat(node) {
  const spacing = child(node, "spacing");
  const indent = child(node, "ind");
  const hanging = integer(indent, "hanging");
  const firstLine = integer(indent, "firstLine");
  const before = attr(spacing, "beforeLines") === undefined && !/^(1|true|on)$/u.test(attr(spacing, "beforeAutospacing") ?? "");
  const after = attr(spacing, "afterLines") === undefined && !/^(1|true|on)$/u.test(attr(spacing, "afterAutospacing") ?? "");
  return {
    line: integer(spacing, "line"),
    lineRule: attr(spacing, "lineRule") || undefined,
    before: before ? integer(spacing, "before") : null,
    after: after ? integer(spacing, "after") : null,
    alignment: attr(child(node, "jc"), "val") || undefined,
    leftIndent: integer(indent, "start") ?? integer(indent, "left"),
    firstLineIndent: hanging === undefined ? firstLine : -hanging
  };
}

function mergeFormat(base, next) {
  return { ...base, ...Object.fromEntries(Object.entries(next).filter(([, value]) => value !== undefined)) };
}

function getStyles(root) {
  const defaults = child(root, "docDefaults");
  const defaultParagraph = child(child(defaults, "pPrDefault"), "pPr");
  const defaultRun = child(child(defaults, "rPrDefault"), "rPr");
  const styles = new Map(children(root, "style").map(node => [attr(node, "styleId"), node]));
  const normal = [...styles].find(([, node]) => attr(node, "type") === "paragraph"
    && ["1", "true", "on"].includes(attr(node, "default")))?.[0];
  const base = mergeFormat({
    leftIndent: 0, firstLineIndent: 0, lineRule: "auto",
    alignment: "left", bold: onOff(child(defaultRun, "b")) ?? false
  }, readFormat(defaultParagraph));

  function resolve(id, type, seen = new Set()) {
    if (!id || seen.has(id) || seen.size > 64) return {};
    const node = styles.get(id);
    if (!node || attr(node, "type") !== type) return {};
    seen.add(id);
    const parent = resolve(attr(child(node, "basedOn"), "val"), type, seen);
    const own = readFormat(child(node, "pPr"));
    const bold = onOff(child(child(node, "rPr"), "b"));
    // A style-level true toggles the inherited value. Direct run formatting is absolute.
    const format = mergeFormat(parent, own);
    if (bold) format.bold = !(parent.bold ?? (type === "paragraph" ? base.bold : false));
    return format;
  }

  return {
    paragraph(id, properties) {
      return mergeFormat(mergeFormat(base, resolve(id || normal, "paragraph")), readFormat(properties));
    },
    runBold(properties, paragraphBold) {
      const style = resolve(attr(child(properties, "rStyle"), "val"), "character");
      return onOff(child(properties, "b")) ?? (style.bold ? !paragraphBold : paragraphBold);
    }
  };
}

function getText(node, runs, styles, paragraphBold) {
  for (const item of children(node)) {
    if (item.localName === "r") {
      const text = children(item).map(element => {
        if (element.localName === "t") return element.textContent;
        if (element.localName === "tab") return "\t";
        if (["br", "cr"].includes(element.localName)) return attr(element, "type") === "page" ? "" : "\n";
        if (element.localName === "noBreakHyphen") return "\u2011";
        return "";
      }).join("");
      runs.push({ text, bold: styles.runBold(child(item, "rPr"), paragraphBold) });
    } else if (["hyperlink", "sdt", "sdtContent", "ins", "moveTo", "smartTag", "customXml", "fldSimple"].includes(item.localName)) {
      getText(item, runs, styles, paragraphBold);
    }
  }
}

function* bodyParagraphs(node) {
  for (const item of children(node)) {
    if (item.localName === "p") yield item;
    else if (["sdt", "sdtContent", "customXml", "ins", "moveTo"].includes(item.localName)) yield* bodyParagraphs(item);
  }
}

function plainTextNodes(paragraph) {
  const content = Array.from(paragraph.childNodes).filter(node => node.nodeType === 1);
  if (content.some(node => !isWord(node) || !["pPr", "r", "proofErr", "bookmarkStart", "bookmarkEnd"].includes(node.localName))) return [];
  const runs = children(paragraph, "r");
  if (runs.some(run => Array.from(run.childNodes).some(node =>
    node.nodeType === 1 && (!isWord(node) || !["rPr", "t"].includes(node.localName))))) return [];
  return runs.flatMap(run => children(run, "t"));
}

function trailingTextNodes(paragraph) {
  const nodes = [];
  for (let element = paragraph.lastChild; element; element = element.previousSibling) {
    if (element.nodeType !== 1) continue;
    if (!isWord(element)) break;
    if (["pPr", "proofErr", "bookmarkStart", "bookmarkEnd"].includes(element.localName)) continue;
    if (element.localName !== "r") break;
    for (let part = element.lastChild; part; part = part.previousSibling) {
      if (part.nodeType !== 1) continue;
      if (!isWord(part)) return nodes.reverse();
      if (part.localName === "rPr") continue;
      if (part.localName !== "t") return nodes.reverse();
      nodes.push(part);
    }
  }
  return nodes.reverse();
}

function tailOffset(nodes, textLength) {
  return textLength - nodes.reduce((length, node) => length + node.textContent.length, 0);
}

function textSpans(textNodes, offset = 0) {
  return textNodes.map(node => {
    const start = offset;
    offset += node.textContent.length;
    return [start, offset];
  });
}

function canMoveParagraph(node) {
  if (child(child(node, "pPr"), "sectPr") || node.getElementsByTagNameNS(node.namespaceURI, "rPrChange").length) return false;
  const elements = parent => Array.from(parent.childNodes).filter(element => element.nodeType === 1);
  const allowedRuns = run => elements(run).every(element =>
    isWord(element) && ["rPr", "t", "tab", "noBreakHyphen", "softHyphen"].includes(element.localName));
  return elements(node).every(element => {
    if (!isWord(element)) return false;
    if (element.localName === "r") return allowedRuns(element);
    if (element.localName === "hyperlink") return elements(element).every(run => isWord(run) && run.localName === "r" && allowedRuns(run));
    return ["pPr", "proofErr"].includes(element.localName);
  });
}

function readDocument(document, stylesRoot, locations = { paragraphs: [], sections: [] }) {
  const body = child(document, "body");
  if (!body) throw new Error("No Word document body was found.");
  const styles = getStyles(stylesRoot);
  const paragraphs = [];
  const sections = [];

  function readSection(section) {
    if (!section) return;
    locations.sections.push(section);
    const margins = child(section, "pgMar");
    sections.push(Object.fromEntries(["top", "right", "bottom", "left"]
      .map(side => [side, integer(margins, side)]).filter(([, value]) => value !== undefined)));
  }

  for (const node of bodyParagraphs(body)) {
    const properties = child(node, "pPr");
    const styleId = attr(child(properties, "pStyle"), "val");
    const format = styles.paragraph(styleId, properties);
    const runs = [];
    getText(node, runs, styles, format.bold);
    const text = runs.map(run => run.text).join("");
    format.bold = runs.filter(run => run.text.trim()).every(run => run.bold);
    const key = paragraphs.length;
    const canFormat = node.parentNode === body && !child(properties, "pPrChange");
    const editableText = canFormat ? textSpans(plainTextNodes(node)) : [];
    const editableTailFrom = canFormat ? tailOffset(trailingTextNodes(node), text.length) : text.length;
    locations.paragraphs.push(node);
    paragraphs.push({
      key, label: "Paragraph " + (key + 1), text, format, editableText, editableTailFrom, canFormat,
      canReorder: canFormat && canMoveParagraph(node),
      isDisplay: /^(?:caption|tabletext|figuretext|equation)$/iu.test(styleId ?? "")
    });
    readSection(child(properties, "sectPr"));
  }
  readSection(child(body, "sectPr"));
  return { paragraphs, sections, formatted: true };
}

function readArchive(bytes, edit) {
  if (bytes.byteLength > maxDocxBytes) throw new Error("Use a .docx file up to 25 MB.");
  let parts;
  let expanded = 0;
  let signed = false;
  try {
    parts = unzipSync(bytes, { filter(entry) {
      if (/^_xmlsignatures\//iu.test(entry.name)) signed = true;
      const inspect = ["word/document.xml", "word/styles.xml", "word/settings.xml"].includes(entry.name);
      if (inspect && entry.originalSize > maxXmlBytes) throw new Error("The document text or styles exceed the 12 MB XML limit.");
      if (!edit && !inspect) return false;
      expanded += entry.originalSize;
      if (expanded > maxExpandedBytes) throw new Error("The expanded document exceeds 100 MB.");
      return true;
    } });
  } catch (error) {
    throw new Error("Could not open this .docx file. " + error.message);
  }
  const decode = part => {
    const bytes = parts["word/" + part + ".xml"];
    if (!bytes) return undefined;
    const utf16 = bytes[0] === 0xFF && bytes[1] === 0xFE ? "utf-16le"
      : bytes[0] === 0xFE && bytes[1] === 0xFF ? "utf-16be" : "utf-8";
    return xml(new TextDecoder(utf16, { fatal: true }).decode(bytes));
  };
  const root = decode("document");
  const styles = decode("styles");
  const settings = decode("settings");
  const protection = attr(child(settings, "documentProtection"), "enforcement");
  const readOnly = signed || ["1", "true", "on"].includes(protection);
  return { parts, root, styles, readOnly };
}

export function parseDocx(bytes) {
  const { root, styles, readOnly } = readArchive(bytes, false);
  return { ...readDocument(root, styles), readOnly };
}

const paragraphPropertyOrder = "spacing ind contextualSpacing mirrorIndents suppressOverlap jc textDirection textAlignment textboxTightWrap outlineLvl divId cnfStyle rPr sectPr pPrChange".split(" ");
const runPropertyOrder = "b bCs i iCs caps smallCaps strike dstrike outline shadow emboss imprint noProof snapToGrid vanish webHidden color spacing w kern position sz szCs highlight u effect bdr shd fitText vertAlign rtl cs em lang eastAsianLayout specVanish oMath rPrChange".split(" ");

function ensureChild(parent, name, before) {
  const existing = child(parent, name);
  if (existing) return existing;
  const qualifiedName = parent.prefix ? parent.prefix + ":" + name : name;
  const created = parent.ownerDocument.createElementNS(parent.namespaceURI, qualifiedName);
  parent.insertBefore(created, before ?? null);
  return created;
}

function property(parent, name, order) {
  const later = order.slice(order.indexOf(name) + 1);
  return ensureChild(parent, name, children(parent).find(node => later.includes(node.localName)));
}

function attributes(node, values) {
  for (const [name, value] of Object.entries(values)) {
    if (value === null) node.removeAttributeNS(node.namespaceURI, name);
    else node.setAttributeNS(node.namespaceURI, (node.prefix || "w") + ":" + name, value);
  }
}

function updateParagraph(node, item, paragraph) {
  if (item.replacement) {
    const trailing = item.fix === "link-period";
    const nodes = trailing ? trailingTextNodes(node) : plainTextNodes(node);
    const { start, before } = item.replacement;
    const spans = textSpans(nodes, trailing ? tailOffset(nodes, paragraph.text.length) : 0);
    const index = spans.findIndex(([first, last]) => start >= first && start + before.length <= last);
    if (index < 0) throw new Error("This text is split across Word formatting or a field. Edit it in Word.");
    nodes[index].textContent = replaceText(nodes[index].textContent, { ...item.replacement, start: start - spans[index][0] });
    return;
  }

  const properties = ensureChild(node, "pPr", node.firstChild);
  switch (item.fix) {
    case "reference-heading":
      attributes(property(properties, "jc", paragraphPropertyOrder), { val: "center" });
      for (const run of children(node, "r")) {
        const runProperties = ensureChild(run, "rPr", run.firstChild);
        attributes(property(runProperties, "b", runPropertyOrder), { val: "1" });
      }
      break;
    case "reference-indent": {
      const indent = property(properties, "ind", paragraphPropertyOrder);
      const left = attr(indent, "start") !== undefined ? "start" : "left";
      attributes(indent, { [left]: "720", leftChars: null, startChars: null, firstLine: null, firstLineChars: null,
        hanging: "720", hangingChars: null });
      break;
    }
    case "reference-spacing":
      attributes(property(properties, "spacing", paragraphPropertyOrder), {
        before: "0", after: "0", beforeAutospacing: "0", afterAutospacing: "0", beforeLines: "0", afterLines: "0"
      });
      break;
    case "double-spacing":
      attributes(property(properties, "spacing", paragraphPropertyOrder), { line: "480", lineRule: "auto" });
      break;
    case "alignment":
      attributes(property(properties, "jc", paragraphPropertyOrder), { val: "left" });
      break;
    default:
      throw new Error("This finding requires manual review.");
  }
}

function editDocx(bytes, update) {
  const { parts, root, styles, readOnly } = readArchive(bytes, true);
  if (readOnly) throw new Error("This document is protected or digitally signed. Open an editable copy in Word.");
  const locations = { paragraphs: [], sections: [] };
  const model = readDocument(root, styles, locations);
  update(root, model, locations);
  parts["word/document.xml"] = new TextEncoder().encode(new XMLSerializer().serializeToString(root));
  const revised = zipSync(parts, { level: 6 });
  if (revised.byteLength > maxDocxBytes) throw new Error("The revised file exceeds 25 MB. Apply changes in Word.");
  return { bytes: revised, model: readDocument(root, styles) };
}

export function applyDocxFixes(bytes, findings) {
  return editDocx(bytes, (_root, model, locations) => {
    const ordered = [...findings].sort((first, second) => (second.replacement?.start ?? -1) - (first.replacement?.start ?? -1));
    for (const item of ordered) {
      if (item.fix === "margins") {
        const margins = child(locations.sections[item.section], "pgMar");
        if (!margins) throw new Error("This section’s margins could not be located.");
        attributes(margins, { top: "1440", right: "1440", bottom: "1440", left: "1440" });
      } else {
        if (!model.paragraphs[item.paragraph]?.canFormat) throw new Error("This paragraph requires editing in Word.");
        updateParagraph(locations.paragraphs[item.paragraph], item, model.paragraphs[item.paragraph]);
      }
    }
  });
}

function reorderParagraphs(root, locations, plan) {
  const body = child(root, "body");
  const original = plan.slots.map(index => locations.paragraphs[index]);
  const last = original.at(-1);
  for (let node = original[0]; node && node !== last; node = node.nextElementSibling) {
    if (!isWord(node) || node.localName !== "p" || !canMoveParagraph(node)) {
      throw new Error("The reference list contains a table, field, or section break. Sort this list manually in Word.");
    }
  }
  if (original.some(node => node.parentNode !== body || !canMoveParagraph(node))) {
    throw new Error("The reference list contains linked fields or other protected content. Sort this list manually in Word.");
  }
  const markers = original.map(node => {
    const marker = root.ownerDocument.createComment("");
    body.replaceChild(marker, node);
    return marker;
  });
  plan.ordered.forEach((key, index) => body.replaceChild(locations.paragraphs[key], markers[index]));
}

export function sortDocxReferences(bytes) {
  return editDocx(bytes, (root, model, locations) => {
    const plan = planReferenceSort(model.paragraphs);
    if (!plan) throw new Error("This reference list cannot be sorted automatically. Use one paragraph per entry.");
    reorderParagraphs(root, locations, plan);
  });
}

function referenceMarkup(reference, plan, namespace = transitional) {
  const spacing = '<w:spacing w:before="0" w:after="0" w:beforeAutospacing="0" w:afterAutospacing="0" w:line="480" w:lineRule="auto"/>';
  const heading = plan.heading ? "<w:p><w:pPr><w:keepNext/>" + (plan.pageBreak ? "<w:pageBreakBefore/>" : "")
    + spacing + '<w:ind w:left="0" w:firstLine="0"/><w:jc w:val="center"/></w:pPr>'
    + "<w:r><w:rPr><w:b/></w:rPr><w:t>References</w:t></w:r></w:p>" : "";
  const runs = reference.segments.map(({ text, italic }) => {
    const escaped = text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
    return '<w:r><w:rPr><w:b w:val="0"/><w:i w:val="' + (italic ? "1" : "0")
      + '"/></w:rPr><w:t xml:space="preserve">' + escaped + "</w:t></w:r>";
  }).join("");
  return '<w:body xmlns:w="' + namespace + '">' + heading + "<w:p><w:pPr>" + spacing
    + '<w:ind w:left="720" w:hanging="720"/><w:jc w:val="left"/></w:pPr>' + runs + "</w:p></w:body>";
}

export function addDocxReference(bytes, reference) {
  return editDocx(bytes, (root, model, locations) => {
    const body = child(root, "body");
    const plan = planReferenceInsertion(model.paragraphs, reference);
    const key = plan.before ?? plan.after;
    const anchor = locations.paragraphs[key];
    if (anchor && anchor.parentNode !== body) {
      throw new Error("The reference location is inside a content control. Add the entry in Word.");
    }
    const before = anchor ? (plan.before !== undefined ? anchor : anchor.nextSibling) : child(body, "sectPr");
    for (const node of children(xml(referenceMarkup(reference, plan, root.namespaceURI)), "p")) {
      body.insertBefore(root.ownerDocument.importNode(node, true), before ?? null);
    }
  });
}

export function referenceOoxml(reference, plan) {
  return '<pkg:package xmlns:pkg="' + packageNamespace + '">'
    + '<pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml">'
    + '<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    + '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>'
    + '</Relationships></pkg:xmlData></pkg:part>'
    + '<pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml">'
    + '<pkg:xmlData><w:document xmlns:w="' + transitional + '">' + referenceMarkup(reference, plan)
    + "</w:document></pkg:xmlData></pkg:part></pkg:package>";
}

function flatDocument(text) {
  if (text.length > maxDocxBytes) throw new Error("The Word snapshot is too large. Try checking a shorter copy.");
  const root = xml(text);
  if (isWord(root)) return { root, document: root };
  const parts = Array.from(root.childNodes).filter(node => node.namespaceURI === packageNamespace && node.localName === "part");
  const readPart = name => {
    const part = parts.find(node => node.getAttributeNS(packageNamespace, "name") === name);
    const data = Array.from(part?.childNodes ?? []).find(node => node.namespaceURI === packageNamespace && node.localName === "xmlData");
    return children(data)[0];
  };
  return { root, document: readPart("/word/document.xml"), styles: readPart("/word/styles.xml") };
}

export function parseFlatOoxml(text) {
  const { document, styles } = flatDocument(text);
  return readDocument(document, styles);
}

export function sortReferenceRangeOoxml(text, expected, order) {
  const { root, document, styles } = flatDocument(text);
  const locations = { paragraphs: [], sections: [] };
  const model = readDocument(document, styles, locations);
  const entries = model.paragraphs.filter(paragraph => paragraph.text.trim());
  if (entries.length !== expected.length || entries.some((entry, index) => entry.text.trim() !== expected[index])) {
    throw new Error("Word’s selected references changed. Run the check again before sorting.");
  }
  const slots = entries.map(entry => entry.key);
  const body = child(document, "body");
  if (children(body).some(node => !["p", "sectPr"].includes(node.localName))) {
    throw new Error("Word selected extra content with the reference list. Sort this list manually.");
  }
  reorderParagraphs(document, locations, { slots, ordered: order.map(index => slots[index]) });
  return new XMLSerializer().serializeToString(root);
}
