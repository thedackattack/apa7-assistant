import { unzipSync } from "fflate";

export const maxDocxBytes = 25 * 1024 * 1024;
const maxXmlBytes = 12 * 1024 * 1024;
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

function readDocument(document, stylesRoot) {
  const body = child(document, "body");
  if (!body) throw new Error("No Word document body was found.");
  const styles = getStyles(stylesRoot);
  const paragraphs = [];
  const sections = [];

  function readSection(section) {
    if (!section) return;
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
    paragraphs.push({
      key, label: "Paragraph " + (key + 1), text, format,
      isDisplay: /^(?:caption|tabletext|figuretext|equation)$/iu.test(styleId ?? "")
    });
    readSection(child(properties, "sectPr"));
  }
  readSection(child(body, "sectPr"));
  return { paragraphs, sections, formatted: true };
}

export function parseDocx(bytes) {
  if (bytes.byteLength > maxDocxBytes) throw new Error("Use a .docx file up to 25 MB.");
  let parts;
  try {
    parts = unzipSync(bytes, { filter(entry) {
      if (!["word/document.xml", "word/styles.xml"].includes(entry.name)) return false;
      if (entry.originalSize > maxXmlBytes) throw new Error("The document text or styles exceed the 12 MB XML limit.");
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
  return readDocument(decode("document"), decode("styles"));
}

export function parseFlatOoxml(text) {
  if (text.length > maxDocxBytes) throw new Error("The Word snapshot is too large. Try checking a shorter copy.");
  const root = xml(text);
  if (isWord(root)) return readDocument(root);
  const parts = Array.from(root.childNodes).filter(node => node.namespaceURI === packageNamespace && node.localName === "part");
  const readPart = name => {
    const part = parts.find(node => node.getAttributeNS(packageNamespace, "name") === name);
    const data = Array.from(part?.childNodes ?? []).find(node => node.namespaceURI === packageNamespace && node.localName === "xmlData");
    return children(data)[0];
  };
  return readDocument(readPart("/word/document.xml"), readPart("/word/styles.xml"));
}
