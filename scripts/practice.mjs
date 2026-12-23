import { strToU8, zipSync } from "fflate";

const schema = "http://schemas.openxmlformats.org";
const word = schema + "/wordprocessingml/2006/main";
const rel = schema + "/officeDocument/2006/relationships";

function escape(text) {
  return text.replaceAll("&", "&amp;").replaceAll("<", "&lt;").replaceAll(">", "&gt;");
}

export function practiceDocx({ corrected = false, section = true } = {}) {
  const title = "Study habits and attention";
  const headings = corrected ? "<w:pPr><w:jc w:val=\"center\"/></w:pPr>" : "";
  const indent = corrected ? "<w:pPr><w:ind w:left=\"720\" w:hanging=\"720\"/></w:pPr>" : "";
  const bold = corrected ? "<w:rPr><w:b/></w:rPr>" : "";
  const margins = section
    ? '<w:sectPr><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="' + (corrected ? "1440" : "1080")
      + '" w:header="720" w:footer="720" w:gutter="0"/></w:sectPr>'
    : "";
  const paragraph = (text, properties = "", run = "") =>
    '<w:p>' + properties + '<w:r>' + run + '<w:t xml:space="preserve">' + escape(text) + '</w:t></w:r></w:p>';
  const document = [
    paragraph(title),
    paragraph("Rivera (" + (corrected ? "2020" : "2022") + ") described a connection between regular practice and attention."),
    paragraph("A second study reached a similar conclusion (Morgan " + (corrected ? "&" : "and") + " Li, 2023)."),
    paragraph(corrected ? "References" : "Works Cited", headings, bold),
    ...[
      paragraph("Morgan, A., & Li, P. (2023). Attention in daily life. Learning Review, 8(2), 5–12. "
        + (corrected ? "https://doi.org/10.1234/practice" : "http://dx.doi.org/10.1234/practice."), indent),
      paragraph("Rivera, T. (2020). Practice and learning. Harbor Press.", indent)
    ].sort((first, second) => corrected ? first.localeCompare(second) : second.localeCompare(first)),
    margins
  ].join("");
  const parts = {
    "[Content_Types].xml": '<Types xmlns="' + schema + '/package/2006/content-types"><Default Extension="rels" '
      + 'ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
      + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
      + '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
      + '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>',
    "_rels/.rels": '<Relationships xmlns="' + schema + '/package/2006/relationships"><Relationship Id="rId1" Type="' + rel
      + '/officeDocument" Target="word/document.xml"/></Relationships>',
    "word/_rels/document.xml.rels": '<Relationships xmlns="' + schema + '/package/2006/relationships"><Relationship Id="rId1" Type="'
      + rel + '/styles" Target="styles.xml"/><Relationship Id="rId2" Type="' + rel + '/settings" Target="settings.xml"/></Relationships>',
    "word/document.xml": '<w:document xmlns:w="' + word + '"><w:body>' + document + '</w:body></w:document>',
    "word/styles.xml": '<w:styles xmlns:w="' + word + '"><w:docDefaults><w:pPrDefault><w:pPr><w:spacing w:line="'
      + (corrected ? "480" : "276") + '" w:lineRule="auto" w:after="0"/></w:pPr></w:pPrDefault></w:docDefaults>'
      + '<w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style></w:styles>',
    "word/settings.xml": '<w:settings xmlns:w="' + word + '"><w:compat><w:compatSetting w:name="compatibilityMode" '
      + 'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>'
  };
  return zipSync(Object.fromEntries(Object.entries(parts).map(([name, content]) => [name, strToU8(content)])));
}
