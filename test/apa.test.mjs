import assert from "node:assert/strict";
import test from "node:test";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import { analyze, applyTextFixes, paragraphsFromText, planReferenceSort, sortTextReferences } from "../src/core/apa.mjs";
import { applyDocxFixes, parseDocx, parseFlatOoxml, sortDocxReferences, sortReferenceRangeOoxml } from "../src/core/ooxml.mjs";
import { practiceDocx } from "../scripts/practice.mjs";

globalThis.DOMParser = DOMParser;
globalThis.XMLSerializer = XMLSerializer;

function check(text, profile) {
  return analyze({ paragraphs: paragraphsFromText(text) }, profile);
}
function ids(report) {
  return new Set(report.findings.map(item => item.id));
}

test("finds likely mismatches, an old DOI, and a bibliography label in plain text", () => {
  const report = check([
    "Rivera (2022) and other authors (Morgan and Li, 2023) studied attention.",
    "Works Cited",
    "Rivera, T. (2020). Practice and learning. Harbor Press.",
    "Morgan, A., & Li, P. (2023). Attention. Learning Review, 8, 5–12. doi:10.1234/practice"
  ].join("\n"));
  assert.equal(report.citationCount, 2);
  for (const id of ["missing-reference", "uncited-reference", "doi-format", "reference-heading", "reference-order", "author-connector"]) {
    assert(ids(report).has(id), id);
  }
  assert(!report.formatted);
});

test("matches accented surnames, year suffixes, multiple citations, and no-date citations", () => {
  const report = check([
    "Álvarez (2021b) reported similar results (De Luca et al., n.d.; Wang & Li, 2020, p. 3).",
    "References",
    "Álvarez, S. (2021b). A report. Press.",
    "De Luca, N., Lu, P., & Black, S. (n.d.). A report. Press.",
    "Wang, A., & Li, P. (2020). A report. Press."
  ].join("\n"));
  assert.equal(report.citationCount, 3);
  assert.equal(report.findings.length, 0);
});

test("excerpt and personal communication avoid missing-list findings", () => {
  assert.equal(check("We talked with M. K. Smith (personal communication, May 12, 2024).").findings.length, 0);
  assert(ids(check("Research suggests this (Smith, 2023).")).has("missing-reference-list"));
  assert(!ids(check("Research suggests this (Smith, 2023).", "excerpt")).has("missing-reference-list"));
});

test("recognizes a singular reference heading and stops at an appendix", () => {
  const report = check("A result (Smith, 2024).\nReference\nSmith, A. (2024). A report. Press.\nAppendix A\nSurvey items");
  assert.equal(report.referenceCount, 1);
  assert.equal(report.findings.length, 0);
});

test("checks real DOCX files with inherited spacing, reference formatting, and section margins", () => {
  const report = analyze(parseDocx(practiceDocx()));
  assert(report.formatted);
  assert.equal(report.referenceCount, 2);
  for (const id of ["margins", "double-spacing", "hanging-indent", "reference-heading-format", "doi-format", "link-period"]) {
    assert(ids(report).has(id), id);
  }
  assert(report.findings.some(item => item.fix === "reference-indent" && typeof item.paragraph === "number"));
  assert.equal(analyze(parseDocx(practiceDocx({ corrected: true }))).findings.length, 0);
});

test("supports sectionless Word body snapshots and rejects broken DOCX", () => {
  const parts = unzipSync(practiceDocx({ section: false }));
  const ooxml = '<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage">'
    + ["document", "styles"].map(part => '<pkg:part pkg:name="/word/' + part + '.xml"><pkg:xmlData>'
      + strFromU8(parts["word/" + part + ".xml"]) + "</pkg:xmlData></pkg:part>").join("")
    + "</pkg:package>";
  const report = analyze(parseFlatOoxml(ooxml));
  assert(ids(report).has("double-spacing"));
  assert(!ids(report).has("margins"));
  assert.throws(() => parseDocx(new Uint8Array([1, 2, 3])), /Could not open/);
});

test("applies explicit text changes while preserving citation years and line endings", () => {
  const input = "Discussed by Rivera (2022).\r\nWorks Cited\r\nRivera, T. (2020). A report. doi:10.1234/Example.";
  const changes = check(input).findings.filter(item => item.replacement && item.fix !== "link-period");
  assert.equal(changes.length, 2);
  const revised = applyTextFixes(input, changes);
  assert.equal(revised, "Discussed by Rivera (2022).\r\nReferences\r\nRivera, T. (2020). A report. https://doi.org/10.1234/Example.");
  assert(ids(check(revised)).has("missing-reference"));
  assert(ids(check(revised)).has("link-period"));
  assert.throws(() => applyTextFixes(input.replace("Works Cited", "References"), changes), /text changed/);
});

test("applies DOCX edits while preserving the original file and other archive parts", () => {
  const parts = unzipSync(practiceDocx());
  const source = strFromU8(parts["word/document.xml"]).replace(
    "<w:p><w:r><w:t xml:space=\"preserve\">Study habits",
    '<w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:r><w:t xml:space="preserve">Study habits'
  ).replace(
    "<w:p><w:r><w:t xml:space=\"preserve\">Rivera, T.",
    '<w:p><w:pPr><w:spacing w:after="160"/></w:pPr><w:r><w:t xml:space="preserve">Rivera, T.'
  );
  parts["word/document.xml"] = strToU8(source);
  parts["word/media/unchanged.bin"] = new Uint8Array([4, 22, 8, 17]);
  const input = zipSync(parts);
  const initial = analyze(parseDocx(input));
  const fixes = initial.findings.filter(item => item.fix);
  assert(fixes.some(item => item.fix === "alignment"));
  assert(fixes.some(item => item.fix === "reference-spacing"));
  const revised = applyDocxFixes(input, fixes);
  const reparsed = analyze(parseDocx(revised.bytes));
  assert.equal(reparsed.findings.filter(item => item.fix).length, 0);
  assert(ids(reparsed).has("missing-reference"));
  for (const [key, value] of Object.entries(unzipSync(input))) assert.deepEqual(value, parts[key]);
  assert.deepEqual(unzipSync(revised.bytes)["word/media/unchanged.bin"], parts["word/media/unchanged.bin"]);
});

test("requires manual editing of linked DOI text and signed or protected DOCX files", () => {
  const parts = unzipSync(practiceDocx());
  const source = strFromU8(parts["word/document.xml"]);
  parts["word/document.xml"] = strToU8(source.replace(
    "http://dx.doi.org/10.1234/practice.</w:t></w:r>",
    '</w:t></w:r><w:hyperlink w:anchor="example"><w:r><w:t>http://dx.doi.org/10.1234/practice.</w:t></w:r></w:hyperlink>'
  ));
  const findings = analyze(parseDocx(zipSync(parts))).findings;
  assert.equal(findings.find(item => item.id === "doi-format").fix, undefined);
  assert.equal(findings.find(item => item.id === "link-period").fix, undefined);
  parts["_xmlsignatures/sig1.xml"] = strToU8("<Signed/>");
  const signed = zipSync(parts);
  assert(parseDocx(signed).readOnly);
  assert.throws(() => applyDocxFixes(signed, findings), /protected or digitally signed/);
  delete parts["_xmlsignatures/sig1.xml"];
  parts["word/settings.xml"] = strToU8('<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    + '<w:documentProtection w:enforcement="1"/></w:settings>');
  assert(parseDocx(zipSync(parts)).readOnly);
});

test("offers an explicit link punctuation deletion while leaving ambiguous addresses for review", () => {
  const input = [
    "References",
    "Adams, A. (2022). A report. Press. https://doi.org/10.1234/practice(1).  ",
    "Baker, B. (2022). Another report. Example. https://example.org/report,",
    "Chen, C. (2022). A report. Example. https://example.org/search?q=practice.",
    "Diaz, D. (2022). A report. Example. https://example.org/report#note;",
    "Eames, E. (2022). A report. Example. https://example.org/report%2E",
    "Faulk, F. (2022). A report. Press. doi:10.1234/example;"
  ].join("\r\n");
  const findings = check(input).findings.filter(item => item.id === "link-period");
  const fixes = findings.filter(item => item.replacement);
  assert.equal(findings.length, 5);
  assert.deepEqual(fixes.map(item => item.replacement.locator.text), [
    "https://doi.org/10.1234/practice(1).", "https://example.org/report,", "doi:10.1234/example;"
  ]);
  const revised = applyTextFixes(input, fixes);
  assert.equal(revised, input.replace("practice(1).  ", "practice(1)  ").replace("/report,", "/report").replace("example;", "example"));
  assert.equal(check(revised).findings.filter(item => item.fix === "link-period").length, 0);
});

test("removes a period in a separate DOCX run without modifying the adjacent hyperlink", () => {
  const parts = unzipSync(practiceDocx());
  const link = "https://doi.org/10.1234/practice";
  const relations = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const source = strFromU8(parts["word/document.xml"]).replace(
    "http://dx.doi.org/10.1234/practice.</w:t></w:r>",
    '</w:t></w:r><w:hyperlink xmlns:r="' + relations + '" r:id="rIdLink"><w:r><w:t>'
    + link + '</w:t></w:r></w:hyperlink><w:r><w:t>.</w:t></w:r>'
  );
  parts["word/document.xml"] = strToU8(source);
  parts["word/_rels/document.xml.rels"] = strToU8(strFromU8(parts["word/_rels/document.xml.rels"])
    .replace("</Relationships>", '<Relationship Id="rIdLink" Type="' + relations + '/hyperlink" Target="'
      + link + '" TargetMode="External"/></Relationships>'));
  const bytes = zipSync(parts);
  const item = analyze(parseDocx(bytes)).findings.find(finding => finding.fix === "link-period");
  assert.equal(item.replacement.before, ".");
  const revised = applyDocxFixes(bytes, [item]);
  const updated = unzipSync(revised.bytes);
  assert.deepEqual(updated["word/_rels/document.xml.rels"], parts["word/_rels/document.xml.rels"]);
  assert(strFromU8(updated["word/document.xml"]).includes("<w:t>" + link + "</w:t></w:r></w:hyperlink>"));
  assert(!ids(analyze(parseDocx(revised.bytes))).has("link-period"));
});

test("offers exact ampersand edits in parenthetical citations, preserving narrative and group names", () => {
  const input = "Smith and Jones (2020) agree (see Smith and Jones, 2020; Chen and Yang, 2021, p. 4). "
    + "The other source is (Research and Development, 2020).\nReferences\n"
    + "Research and Development. (2020). A report. Press.";
  const findings = check(input).findings.filter(item => item.fix === "citation-ampersand");
  assert.equal(findings.length, 2);
  assert.equal(findings[0].replacement.locator.text, "Smith and Jones, 2020");
  const revised = applyTextFixes(input, findings);
  assert.match(revised, /^Smith and Jones \(2020\) agree \(see Smith & Jones, 2020; Chen & Yang, 2021, p\. 4\)/);
  assert(revised.includes("(Research and Development, 2020)"));
});

test("alphabetizes references, with author and date tie-breakers, without moving surrounding text", () => {
  const input = [
    "Body", "References", "Smith, J., & Lee, P. (2010). First. Press.",
    "The annual report. (2015). Website.", "",
    "Smith, J. (2020). A title. Press.", "Smith, J. (n.d.). Another title. Press.", "Appendix A", "Keep this"
  ].join("\r\n");
  const sorted = sortTextReferences(input);
  assert.deepEqual(sorted.split("\r\n"), [
    "Body", "References", "The annual report. (2015). Website.", "Smith, J. (n.d.). Another title. Press.", "",
    "Smith, J. (2020). A title. Press.", "Smith, J., & Lee, P. (2010). First. Press.", "Appendix A", "Keep this"
  ]);
  assert.equal(planReferenceSort(paragraphsFromText(sorted)), undefined);
  assert.equal(planReferenceSort(paragraphsFromText(input.replace("Website.", "Website.\nContinuation"))), undefined);
});

test("sorts DOCX paragraph markup, keeping each entry’s runs and package relationships", () => {
  const parts = unzipSync(practiceDocx());
  const xml = strFromU8(parts["word/document.xml"]).replace("Rivera, T. (2020). Practice and learning. Harbor Press.",
    'Rivera, T. (2020). </w:t></w:r><w:r><w:rPr><w:i/></w:rPr><w:t>Practice and learning</w:t></w:r><w:r><w:t>. Harbor Press.');
  parts["word/document.xml"] = strToU8(xml);
  const result = sortDocxReferences(zipSync(parts));
  const updated = unzipSync(result.bytes);
  const output = strFromU8(updated["word/document.xml"]);
  assert(output.indexOf("Morgan, A.") < output.indexOf("Rivera, T."));
  assert.match(output, /<w:i\/><\/w:rPr><w:t>Practice and learning<\/w:t>/);
  assert.deepEqual(updated["word/_rels/document.xml.rels"], parts["word/_rels/document.xml.rels"]);
  const entries = result.model.paragraphs.slice(-2).map(paragraph => paragraph.text);
  const reversed = sortReferenceRangeOoxml(xml.replace(/<w:body>[\s\S]*?(?=<w:p><w:r><w:t xml:space="preserve">Rivera, T\.)/u, "<w:body>"),
    [entries[1], entries[0]], [1, 0]);
  assert(reversed.indexOf("Morgan, A.") < reversed.indexOf("Rivera, T."));
});

test("shows candidates from the existing list and suggests source details even with no list", () => {
  const report = check("Rivera (2022) described the results (Morgan & Li, 2023).\nReferences\n"
    + "Rivera, T. (2020). A similar report. Press.\nMorgan, A., & Lee, P. (2023). Another report. Press.");
  const missing = report.findings.filter(item => item.id === "missing-reference");
  assert.equal(missing.length, 2);
  assert.deepEqual(missing[0].suggestion.names, ["Morgan", "Li"]);
  assert.match(missing[0].suggestion.candidates[0].text, /Morgan, A\., & Lee, P\./);
  assert.equal(missing[1].suggestion.date, "2022");
  assert.match(missing[1].suggestion.candidates[0].text, /Rivera, T\. \(2020\)/);
  const noList = check("Rivera (2022) described the results.").findings.find(item => item.id === "missing-reference");
  assert.deepEqual(noList.suggestion, { authors: "Rivera", date: "2022", names: ["Rivera"], candidates: [] });
  const typo = check("Rivra (2020) described the results.\nReferences\nRivera, T. (2020). A report. Press.")
    .findings.find(item => item.id === "missing-reference");
  assert.match(typo.suggestion.candidates[0].text, /Rivera, T\./);
});
