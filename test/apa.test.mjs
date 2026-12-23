import assert from "node:assert/strict";
import test from "node:test";
import { DOMParser } from "@xmldom/xmldom";
import { unzipSync, strFromU8 } from "fflate";
import { analyze, paragraphsFromText } from "../src/core/apa.mjs";
import { parseDocx, parseFlatOoxml } from "../src/core/ooxml.mjs";
import { practiceDocx } from "../scripts/practice.mjs";

globalThis.DOMParser = DOMParser;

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
