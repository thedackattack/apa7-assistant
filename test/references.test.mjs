import assert from "node:assert/strict";
import test from "node:test";
import { DOMParser, XMLSerializer } from "@xmldom/xmldom";
import { unzipSync, zipSync, strFromU8, strToU8 } from "fflate";
import { analyze, insertTextReference, paragraphsFromText } from "../src/core/apa.mjs";
import { addDocxReference, parseDocx } from "../src/core/ooxml.mjs";
import { formatReference } from "../src/core/references.mjs";
import { practiceDocx } from "../scripts/practice.mjs";

globalThis.DOMParser = DOMParser;
globalThis.XMLSerializer = XMLSerializer;

const book = formatReference({
  type: "book", authors: "Rivera, Taylor A.", date: "2022",
  title: "Practice and learning", source: "Harbor Press", edition: "2nd ed."
});

test("formats books, journal articles, and webpages with appropriate italics and DOI links", () => {
  assert.equal(book.text, "Rivera, T. A. (2022). Practice and learning (2nd ed.). Harbor Press.");
  assert.deepEqual(book.segments.filter(segment => segment.italic).map(segment => segment.text), ["Practice and learning"]);
  const journal = formatReference({
    type: "journal", authors: "Ng, Alice\nSilva, Ana-Maria", date: "2024",
    title: "Practice at home", source: "Journal of Learning", volume: "8", issue: "2", pages: "5-12",
    link: "doi:10.1234/example"
  });
  assert.equal(journal.text, "Ng, A., & Silva, A.-M. (2024). Practice at home. Journal of Learning, 8(2), 5–12. https://doi.org/10.1234/example");
  assert.deepEqual(journal.segments.filter(segment => segment.italic).map(segment => segment.text), ["Journal of Learning, 8"]);
  const webpage = formatReference({
    type: "webpage", authors: "Example Organization", date: "2024-02-29", title: "Field notes",
    source: "Example Organization", link: "https://example.org/notes"
  });
  assert.equal(webpage.text, "Example Organization. (2024, February 29). Field notes. https://example.org/notes");
});

test("handles sources with missing authors or dates and validates input", () => {
  const webpage = { type: "webpage", title: "What changed?", source: "Example", link: "https://example.org" };
  assert.equal(formatReference(webpage).text, "What changed? (n.d.). Example. https://example.org");
  assert.throws(() => formatReference({ ...webpage, date: "2023-02-29" }), /valid publication date/);
  assert.throws(() => formatReference({ ...webpage, link: "example.org" }), /full URL/);
  assert.throws(() => formatReference({ type: "journal", title: "Title", source: "Journal", issue: "3" }), /volume/);
});

test("starts a text reference list before an appendix, reuses empty headings, and avoids duplicates", () => {
  const body = "Rivera (2022) described the results.\r\n\r\nAppendix A\r\nQuestionnaire";
  const checked = insertTextReference(body, book);
  assert.equal(checked, "Rivera (2022) described the results.\r\n\r\nReferences\r\n" + book.text + "\r\n\r\nAppendix A\r\nQuestionnaire");
  assert.equal(analyze({ paragraphs: paragraphsFromText(checked) }).referenceCount, 1);
  assert.equal(insertTextReference("Draft\n\nReferences\n", book), "Draft\n\nReferences\n" + book.text + "\n");
  assert.throws(() => insertTextReference(checked, book), /already in the list/);
});

test("adds a formatted DOCX entry and creates only one heading when adding more sources", () => {
  const parts = unzipSync(practiceDocx());
  const main = strFromU8(parts["word/document.xml"]);
  const intro = main.slice(0, main.indexOf("<w:p>", main.indexOf("reached a similar conclusion")));
  parts["word/document.xml"] = strToU8(intro + main.slice(main.indexOf("<w:sectPr>")));
  const missingReferences = zipSync(parts);
  const first = addDocxReference(missingReferences, book);
  const second = addDocxReference(first.bytes, formatReference({
    type: "webpage", authors: "Anders, Sam", title: "Practice < check & learn", link: "https://example.org/learn"
  }));
  const model = parseDocx(second.bytes);
  assert.equal(model.paragraphs.filter(paragraph => paragraph.text === "References").length, 1);
  const [heading, webpage, entry] = model.paragraphs.slice(-3);
  assert.equal(heading.format.alignment, "center");
  assert.equal(heading.format.bold, true);
  assert.equal(webpage.text, "Anders, S. (n.d.). Practice < check & learn. https://example.org/learn");
  assert.equal(entry.text, book.text);
  assert.deepEqual([entry.format.leftIndent, entry.format.firstLineIndent, entry.format.line], [720, -720, 480]);
  assert.match(strFromU8(unzipSync(second.bytes)["word/document.xml"]), /pageBreakBefore/);
  assert.equal(analyze(parseDocx(missingReferences)).referenceCount, 0);
});
