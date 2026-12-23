const style = "https://apastyle.apa.org/style-grammar-guidelines";
const sources = {
  paper: style + "/paper-format",
  references: style + "/paper-format/reference-list",
  citations: style + "/citations/basic-principles",
  doi: style + "/references/dois-urls"
};
const referenceLabels = /^(reference|references|works cited|bibliography|reference list)[.:]?$/iu;
const endOfReferences = /^(appendix(?: [a-z])?|table \d+|figure \d+|footnotes)$/iu;
const year = "(?:[12]\\d{3}[a-z]?|n\\.d\\.(?:-[a-z])?|in press)";
const surname = "(?:(?:da|de|del|di|du|la|van|von|der) )*\\p{Lu}[\\p{L}\\p{M}'’.-]*";
const narrative = new RegExp(
  "(?<![\\p{L}\\p{M}\\p{N}])(" + surname + "(?: et al\\.| (?:and|&) " + surname + ")?)\\s+\\((" + year + ")(?:,\\s*[^()]*)?\\)", "gu"
);
const parenthetical = new RegExp("^(.+?)\\s*,\\s*(" + year + ")(?=\\s*(?:,|$))", "iu");
const datedEntry = new RegExp("^(.+?)\\s+\\((" + year + ")(?:,\\s*[^()]*)?\\)\\.\\s+\\S", "iu");
const legacyDoi = /(?:^|\s)(doi:\s*|https?:\/\/dx\.doi\.org\/|http:\/\/doi\.org\/|doi\.org\/)(?=10\.\d{4,9}\/\S+\s*$)/iu;

export const fixLabels = {
  "reference-label": "Rename to References",
  "doi-format": "Update DOI link",
  "reference-heading": "Center and bold",
  "reference-indent": "Apply hanging indent",
  "reference-spacing": "Remove extra spacing",
  "double-spacing": "Apply double spacing",
  alignment: "Align left",
  margins: "Set one-inch margins"
};

export const textLimit = 500_000;

export function paragraphsFromText(text) {
  if (text.length > textLimit) throw new Error("Use up to 500,000 characters of plain text.");
  return text.split(/\r\n?|\n/u).map((line, key) => ({ text: line, key, label: "Line " + (key + 1) }));
}

export function replaceText(text, { start, before, after }) {
  if (text.slice(start, start + before.length) !== before) throw new Error("The text changed. Check it again before applying a fix.");
  return text.slice(0, start) + after + text.slice(start + before.length);
}

export function applyTextFixes(text, findings) {
  const lines = text.split(/(\r\n?|\n)/u);
  for (const item of findings) {
    const index = item.paragraph * 2;
    lines[index] = replaceText(lines[index], item.replacement);
  }
  return lines.join("");
}

function normalizeAuthor(author) {
  return author.normalize("NFKD").replace(/\p{M}/gu, "").replace(/['’]/gu, "")
    .replace(/^[\s“”"]+|[\s“”".]+$/gu, "").replace(/\s+/gu, " ").toLowerCase();
}

function referenceAuthor(author) {
  return author.match(/^(.+?),\s+\p{Lu}\./u)?.[1] ?? author;
}

function referenceSection(content) {
  const index = content.findIndex(paragraph => referenceLabels.test(paragraph.text.trim()));
  const heading = content[index];
  const following = heading ? content.slice(index + 1) : [];
  const boundary = following.findIndex(paragraph => endOfReferences.test(paragraph.text.trim()));
  return { index, heading, entries: boundary === -1 ? following : following.slice(0, boundary) };
}

export function planReferenceInsertion(paragraphs, reference) {
  const content = paragraphs.filter(paragraph => paragraph.text.trim());
  const { heading, entries } = referenceSection(content);
  if (entries.some(paragraph => paragraph.text.trim() === reference.text)) {
    throw new Error("This reference is already in the list.");
  }
  if (!heading) {
    const boundary = content.find(paragraph => /^(?:appendix(?: [a-z])?|footnotes)$/iu.test(paragraph.text.trim()));
    return { before: boundary?.key, heading: true, pageBreak: Boolean(content.length && boundary !== content[0]) };
  }
  const author = normalizeAuthor(reference.sortAuthor);
  const before = entries.find(paragraph => {
    const existing = paragraph.text.trim().match(datedEntry);
    return existing && normalizeAuthor(referenceAuthor(existing[1])).localeCompare(author, "en") > 0;
  });
  return before ? { before: before.key } : { after: (entries.at(-1) ?? heading).key };
}

export function insertTextReference(text, reference) {
  const plan = planReferenceInsertion(paragraphsFromText(text), reference);
  const newline = text.match(/\r\n?|\n/u)?.[0] ?? "\n";
  const lines = text ? text.split(/\r\n?|\n/u) : [];
  const newLines = plan.heading ? ["References", reference.text] : [reference.text];
  if (plan.before !== undefined) {
    if (plan.heading) {
      if (lines[plan.before - 1]?.trim()) newLines.unshift("");
      newLines.push("");
    }
    lines.splice(plan.before, 0, ...newLines);
  } else if (plan.after !== undefined) {
    lines.splice(plan.after + 1, 0, ...newLines);
  } else {
    if (lines.at(-1)?.trim()) lines.push("");
    lines.push(...newLines);
  }
  return lines.join(newline);
}

function makeKey(author, date) {
  return normalizeAuthor(author) + "|" + date.toLowerCase();
}

function citationKeys(authors, date) {
  const withoutEtAl = authors.replace(/\s+et al\.?$/iu, "");
  const first = withoutEtAl.split(/\s+(?:&|and)\s+/iu)[0];
  const group = first.match(/^(.+?)\s+\[([^\]]+)\]$/u);
  return [...new Set((group ? group.slice(1) : [first, withoutEtAl]).map(name => makeKey(name, date)))];
}

function findCitations(paragraph) {
  const citations = [];
  for (const match of paragraph.text.matchAll(/\(([^()]+)\)/gu)) {
    for (const part of match[1].split(/;\s*/u)) {
      if (/\bpersonal communication\b/iu.test(part)) continue;
      const parsed = part.trim().replace(/^(?:e\.g\.,|see also|see)\s+/iu, "").match(parenthetical);
      if (!parsed || !/^[\p{Lu}\p{N}“"]/u.test(parsed[1]) || parsed[1].includes(",")) continue;
      citations.push({
        keys: citationKeys(parsed[1], parsed[2]), excerpt: part.trim(),
        connector: /\s+and\s+/iu.test(parsed[1]), paragraph, kind: "parenthetical"
      });
    }
  }
  for (const match of paragraph.text.matchAll(narrative)) {
    const authors = match[1];
    if (/^(?:In|By|Since|Until|During|From|Between|Figure|Table|Appendix|Chapter|Study)$/u.test(authors)) continue;
    if (/\bpersonal communication\b/iu.test(match[0])) continue;
    citations.push({
      keys: citationKeys(authors, match[2]), excerpt: match[0],
      connector: /\s+&\s+/u.test(authors), paragraph, kind: "narrative"
    });
  }
  return citations;
}

function finding(report, id, level, title, guidance, source, paragraph, fix, excerpt) {
  report.findings.push({
    id, level, title, guidance, source: sources[source],
    label: paragraph?.label, paragraph: paragraph?.key, fix,
    excerpt: (excerpt ?? paragraph?.text?.trim())?.slice(0, 230)
  });
}

function suggestReplacement(item, paragraph, start, before, after, fix = item.id) {
  const end = start + before.length;
  if (paragraph.format && !paragraph.editableText?.some(([first, last]) => start >= first && end <= last)) return;
  item.fix = fix;
  item.replacement = { start, before, after };
}

function inspectReferences(report, heading, entries, citations, excerptOnly) {
  const parsed = [];
  let previousAuthor;
  for (const paragraph of entries) {
    const text = paragraph.text.trim();
    const entry = text.match(datedEntry);
    if (entry) {
      const author = referenceAuthor(entry[1]);
      const sortKey = normalizeAuthor(author);
      if (previousAuthor && previousAuthor.localeCompare(sortKey, "en") > 0) {
        finding(report, "reference-order", "review", "Review alphabetical order",
          "Sort by the first author’s surname, group name, or the title of a work without an author.", "references", paragraph);
      }
      previousAuthor = sortKey;
      parsed.push({ paragraph, key: makeKey(author, entry[2]) });
    } else {
      finding(report, "reference-date", "review", "Reference date or entry structure",
        "Check the author, date, title, and source. APA uses (n.d.) when the date is unavailable.", "references", paragraph);
    }

    const doi = paragraph.text.match(legacyDoi);
    if (doi) {
      finding(report, "doi-format", "fix", "Use the current DOI link format",
        "Format the DOI as https://doi.org/ followed by its identifier.", "doi", paragraph);
      const prefix = doi[1];
      suggestReplacement(report.findings.at(-1), paragraph, doi.index + doi[0].length - prefix.length,
        prefix, "https://doi.org/");
    }
    if (/https?:\/\/\S+\.$/iu.test(text)) {
      finding(report, "link-period", "review", "Check the period after this link",
        "Omit trailing punctuation after a DOI or URL unless it belongs to the identifier.", "doi", paragraph);
    }

    const format = paragraph.format;
    if (format?.leftIndent !== undefined && format?.firstLineIndent !== undefined
      && (format.leftIndent !== 720 || format.firstLineIndent !== -720)) {
      finding(report, "hanging-indent", "fix", "Use a half-inch hanging indent",
        "Keep the first line at the left margin and indent the following lines by 0.5 inches.",
        "references", paragraph, entry ? "reference-indent" : undefined);
    }
    if (format?.before > 0 || format?.after > 0) {
      finding(report, "reference-spacing", "fix", "Remove extra space between references",
        "Keep the list double-spaced with paragraph spacing before and after set to 0 pt.",
        "references", paragraph, entry ? "reference-spacing" : undefined);
    }
  }

  if (heading.format && ((heading.format.alignment && heading.format.alignment !== "center")
    || heading.format.bold === false)) {
    finding(report, "reference-heading-format", "fix", "Center and bold the reference heading",
      "Apply centered alignment and bold to the reference heading.",
      "references", heading, heading.editableText?.length ? "reference-heading" : undefined);
  }

  report.referenceCount = entries.length;
  if (excerptOnly || !parsed.length) return;
  const referenceKeys = new Set(parsed.map(entry => entry.key));
  const citationKeys = new Set(citations.flatMap(citation => citation.keys));
  const unmatched = new Set();
  for (const citation of citations) {
    if (citation.keys.some(key => referenceKeys.has(key)) || unmatched.has(citation.keys[0])) continue;
    unmatched.add(citation.keys[0]);
    finding(report, "missing-reference", "review", "Possible missing reference",
      "Check that the author and year match an entry. Abbreviations and unusual citation formats may need manual matching.",
      "citations", citation.paragraph, undefined, citation.excerpt);
  }
  if (citations.length) {
    for (const entry of parsed) {
      if (citationKeys.has(entry.key)) continue;
      finding(report, "uncited-reference", "review", "No matching citation detected",
        "Look for a matching in-text citation or check whether an exception applies.", "references", entry.paragraph);
    }
  }
}

function inspectLayout(report, paragraphs, sections, referenceHeading) {
  sections.forEach((margins, index) => {
    const incorrect = Object.entries(margins).filter(([, value]) => value !== 1440).map(([side]) => side);
    if (incorrect.length) {
      finding(report, "margins", "fix", "Set one-inch page margins",
        "Check the " + incorrect.join(", ") + " margin settings in Word under Layout → Margins.",
        "paper", { label: "Section " + (index + 1) }, "margins");
      report.findings.at(-1).section = index;
    }
  });

  for (const paragraph of paragraphs) {
    const format = paragraph.format;
    if (!format || paragraph.isDisplay || /^(?:table|figure) \d+(?:\s|$)/iu.test(paragraph.text.trim())) continue;
    if (format.line !== undefined && (format.line !== 480 || format.lineRule !== "auto")) {
      finding(report, "double-spacing", "fix", "Check double line spacing",
        "Use Word’s 2.0 line spacing for ordinary text and references. Review any exceptions for display material.",
        "paper", paragraph, "double-spacing");
    }
    if (paragraph !== referenceHeading && ["both", "distribute", "justify"].includes(format.alignment)) {
      finding(report, "alignment", "fix", "Use left alignment for body text",
        "Set ordinary body text flush left with a ragged right margin.", "paper", paragraph, "alignment");
    }
  }
}

export function analyze({ paragraphs, sections = [], formatted = false }, profile = "student") {
  const excerptOnly = profile === "excerpt";
  const content = paragraphs.filter(paragraph => paragraph.text.trim());
  const report = { formatted, profile, paragraphCount: content.length, citationCount: 0, referenceCount: 0, findings: [] };
  if (!content.length) return report;

  const { index, heading, entries } = referenceSection(content);
  const body = heading ? content.slice(0, index) : content;
  const citations = body.flatMap(findCitations);
  report.citationCount = citations.length;

  for (const citation of citations) {
    if (!citation.connector) continue;
    finding(report, "author-connector", "review", "Check the connector between authors",
      citation.kind === "parenthetical"
        ? "APA uses & between two authors inside parentheses."
        : "APA uses “and” between two authors in narrative citations.",
      "citations", citation.paragraph, undefined, citation.excerpt);
  }

  if (heading) {
    const label = heading.text.trim();
    if (label !== "References" && !(label === "Reference" && entries.length === 1)) {
      finding(report, "reference-heading", "fix", "Check the reference section label",
        "Use “References” as the section heading. “Reference” is also acceptable for a single entry.",
        "references", heading);
      if (entries.some(entry => datedEntry.test(entry.text.trim()))) {
        suggestReplacement(report.findings.at(-1), heading, heading.text.indexOf(label), label, "References", "reference-label");
      }
    }
    if (!entries.length && !excerptOnly) {
      finding(report, "empty-reference-list", "review", "Reference section is empty",
        "Add entries for the retrievable works you cite.", "references", heading);
    }
    inspectReferences(report, heading, entries, citations, excerptOnly);
  } else if (citations.length && !excerptOnly) {
    finding(report, "missing-reference-list", "review", "No reference list detected",
      "A paper citing retrievable sources normally needs a reference list. If you are checking a fragment, choose Excerpt.",
      "references");
  }

  if (formatted) inspectLayout(report, content, excerptOnly ? [] : sections, heading);
  return report;
}
