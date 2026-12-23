export const checkerVersion = "__APP_VERSION__";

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
const oneAuthor = new RegExp("^" + surname + "$", "u");
const authorPair = new RegExp("^(" + surname + ")\\s+(and|&)\\s+(" + surname + ")$", "du");
const narrative = new RegExp(
  "(?<![\\p{L}\\p{M}\\p{N}])(" + surname + "(?: et al\\.| (?:and|&) " + surname + ")?)\\s+\\((" + year + ")(?:,\\s*[^()]*)?\\)", "gu"
);
const parenthetical = new RegExp("^(.+?)\\s*,\\s*(" + year + ")(?=\\s*(?:,|$))", "iu");
const datedEntry = new RegExp("^(.+?)\\s+\\((" + year + ")(,\\s*[^()]*)?\\)\\.\\s+(\\S.*)$", "isu");
const personalAuthors = /(?:^|,\s*(?:&\s*)?|(?:…|\. \. \.)\s+)([^,]+),\s+((?:\p{Lu}\.(?:[-–]?\s*)?)+)/gu;
const legacyDoi = /(?:^|\s)(doi:\s*|https?:\/\/dx\.doi\.org\/|http:\/\/doi\.org\/|doi\.org\/)(?=10\.\d{4,9}\/\S+\s*$)/iu;
const trailingLink = /(?:^|\s)((?:https?:\/\/|(?:doi:\s*|(?:dx\.)?doi\.org\/)10\.\d{4,9}\/)[^\s<>"“”]+)([.,;])\s*$/iu;

export const fixLabels = {
  "reference-label": "Rename to References",
  "doi-format": "Update DOI link",
  "link-period": "Remove trailing punctuation",
  "reference-heading": "Center and bold",
  "reference-indent": "Apply hanging indent",
  "reference-spacing": "Remove extra spacing",
  "citation-ampersand": "Replace and with &",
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
  for (const item of [...findings].sort((first, second) => second.replacement.start - first.replacement.start)) {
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

function sortName(text) {
  return normalizeAuthor(text).replace(/^(?:a|an|the)\s+/u, "").replace(/[^\p{L}\p{N}]/gu, "");
}

function describeReference(paragraph) {
  const match = paragraph.text.trim().match(datedEntry);
  if (!match) return undefined;
  const authors = [...match[1].matchAll(personalAuthors)].map(author => [author[1], author[2].trim()]);
  return { paragraph, author: referenceAuthor(match[1]), authors, date: match[2].toLowerCase(),
    detail: match[3] ?? "", title: match[4] };
}

const months = ["January", "February", "March", "April", "May", "June",
  "July", "August", "September", "October", "November", "December"];

function compareReferences(first, second) {
  const compare = (a, b) => sortName(a).localeCompare(sortName(b), "en");
  const firstAuthors = first.authors.length ? first.authors : [[first.author, ""]];
  const secondAuthors = second.authors.length ? second.authors : [[second.author, ""]];
  for (let i = 0; i < Math.min(firstAuthors.length, secondAuthors.length); i += 1) {
    const byAuthor = compare(firstAuthors[i][0], secondAuthors[i][0]) || compare(firstAuthors[i][1], secondAuthors[i][1]);
    if (byAuthor) return byAuthor;
  }
  const dateOrder = value => value.startsWith("n.d.") ? 0 : Number.parseInt(value, 10) || Infinity;
  const dateDetail = value => {
    const [, month, day] = value.match(/^,\s*(\p{L}+)(?:\s+(\d+))?/u) ?? [];
    return (months.indexOf(month) + 1) * 32 + (Number(day) || 0);
  };
  return firstAuthors.length - secondAuthors.length
    || dateOrder(first.date) - dateOrder(second.date)
    || dateDetail(first.detail) - dateDetail(second.detail)
    || compare(first.title, second.title)
    || first.date.localeCompare(second.date, "en");
}

function referenceSection(content) {
  const index = content.findIndex(paragraph => referenceLabels.test(paragraph.text.trim()));
  const heading = content[index];
  const following = heading ? content.slice(index + 1) : [];
  const boundary = following.findIndex(paragraph => endOfReferences.test(paragraph.text.trim()));
  return { index, heading, entries: boundary === -1 ? following : following.slice(0, boundary) };
}

export function planReferenceSort(paragraphs) {
  const { entries } = referenceSection(paragraphs.filter(paragraph => paragraph.text.trim()));
  if (entries.length < 2) return undefined;
  const parsed = entries.map(describeReference);
  const slots = entries.map(paragraph => paragraph.key);
  const unrecognized = parsed.some(entry => !entry);
  if (unrecognized || entries.some(paragraph => paragraph.canReorder === false)) return undefined;
  const ordered = [...parsed].sort(compareReferences).map(entry => entry.paragraph.key);
  return ordered.some((key, index) => key !== slots[index]) ? { slots, ordered } : undefined;
}

export function sortTextReferences(text) {
  const plan = planReferenceSort(paragraphsFromText(text));
  if (!plan) throw new Error("No reference entries are ready to sort. Keep each entry on one line.");
  const lines = text.split(/(\r\n?|\n)/u);
  const ordered = plan.ordered.map(key => lines[key * 2]);
  plan.slots.forEach((key, index) => { lines[key * 2] = ordered[index]; });
  return lines.join("");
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
    for (const part of match[1].matchAll(/[^;]+/gu)) {
      if (/\bpersonal communication\b/iu.test(part[0])) continue;
      const content = part[0].trimStart().replace(/^(?:e\.g\.,|see also|see)\s+/iu, "");
      const parsed = content.match(parenthetical);
      if (!parsed || !/^[\p{Lu}\p{N}“"]/u.test(parsed[1]) || parsed[1].includes(",")) continue;
      const start = match.index + 1 + part.index + part[0].length - content.length;
      const pair = parsed[1].match(authorPair);
      citations.push({
        keys: citationKeys(parsed[1], parsed[2]), excerpt: part[0].trim(),
        authors: parsed[1], date: parsed[2].toLowerCase(), pair,
        connector: pair?.[2] === "and", paragraph, kind: "parenthetical",
        locator: { start, text: parsed[0] }
      });
    }
  }
  for (const match of paragraph.text.matchAll(narrative)) {
    const authors = match[1];
    if (/^(?:In|By|Since|Until|During|From|Between|Figure|Table|Appendix|Chapter|Study)$/u.test(authors)) continue;
    if (/\bpersonal communication\b/iu.test(match[0])) continue;
    citations.push({
      keys: citationKeys(authors, match[2]), excerpt: match[0],
      authors, date: match[2].toLowerCase(), pair: authors.match(authorPair),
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
  const editableTail = fix === "link-period" && start >= paragraph.editableTailFrom && end <= paragraph.text.length;
  if (paragraph.format && !editableTail
    && !paragraph.editableText?.some(([first, last]) => start >= first && end <= last)) return;
  item.fix = fix;
  item.replacement = { start, before, after };
}

function inspectReferences(report, heading, entries, citations, excerptOnly) {
  const parsed = [];
  let previousAuthor;
  for (const paragraph of entries) {
    const text = paragraph.text.trim();
    const entry = describeReference(paragraph);
    if (entry) {
      if (previousAuthor && compareReferences(previousAuthor, entry) > 0) {
        finding(report, "reference-order", "review", "Review alphabetical order",
          "Sort by the first author’s surname, group name, or the title of a work without an author.", "references", paragraph);
      }
      previousAuthor = entry;
      parsed.push({ ...entry, key: makeKey(entry.author, entry.date) });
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
    const link = paragraph.text.match(trailingLink);
    if (link) {
      const [, url, punctuation] = link;
      finding(report, "link-period", "review", "Check trailing punctuation after this link",
        "Omit trailing punctuation after a DOI or URL unless it belongs to the identifier.", "doi", paragraph);
      // A query, fragment, or sequence of punctuation may be part of the address itself.
      if (!/[?#]/u.test(url) && !/[.,;]$/u.test(url)) {
        const item = report.findings.at(-1);
        const start = paragraph.text.trimEnd().length - punctuation.length;
        suggestReplacement(item, paragraph, start, punctuation, "");
        if (item.replacement) item.replacement.locator = { start: start - url.length, text: url + punctuation };
      }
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
  if (excerptOnly) return;
  inspectCitationMatches(report, citations, parsed);
}

function matchingReference(citation, entry) {
  if (!citation.keys.includes(entry.key)) return false;
  if (!citation.pair || !entry.authors.length) return true;
  return entry.authors.length === 2
    && normalizeAuthor(entry.authors[1][0]) === normalizeAuthor(citation.pair[3]);
}

function nearbySurname(first, second) {
  if (first.length < 4 || second.length < 4 || Math.abs(first.length - second.length) > 1 || first === second) return false;
  const [longer, shorter] = first.length >= second.length ? [first, second] : [second, first];
  let difference = 0;
  while (difference < shorter.length && shorter[difference] === longer[difference]) difference += 1;
  return longer.slice(difference + 1) === shorter.slice(difference + (longer.length === shorter.length ? 1 : 0));
}

function inspectCitationMatches(report, citations, entries) {
  const unmatched = new Set();
  const byAuthor = new Map();
  const byDate = new Map();
  for (const entry of entries) {
    const key = normalizeAuthor(entry.author);
    if (!byAuthor.has(key)) byAuthor.set(key, []);
    byAuthor.get(key).push(entry);
    if (entry.authors.length) {
      if (!byDate.has(entry.date)) byDate.set(entry.date, []);
      byDate.get(entry.date).push(entry);
    }
  }
  const matched = new Set();
  for (const citation of citations) {
    const names = citation.keys.map(key => key.slice(0, key.lastIndexOf("|")));
    const candidates = [...new Set(names.flatMap(name => byAuthor.get(name) ?? []))];
    const matches = candidates.filter(entry => matchingReference(citation, entry));
    if (matches.length) {
      matches.forEach(entry => matched.add(entry));
      continue;
    }
    const citedAuthor = citation.authors.replace(/\s+et al\.?$/iu, "");
    const citedNames = citation.pair ? [citation.pair[1], citation.pair[3]] : oneAuthor.test(citedAuthor) ? [citedAuthor] : [];
    const key = makeKey(citation.pair ? citedNames.join(" & ") : citation.authors, citation.date);
    if (unmatched.has(key)) continue;
    unmatched.add(key);
    finding(report, "missing-reference", "review", "Possible missing reference",
      "Check that the author and year match an entry. Abbreviations and unusual citation formats may need manual matching.",
      "citations", citation.paragraph, undefined, citation.excerpt);
    report.findings.at(-1).suggestion = {
      authors: citation.authors,
      date: citation.date,
      names: citedNames,
      candidates: (candidates.length || !citedNames.length ? candidates
        : (byDate.get(citation.date) ?? []).filter(entry => nearbySurname(names[0], normalizeAuthor(entry.author))))
        .slice(0, 3).map(entry => ({ label: entry.paragraph.label, text: entry.paragraph.text.trim() }))
    };
  }
  if (citations.length) {
    for (const entry of entries) {
      if (matched.has(entry)) continue;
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
  const groupAuthors = new Set(entries.map(describeReference).filter(entry => entry && !entry.authors.length)
    .map(entry => normalizeAuthor(entry.author)));

  for (const citation of citations) {
    if (!citation.connector || groupAuthors.has(normalizeAuthor(citation.authors))) continue;
    finding(report, "author-connector", "review", "Check the connector between authors",
      citation.kind === "parenthetical"
        ? "APA uses & between two authors inside parentheses."
        : "APA uses “and” between two authors in narrative citations.",
      "citations", citation.paragraph, undefined, citation.excerpt);
    if (citation.kind === "parenthetical") {
      const item = report.findings.at(-1);
      const [start] = citation.pair.indices[2];
      suggestReplacement(item, citation.paragraph, citation.locator.start + start, citation.pair[2], "&", "citation-ampersand");
      if (item.replacement) item.replacement.locator = citation.locator;
    }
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
    inspectCitationMatches(report, citations, []);
  }

  if (formatted) inspectLayout(report, content, excerptOnly ? [] : sections, heading);
  return report;
}
