import { planReferenceInsertion, planReferenceSort } from "../core/apa.mjs";
import { maxDocxBytes, parseDocx, parseFlatOoxml, referenceOoxml, sortReferenceRangeOoxml } from "../core/ooxml.mjs";

async function officeResult(call) {
  return new Promise((resolve, reject) => call(result => {
    if (result.status === Office.AsyncResultStatus.Succeeded) resolve(result.value);
    else reject(new Error(result.error?.message ?? "Word could not read this document."));
  }));
}

async function readFile() {
  const file = await officeResult(callback =>
    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 1024 * 1024 }, callback)
  );
  try {
    if (file.size > maxDocxBytes) throw new Error("Use a Word document up to 25 MB.");
    const bytes = new Uint8Array(file.size);
    let offset = 0;
    for (let index = 0; index < file.sliceCount; index += 1) {
      const slice = await officeResult(callback => file.getSliceAsync(index, callback));
      const data = new Uint8Array(slice.data);
      bytes.set(data, offset);
      offset += data.length;
    }
    if (offset !== bytes.length) throw new Error("Word returned an incomplete document snapshot.");
    return parseDocx(bytes);
  } finally {
    await officeResult(callback => file.closeAsync(callback)).catch(() => {});
  }
}

export async function readWordDocument() {
  if (Office.context.requirements.isSetSupported("CompressedFile", "1.1")) {
    try {
      return await readFile();
    } catch (error) {
      // Some Word hosts and protected documents disallow compressed document access.
      const fallback = await readWordBody().catch(() => { throw error; });
      return { ...fallback, partial: true };
    }
  }
  const fallback = await readWordBody();
  return { ...fallback, partial: true };
}

function readWordBody() {
  return Word.run(async context => {
    const result = context.document.body.getOoxml();
    await context.sync();
    const document = parseFlatOoxml(result.value);
    return { ...document, sections: [] };
  });
}

export function canApplyWordFix(document, item) {
  if (item.fix === "margins") return Office.context.requirements.isSetSupported("WordApiDesktop", "1.3");
  return item.fix && document.paragraphs[item.paragraph]?.canFormat;
}

function clean(text) {
  return text.replace(/[\r\n\v]+/gu, "\n").trim();
}

function locateParagraphs(snapshot, paragraphs) {
  const live = paragraphs.map(paragraph => clean(paragraph.text));
  const expected = snapshot.paragraphs.map(paragraph => clean(paragraph.text));
  // Word can expose extra paragraphs in tables or content controls.
  const sameOrder = live.length === expected.length && live.every((text, index) => text === expected[index]);
  if (sameOrder) return index => paragraphs[index];
  const byText = new Map();
  for (const [index, text] of live.entries()) {
    byText.set(text, byText.has(text) ? null : paragraphs[index]);
  }
  return index => byText.get(expected[index]);
}

export function selectWordParagraph(document, item) {
  return Word.run(async context => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items/text");
    await context.sync();
    const target = locateParagraphs(document, paragraphs.items)(item.paragraph);
    if (!target) throw new Error("Word could not uniquely locate this paragraph. Find it using the excerpt in the report.");
    target.select();
    await context.sync();
  });
}

export async function sortWordReferences() {
  const document = await readWordDocument();
  const plan = planReferenceSort(document.paragraphs);
  if (!plan || document.readOnly) throw new Error("An editable reference list with one paragraph per entry is needed to sort.");
  return Word.run(async context => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items/text");
    await context.sync();
    const locate = locateParagraphs(document, paragraphs.items);
    const first = locate(plan.slots[0]);
    const last = locate(plan.slots.at(-1));
    if (!first || !last) throw new Error("Word could not locate the reference list. Run the check again.");
    const range = first.getRange(Word.RangeLocation.whole).expandTo(last.getRange(Word.RangeLocation.whole));
    const xml = range.getOoxml();
    await context.sync();
    const expected = plan.slots.map(key => document.paragraphs[key].text.trim());
    const order = plan.ordered.map(key => plan.slots.indexOf(key));
    range.insertOoxml(sortReferenceRangeOoxml(xml.value, expected, order), Word.InsertLocation.replace);
    await context.sync();
  });
}

export async function addWordReference(reference) {
  const document = await readWordDocument();
  if (document.readOnly) throw new Error("Open an editable copy to add a reference.");
  const plan = planReferenceInsertion(document.paragraphs, reference);
  const key = plan.before ?? plan.after;
  return Word.run(async context => {
    const body = context.document.body;
    const paragraphs = body.paragraphs;
    let entry;
    if (key !== undefined) {
      paragraphs.load("items/text");
      await context.sync();
      const target = locateParagraphs(document, paragraphs.items)(key);
      if (!target || !document.paragraphs[key].canFormat) {
        throw new Error("Word could not locate an editable place for this reference. You can copy the preview into the document.");
      }
      const location = plan.before === undefined ? Word.InsertLocation.after : Word.InsertLocation.before;
      const placeholder = target.insertParagraph("", location);
      if (plan.heading) {
        placeholder.insertOoxml(referenceOoxml(reference, plan), Word.InsertLocation.replace);
      } else {
        entry = placeholder;
        for (const segment of reference.segments) {
          const range = entry.insertText(segment.text, Word.InsertLocation.end);
          range.font.bold = false;
          range.font.italic = segment.italic;
        }
      }
    } else {
      body.insertOoxml(referenceOoxml(reference, plan), Word.InsertLocation.end);
    }

    // Word can retain the destination's paragraph properties for the last paragraph it inserts.
    if (!entry) {
      paragraphs.load("items/text");
      await context.sync();
      entry = paragraphs.items.find(paragraph => clean(paragraph.text) === reference.text);
      if (!entry) throw new Error("Word inserted the content but could not identify the new entry. Review the reference in the document.");
    }
    for (const kind of ["alignment", "reference-indent", "reference-spacing", "double-spacing"]) {
      formatParagraph(entry, kind);
    }
    await context.sync();
  });
}

function formatParagraph(paragraph, kind) {
  switch (kind) {
    case "reference-heading":
      paragraph.alignment = Word.Alignment.centered;
      paragraph.font.bold = true;
      break;
    case "reference-indent":
      paragraph.leftIndent = 36;
      paragraph.firstLineIndent = -36;
      break;
    case "reference-spacing":
      paragraph.spaceBefore = 0;
      paragraph.spaceAfter = 0;
      break;
    case "double-spacing":
      paragraph.lineSpacing = 24;
      break;
    case "alignment":
      paragraph.alignment = Word.Alignment.left;
      break;
    default:
      throw new Error("This finding requires manual review.");
  }
}

export function applyWordFixes(document, findings) {
  return Word.run(async context => {
    const body = context.document.body.paragraphs;
    const sections = context.document.sections;
    const needsParagraphs = findings.some(item => item.paragraph !== undefined);
    const needsSections = findings.some(item => item.fix === "margins");
    if (needsParagraphs) body.load("items/text");
    if (needsSections) sections.load("items");
    await context.sync();

    if (needsSections && sections.items.length !== document.sections.length) {
      throw new Error("The document sections changed. Run the check again.");
    }
    const locate = needsParagraphs ? locateParagraphs(document, body.items) : undefined;
    const changes = findings.map(item => ({
      item,
      target: item.fix === "margins" ? sections.items[item.section] : locate(item.paragraph)
    }));
    if (changes.some(({ target }) => !target)) {
      throw new Error("Word could not uniquely locate every paragraph. Use the individual buttons for other findings.");
    }

    const replacements = changes.filter(({ item }) => item.replacement).map(({ target, item }) => {
      const { before, after, locator } = item.replacement;
      const trailing = item.fix === "link-period";
      const results = target.search(trailing ? before : locator?.text ?? before, { matchCase: true });
      results.load("items/text");
      return { before, after, locator, trailing, results, paragraph: document.paragraphs[item.paragraph] };
    });
    if (replacements.length) await context.sync();
    for (const replacement of replacements) {
      const { before, locator, trailing, results, paragraph } = replacement;
      if (!locator || trailing) continue;
      const occurrence = paragraph.text.slice(0, locator.start).split(locator.text).length - 1;
      if (results.items.length !== paragraph.text.split(locator.text).length - 1
        || results.items[occurrence]?.text !== locator.text) {
        throw new Error("Word could not locate this citation. Run the check again.");
      }
      replacement.results = results.items[occurrence].search(before, { matchCase: true, matchWholeWord: true });
      replacement.results.load("items/text");
    }
    if (replacements.some(item => item.locator && !item.trailing)) await context.sync();
    const edits = replacements.map(({ before, after, trailing, results, paragraph }) => {
      const count = trailing ? paragraph.text.split(before).length - 1 : 1;
      const range = results.items.at(-1);
      if (results.items.length !== count || range?.text !== before) {
        throw new Error("Word could not uniquely locate the text to replace. Edit this finding manually.");
      }
      return { range, after };
    });

    for (const { item, target } of changes) {
      if (item.fix === "margins") {
        const setup = target.pageSetup;
        setup.topMargin = 72;
        setup.rightMargin = 72;
        setup.bottomMargin = 72;
        setup.leftMargin = 72;
      } else if (!item.replacement) {
        formatParagraph(target, item.fix);
      }
    }
    for (const { after, range } of edits) {
      if (after) range.insertText(after, Word.InsertLocation.replace);
      else range.delete();
    }
    await context.sync();
  });
}
