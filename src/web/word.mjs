import { maxDocxBytes, parseDocx, parseFlatOoxml } from "../core/ooxml.mjs";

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

function clean(text) {
  return text.replace(/[\r\n\v]+/gu, "\n").trim();
}

export function actOnWordParagraph(document, finding, fix) {
  return Word.run(async context => {
    const paragraphs = context.document.body.paragraphs;
    paragraphs.load("items/text");
    await context.sync();

    const expected = document.paragraphs.find(paragraph => paragraph.key === finding.paragraph);
    const matches = paragraphs.items.filter(paragraph => clean(paragraph.text) === clean(expected.text));
    if (matches.length !== 1) throw new Error("Word could not uniquely locate this paragraph. Find it using the excerpt in the report.");
    const target = matches[0];

    if (fix) {
      const position = paragraphs.items.indexOf(target);
      const nearestBoundary = paragraphs.items.slice(0, position)
        .filter(paragraph => /^(?:references?|works cited|bibliography|reference list|appendix(?: [a-z])?|table \d+|figure \d+|footnotes)[.:]?$/iu.test(paragraph.text.trim()))
        .pop();
      const heading = /^(?:references?|works cited|bibliography|reference list)[.:]?$/iu;
      if (finding.fix === "reference-heading" && heading.test(target.text.trim())) {
        target.alignment = Word.Alignment.centered;
        target.font.bold = true;
      } else if (finding.fix === "reference-indent" && nearestBoundary && heading.test(nearestBoundary.text.trim())) {
        target.leftIndent = 36;
        target.firstLineIndent = -36;
      } else {
        throw new Error("The reference section changed. Check the document again before applying a fix.");
      }
    } else {
      target.select();
    }
    await context.sync();
  });
}
