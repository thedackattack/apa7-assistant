import { analyze, applyTextFixes, checkerVersion, fixLabels, insertTextReference, paragraphsFromText, planReferenceSort, sortTextReferences } from "../core/apa.mjs";
import { addDocxReference, applyDocxFixes, maxDocxBytes, parseDocx, sortDocxReferences } from "../core/ooxml.mjs";
import { formatReference } from "../core/references.mjs";
import { addWordReference, applyWordFixes, canApplyWordFix, readWordDocument, selectWordParagraph, sortWordReferences } from "./word.mjs";

const mode = document.body.dataset.mode;
const ui = Object.fromEntries(Array.from(document.querySelectorAll("[id]"), element => [element.id, element]));
const footer = document.querySelector("footer");
const versionLabel = element("span", "Version " + checkerVersion);
versionLabel.id = "checker-version";
footer.insertBefore(versionLabel, footer.querySelector("a"));
const practice = [
  "Study habits and attention",
  "Rivera (2022) described a connection between regular practice and attention.",
  "A second study reached a similar conclusion (Morgan and Li, 2023).",
  "",
  "Works Cited",
  "Rivera, T. (2020). Practice and learning. Harbor Press.",
  "Morgan, A., & Li, P. (2023). Attention in daily life. Learning Review, 8(2), 5–12. doi:10.1234/practice"
].join("\n");

const layoutChecklist = [
  "Confirm one readable font throughout, with APA exceptions for specific content.",
  "Review heading levels, first-line indents, and the right-aligned page numbers.",
  "Start the reference list on a new page and verify italics and the details for each source type."
];
const profileChecklist = {
  student: "Check the title page for the title, author, affiliation, course, instructor, and due date. Check your assignment for any abstract or running-head requirement.",
  professional: "Check the title page, running head, author note, and any abstract or keywords required by the publication.",
  excerpt: "Compare the excerpt’s formatting and citation choices with the surrounding paper."
};

let current;
let origin;
let report;
let docx;
let previous;
let revisedText = false;
let downloadUrl;
let bulk = [];
let busy = false;
let wordReady = false;
let shown = 0;
let pendingFindings = [];
let reviewKeys = new Map();
const reviewed = new Set();
const batchSize = 40;

function setStatus(message, error = false) {
  ui.status.textContent = message;
  ui.status.dataset.error = error;
}

function element(tag, text, className) {
  const node = document.createElement(tag);
  if (text) node.textContent = text;
  if (className) node.className = className;
  return node;
}

function setBusy(value) {
  busy = value;
  ui.scan.disabled = value;
  ui.profile.disabled = value;
  ui.draft.disabled = value;
  ui.sample.disabled = value;
  ui.file.disabled = value;
  ui.selection.disabled = value;
  ui.copy.disabled = value;
  ui.more.disabled = value;
  ui["apply-all"].disabled = value;
  ui["sort-references"].disabled = value;
  ui["undo-fix"].disabled = value;
  ui["copy-text"].disabled = value;
  ui["reference-fields"].disabled = value;
  updateReferenceDestination();
  for (const button of ui.findings.querySelectorAll("button")) button.disabled = value;
}

function invalidate() {
  current = undefined;
  origin = undefined;
  report = undefined;
  docx = undefined;
  previous = undefined;
  revisedText = false;
  clearDownload();
  ui.report.hidden = true;
  ui["reference-context"].hidden = true;
  updateReferenceDestination();
  setStatus("");
}

function clearDownload() {
  if (downloadUrl) URL.revokeObjectURL(downloadUrl);
  downloadUrl = undefined;
  ui["download-docx"].removeAttribute("href");
}

function canApply(item) {
  if (!item.fix || current.readOnly) return false;
  if (origin === "text") return Boolean(item.replacement);
  if (origin === "word") return canApplyWordFix(current, item);
  return item.section !== undefined || current.paragraphs[item.paragraph]?.canFormat;
}

function updateFixActions() {
  bulk = report.findings.filter(item => canApply(item) && item.fix !== "link-period" && (origin !== "word" || !item.replacement));
  ui["apply-all"].hidden = bulk.length < 2;
  ui["apply-all"].textContent = "Apply " + bulk.length + (origin === "word" ? " formatting fixes" : " available fixes");
  const canSort = origin !== "word" || Office.context.requirements.isSetSupported("WordApi", "1.3");
  ui["sort-references"].hidden = !canSort || current.readOnly || !planReferenceSort(current.paragraphs);
  ui["undo-fix"].hidden = !previous;
  ui["copy-text"].hidden = !revisedText || origin !== "text";
  ui["download-docx"].hidden = !downloadUrl || origin !== "file";
  ui["fix-actions"].hidden = [...ui["fix-actions"].children].every(control => control.hidden);
}

function getReviewKeys(model, findings) {
  const counts = new Map();
  const keys = new Map();
  for (const item of findings) {
    if (item.level !== "review") continue;
    // Match findings across refreshes even if an edit moved the paragraph.
    const signature = JSON.stringify([item.id, model.paragraphs[item.paragraph]?.text, item.excerpt]);
    const occurrence = (counts.get(signature) ?? 0) + 1;
    counts.set(signature, occurrence);
    keys.set(item, signature + ":" + occurrence);
  }
  return keys;
}

function renderFindings(limit = batchSize) {
  pendingFindings = report.findings.filter(item => !reviewed.has(reviewKeys.get(item)));
  const reviewedCount = report.findings.length - pendingFindings.length;
  ui["fix-count"].textContent = pendingFindings.filter(item => item.level === "fix").length;
  ui["review-count"].textContent = pendingFindings.filter(item => item.level === "review").length;
  ui["reviewed-summary"].textContent = reviewedCount
    ? reviewedCount + (reviewedCount === 1 ? " item marked reviewed." : " items marked reviewed.")
      + " Click Check Word document to see them again."
    : "";
  shown = 0;
  ui.findings.replaceChildren();
  appendFindings(limit);
}

function updateReport(model, modelOrigin) {
  current = model;
  origin = modelOrigin;
  report = analyze(model, ui.profile.value);
  reviewKeys = origin === "word" ? getReviewKeys(model, report.findings) : new Map();
  ui["citation-count"].textContent = report.citationCount;
  const coverage = model.formatted ? (model.partial ? "Body formatting" : "Document formatting") : "Text checks";
  ui.scope.textContent = coverage + " · " + report.referenceCount
    + (report.referenceCount === 1 ? " reference entry found" : " reference entries found");
  ui["reference-empty"].hidden = Boolean(report.referenceCount);
  updateReferenceDestination();
  ui.checklist.replaceChildren(...[
    profileChecklist[report.profile],
    ...layoutChecklist,
    "Verify quotations, citation completeness, and source details against the original works."
  ].map(text => element("li", text)));
  ui.report.hidden = false;
  updateFixActions();
  renderFindings();

  if (!report.paragraphCount) {
    setStatus("No readable body text was found.");
  } else if (model.partial) {
    setStatus("Word provided body formatting. Verify page margins manually.");
  } else if (!model.formatted) {
    setStatus("Plain text check complete. Open a .docx for layout checks.");
  } else if (model.readOnly) {
    setStatus("This document is protected or digitally signed. You can review its findings here.");
  } else {
    setStatus("Document check complete.");
  }
}

function makeFinding(item) {
  const row = element("article", "", "finding");
  row.dataset.level = item.level;
  row.append(
    element("p", [item.level === "fix" ? "Change" : "Review", item.label].filter(Boolean).join(" · "), "finding-meta"),
    element("h3", item.title),
    element("p", item.guidance)
  );
  if (item.excerpt) row.append(element("blockquote", item.excerpt));
  if (item.suggestion?.candidates.length) {
    row.append(element("p", "Possible matches in the reference list"));
    for (const candidate of item.suggestion.candidates) {
      row.append(element("blockquote", candidate.label + " · " + candidate.text.slice(0, 280)));
    }
  }
  if (item.replacement) {
    const { before, after, locator } = item.replacement;
    if (item.fix === "link-period") {
      row.append(element("blockquote", locator.text + " → " + locator.text.slice(0, -before.length)));
    } else {
      row.append(element("p", "“" + before.trimEnd() + "” → “" + after + "”"));
    }
  }
  const controls = element("div", "", "finding-actions");
  if (item.paragraph !== undefined && origin === "word") {
    const find = element("button", "Find in Word");
    find.type = "button";
    find.addEventListener("click", () => work(async () => {
      await selectWordParagraph(current, item);
      setStatus("Paragraph selected in Word.");
    }));
    controls.append(find);
  }
  if (canApply(item)) {
    const apply = element("button", fixLabels[item.fix]);
    apply.type = "button";
    apply.addEventListener("click", () => applyFixes([item]));
    controls.append(apply);
  }
  if (item.suggestion) {
    const start = element("button", "Start reference");
    start.type = "button";
    start.addEventListener("click", () => openReferenceBuilder(item.suggestion));
    controls.append(start);
  }
  if (reviewKeys.has(item)) {
    const confirm = element("button", "Mark reviewed", "mark-reviewed");
    confirm.type = "button";
    confirm.addEventListener("click", () => {
      if (busy) return;
      const position = pendingFindings.indexOf(item);
      reviewed.add(reviewKeys.get(item));
      renderFindings(shown);
      const next = ui.findings.children[Math.min(position, ui.findings.children.length - 1)];
      const focus = next?.querySelector(".mark-reviewed") ?? next?.querySelector("button, a") ?? ui["reviewed-summary"];
      focus.focus();
    });
    controls.append(confirm);
  }
  const link = element("a", "APA guidance ↗");
  link.href = item.source;
  link.target = "_blank";
  link.rel = "noreferrer";
  controls.append(link);
  row.append(controls);
  return row;
}

function appendFindings(limit = batchSize) {
  if (!pendingFindings.length) {
    const message = report.findings.length ? "No findings remain for this check."
      : "No findings from the automated checks. Review the checklist before submitting.";
    ui.findings.append(element("p", message, "empty"));
  } else {
    const visible = pendingFindings.slice(shown, shown + limit);
    ui.findings.append(...visible.map(makeFinding));
    shown += visible.length;
  }
  ui.more.hidden = shown >= pendingFindings.length;
}

async function work(action) {
  if (busy) return;
  setBusy(true);
  setStatus("Reading document…");
  try {
    await action();
  } catch (error) {
    setStatus(error.message || "The check could not be completed.", true);
  } finally {
    setBusy(false);
  }
}

function setDocxDownload() {
  clearDownload();
  if (!docx.revised) return;
  downloadUrl = URL.createObjectURL(new Blob([docx.bytes], {
    type: "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
  }));
  ui["download-docx"].href = downloadUrl;
  ui["download-docx"].download = docx.name.replace(/\.docx$/iu, "-APA7.docx");
}

function showRevisedCopy(revised) {
  previous = { docx, current };
  docx = { ...docx, bytes: revised.bytes, revised: true };
  setDocxDownload();
  updateReport(revised.model, "file");
}

function showRevisedDraft(text) {
  const paragraphs = paragraphsFromText(text);
  previous = { text: ui.draft.value, revisedText };
  ui.draft.value = text;
  revisedText = true;
  updateReport({ paragraphs }, "text");
}

function applyFixes(items) {
  return work(async () => {
    const message = items.length === 1 ? "Applied 1 fix." : "Applied " + items.length + " fixes.";
    if (origin === "word") {
      const fresh = await readWordDocument();
      if (fresh.readOnly || JSON.stringify(fresh.paragraphs) !== JSON.stringify(current.paragraphs)
        || JSON.stringify(fresh.sections) !== JSON.stringify(current.sections)) {
        updateReport(fresh, "word");
        throw new Error("The document changed. Review the updated findings before applying fixes.");
      }
      const before = report.findings;
      await applyWordFixes(fresh, items);
      invalidate();
      const updated = await readWordDocument();
      const remaining = analyze(updated, ui.profile.value).findings;
      const unresolved = items.some(item => {
        const same = result => result.id === item.id && result.paragraph === item.paragraph && result.section === item.section;
        return item.replacement ? remaining.filter(same).length >= before.filter(same).length : remaining.some(same);
      });
      updateReport(updated, "word");
      setStatus(unresolved ? "Word still reports a selected issue. Review the updated results." : message + " Use Word’s Undo to reverse the edit.", unresolved);
    } else if (origin === "file") {
      showRevisedCopy(applyDocxFixes(docx.bytes, items));
      setStatus(message + " Download the revised copy to save it.");
    } else {
      showRevisedDraft(applyTextFixes(ui.draft.value, items));
      setStatus(message + " Copy the revised text when you’re ready.");
    }
  });
}

ui["sort-references"].addEventListener("click", () => work(async () => {
  if (origin === "word") {
    await sortWordReferences();
    updateReport(await readWordDocument(), "word");
    setStatus("References alphabetized. Use Word’s Undo to reverse the edit.");
  } else if (origin === "file") {
    showRevisedCopy(sortDocxReferences(docx.bytes));
    setStatus("References alphabetized. Download the revised copy to save it.");
  } else {
    showRevisedDraft(sortTextReferences(ui.draft.value));
    setStatus("References alphabetized.");
  }
}));

function updateReferenceDestination() {
  ui["reference-submit"].textContent = mode === "word" ? "Add to Word"
    : origin === "file" ? "Add to .docx copy" : "Add to draft";
  ui["reference-submit"].disabled = busy || current?.readOnly || (mode === "word" && !wordReady);
}

function referenceFields() {
  return Object.fromEntries(new FormData(ui["reference-form"]));
}

function updateReferencePreview() {
  ui["reference-error"].textContent = "";
  const preview = ui["reference-preview"];
  try {
    const reference = formatReference(referenceFields());
    ui["reference-preview-text"].replaceChildren(...reference.segments.map(({ text, italic }) =>
      italic ? element("em", text) : document.createTextNode(text)));
    preview.hidden = false;
  } catch {
    preview.hidden = true;
  }
  ui["reference-copy"].disabled = preview.hidden;
}

function updateReferenceFields() {
  const type = ui["reference-type"].value;
  const webpage = type === "webpage";
  ui["reference-journal-fields"].hidden = type !== "journal";
  ui["reference-book-fields"].hidden = type !== "book";
  ui["reference-date-label"].textContent = webpage ? "Publication date" : "Publication year";
  ui["reference-date"].placeholder = webpage ? "2024 or 2024-03-18" : "2024";
  ui["reference-source-label"].textContent = webpage ? "Website name (optional)"
    : type === "book" ? "Publisher" : "Journal name";
  ui["reference-source"].required = !webpage;
  ui["reference-link-label"].textContent = webpage ? "Webpage URL" : "DOI or URL (optional)";
  ui["reference-link"].required = webpage;
  updateReferencePreview();
}

function openReferenceBuilder(suggestion) {
  if (busy) return;
  ui["reference-builder"].open = true;
  const context = ui["reference-context"];
  context.hidden = !suggestion;
  if (suggestion) {
    context.textContent = "The citation gives " + suggestion.authors + ", " + suggestion.date
      + ". Verify the full author list, publication date, title, and source before adding the entry.";
    if (!ui["reference-authors"].value && suggestion.names.length) {
      ui["reference-authors"].value = suggestion.names.map(name => name + ", ").join("\n");
    }
    if (!ui["reference-date"].value && /^(?:\d{4}[a-z]?|n\.d\.(?:-[a-z])?)$/iu.test(suggestion.date)) {
      ui["reference-date"].value = suggestion.date;
    }
    updateReferencePreview();
  }
  ui["reference-type"].focus();
}

ui["reference-open"].addEventListener("click", () => openReferenceBuilder());
ui["reference-type"].addEventListener("change", updateReferenceFields);
ui["reference-form"].addEventListener("input", updateReferencePreview);
ui["reference-copy"].addEventListener("click", () => work(async () => {
  await navigator.clipboard.writeText(ui["reference-preview-text"].textContent);
  setStatus("Reference copied.");
}));
ui["reference-form"].addEventListener("submit", event => {
  event.preventDefault();
  if (busy) return;
  const fields = referenceFields();
  void work(async () => {
    try {
      const reference = formatReference(fields);
      if (mode === "word") {
        await addWordReference(reference);
        updateReport(await readWordDocument(), "word");
      } else if (origin === "file") {
        showRevisedCopy(addDocxReference(docx.bytes, reference));
      } else {
        showRevisedDraft(insertTextReference(ui.draft.value, reference));
      }
      setStatus(origin === "file" ? "Reference added. Download the revised copy to save it." : "Reference added.");
      ui["reference-form"].reset();
      ui["reference-type"].value = fields.type;
      ui["reference-context"].hidden = true;
    } catch (error) {
      ui["reference-error"].textContent = error.message;
      setStatus("");
    }
  }).then(() => {
    if (!ui["reference-error"].textContent) {
      updateReferenceFields();
      ui["reference-authors"].focus();
    }
  });
});

ui["apply-all"].addEventListener("click", () => applyFixes(bulk));
ui["undo-fix"].addEventListener("click", () => {
  const saved = previous;
  previous = undefined;
  if (origin === "file") {
    docx = saved.docx;
    setDocxDownload();
    updateReport(saved.current, "file");
  } else {
    ui.draft.value = saved.text;
    revisedText = saved.revisedText;
    updateReport({ paragraphs: paragraphsFromText(saved.text) }, "text");
  }
  setStatus("Last change undone.");
});
ui["copy-text"].addEventListener("click", () => work(async () => {
  await navigator.clipboard.writeText(ui.draft.value);
  setStatus("Revised text copied.");
}));

function selectedText(maxLength) {
  const focused = document.activeElement;
  if ((focused instanceof HTMLTextAreaElement || focused instanceof HTMLInputElement)
    && typeof focused.selectionStart === "number" && focused.selectionEnd > focused.selectionStart) {
    return focused.value.slice(focused.selectionStart, Math.min(focused.selectionEnd, focused.selectionStart + maxLength + 1));
  }
  return window.getSelection()?.toString().slice(0, maxLength + 1) ?? "";
}

function checkText() {
  return work(() => {
    if (!ui.draft.value.trim()) throw new Error("Paste some paper text or open a .docx file to check.");
    if (origin !== "text") invalidate();
    updateReport({ paragraphs: paragraphsFromText(ui.draft.value) }, "text");
  });
}

ui.profile.addEventListener("change", () => {
  if (current) updateReport(current, origin);
});
ui.more.addEventListener("click", () => appendFindings());
ui.copy.addEventListener("click", () => work(async () => {
  const lines = pendingFindings.map(item =>
    [item.title + (item.label ? " (" + item.label + ")" : ""), item.guidance, item.excerpt, item.source].filter(Boolean).join("\n")
  );
  await navigator.clipboard.writeText(["APA 7 Assistant v" + checkerVersion, ui.scope.textContent, ...lines, "Manual checklist",
    ...Array.from(ui.checklist.children, item => "• " + item.textContent)].join("\n\n"));
  setStatus("Report copied.");
}));

if (mode === "word") {
  ui.scan.textContent = "Check Word document";
  ui["input-help"].textContent = "Check the active document, then choose the fixes to apply in Word.";
  if (globalThis.Office) {
    Office.onReady(({ host }) => {
      if (host !== Office.HostType.Word || !Office.context.requirements.isSetSupported("WordApi", "1.1")) {
        setStatus("Open this add-in in a supported Microsoft Word client.", true);
        return;
      }
      wordReady = true;
      ui.scan.disabled = false;
      updateReferenceDestination();
    }).catch(() => setStatus("Word could not start the add-in. Reopen the task pane to retry.", true));
  } else {
    setStatus("Word’s add-in runtime did not load. Check your connection and reopen the task pane.", true);
  }
  ui.scan.addEventListener("click", () => work(async () => {
    reviewed.clear();
    invalidate();
    updateReport(await readWordDocument(), "word");
  }));
} else {
  ui["browser-input"].hidden = false;
  ui.upload.hidden = false;
  ui.scan.disabled = false;
  ui["input-help"].textContent = "Paste or select text for citation checks. Open a .docx (up to 25 MB) to check formatting too.";
  ui.draft.addEventListener("input", invalidate);
  ui.sample.addEventListener("click", () => {
    invalidate();
    ui.draft.value = practice;
    void checkText();
  });
  ui.scan.addEventListener("click", checkText);
  ui.file.addEventListener("change", () => {
    const file = ui.file.files[0];
    ui.file.value = "";
    if (!file) return;
    void work(async () => {
      invalidate();
      if (!/\.docx$/iu.test(file.name) || file.size > maxDocxBytes) throw new Error("Choose a .docx file up to 25 MB.");
      const bytes = new Uint8Array(await file.arrayBuffer());
      const model = parseDocx(bytes);
      docx = { bytes, name: file.name };
      updateReport(model, "file");
      if (!model.readOnly) setStatus("Checked " + file.name + ".");
    });
  });
  if (mode === "extension") {
    ui.selection.hidden = false;
    ui.selection.addEventListener("click", () => work(async () => {
      let results;
      try {
        const [tab] = await chrome.tabs.query({ active: true, currentWindow: true });
        const readSelection = target => chrome.scripting.executeScript({
          target: { tabId: tab.id, ...target }, func: selectedText, args: [ui.draft.maxLength]
        });
        results = await readSelection({});
        if (!results.some(entry => entry.result?.trim())) {
          results = await readSelection({ allFrames: true }).catch(() => results);
        }
      } catch {
        throw new Error("This page restricts extension access. Copy the text and paste it here.");
      }
      const selected = results.map(entry => entry.result).find(value => value?.trim());
      if (!selected) throw new Error("Select text on the page first. If it is inside a restricted editor, copy and paste it here.");
      const paragraphs = paragraphsFromText(selected);
      invalidate();
      ui.draft.value = selected;
      updateReport({ paragraphs }, "text");
    }));
  } else {
    ui["input-help"].textContent = "Paste text for citation checks. Open a .docx (up to 25 MB) to check formatting too.";
  }
}

updateReferenceDestination();
updateReferenceFields();
