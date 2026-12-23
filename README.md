# APA 7 Assistant

Review citations, references, and paper formatting with a Chrome or Edge extension and a Microsoft Word add-in. Checks run on your device. Choose **Student paper**, **Professional paper**, or **Excerpt** to get the relevant review checklist. Excerpt mode skips whole-paper checks for absent or unmatched references.

[Try it in your browser](https://thedackattack.github.io/apa7-assistant/demo/) · [Get the latest downloads](https://github.com/thedackattack/apa7-assistant/releases/latest) · [Report a problem](#report-a-problem)

## Chrome and Edge

1. Download **apa7-chromium.zip** from the latest release and extract it to a folder you can keep.
2. Open **chrome://extensions** in Chrome or **edge://extensions** in Edge. Turn on **Developer mode**, choose **Load unpacked**, and select the extracted folder containing **manifest.json**.
3. Open **APA 7 Assistant** from the extensions menu. Click **Load sample**, paste a draft and choose **Check text**, or select text on a webpage and choose **Use selected text**. Use **Open .docx** to check document formatting.
4. Use the buttons beside a finding or **Apply available fixes**. Copy the revised text or download the revised DOCX. Each download creates a copy, and **Undo last change** reverses the last set of browser edits.

To update, extract the new files into the same folder and click **Reload** on the extensions page. Use **Remove** on that page to uninstall. [Chrome instructions](https://developer.chrome.com/docs/extensions/get-started/tutorial/hello-world#load-unpacked) · [Edge instructions](https://learn.microsoft.com/microsoft-edge/extensions-chromium/getting-started/extension-sideloading)

## Microsoft Word

Download **apa7-word-manifest.xml** from the latest release. The manifest installs a task pane that loads over HTTPS from the project’s GitHub Pages site. Word or a Microsoft 365 organization can restrict sideloading.

- **Windows desktop.** Put the manifest in a shared folder for this add-in. In Word, go to **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs**. Add the folder’s UNC path as a catalog, enable **Show in Menu**, and restart Word. Choose the add-in from **My Add-ins → Shared Folder**. Current Word builds put **My Add-ins** under **Home → Add-ins**. [Microsoft’s Windows instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/create-a-network-shared-folder-catalog-for-task-pane-and-content-add-ins)
- **Mac desktop.** Copy the manifest to **~/Library/Containers/com.microsoft.Word/Data/Documents/wef**, creating the folder if needed. Restart Word, open a document, then choose **Home → Add-ins → APA 7 Assistant**. Remove the manifest and restart Word to uninstall. [Microsoft’s Mac instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac)
- **Word for the web.** Open a document and choose **Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in**, then select the manifest. The upload command depends on your account and organization. [Microsoft’s web instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing)

On Windows, you can also sideload the downloaded manifest with Microsoft’s development CLI. With Node.js installed, run the following command in the folder containing the manifest.

~~~sh
npx --yes office-addin-dev-settings@4.0.1 sideload apa7-word-manifest.xml desktop --app word
~~~

Open a document and find **APA 7 Assistant** on the **Home** ribbon or under **Add-ins**. Choose **Check Word document**, then use the fix buttons in the report. **Apply formatting fixes** applies the available formatting in one step. Word applies text replacements individually and refreshes the findings after each change.

Choose **Mark reviewed** to hide a review item from the current report. The review count reflects the items still pending. Click **Check Word document** again to show reviewed items that the checker still flags.

For a first check, open **apa7-practice.docx** from the release. It contains a narrow margin, incorrect spacing, a plain reference heading, missing hanging indents, an older DOI format, and a citation/reference year mismatch. If Word provides only a body snapshot, the report prompts you to verify page margins manually.

## Add a reference

Open **Add a reference**, choose **Journal article**, **Book**, or **Webpage**, and enter the details from your source. Review the APA 7 preview, then add the entry or copy it. The formatter accepts individual or organization authors, a DOI or URL, and sources with no credited author or publication date.

The checker creates a **References** section when needed and can add more entries to the same list. In Word and DOCX copies, new entries use italics where needed, double line spacing, and a half-inch hanging indent. In the browser, use **Copy revised text** or **Download revised .docx** to take the updated draft with you. [APA Style reference examples](https://apastyle.apa.org/style-grammar-guidelines/references/examples/)

- **Replace and with &** changes the connector in a recognized two-author parenthetical citation. Word and DOCX offer the edit for text they can safely replace.
- **Alphabetize references** sorts an out-of-order list with one recognizable entry per paragraph or pasted line. Sort field-managed bibliographies in your citation manager. In Word, the button requires WordApi 1.3.
- **Start reference** uses the author and date information available in the citation. The report can show possible matches from the current reference list. Verify the source and fill in any missing information before adding it.
- **Remove trailing punctuation** previews and removes a stray period, comma, or semicolon after a DOI or URL. Apply it from the individual finding when the mark is outside the identifier. Punctuation inside a hyperlink, a URL query, or a fragment stays available for manual review. [APA Style guidance on reference entries](https://apastyle.apa.org/style-grammar-guidelines/references/basic-principles)

## Report a problem

Search the [existing issues](https://github.com/thedackattack/apa7-assistant/issues) first. If you find the same problem, add your setup or reproduction steps to that issue. Otherwise, [open a new GitHub issue](https://github.com/thedackattack/apa7-assistant/issues/new).

Include the following details so someone can reproduce the problem.

- **Checker version.** Look for **Version** in the footer. **Copy report** includes it too. If the footer has no version label, mention that in the issue.
- **How you’re using it.** Say whether you’re using Word desktop, Word for the web, the Chrome or Edge extension, or the web demo. Include your operating system and Word or browser version if available. Mention whether you installed the release or built it locally, and whether you checked a `.docx`, pasted text, or a webpage selection.
- **Steps to reproduce.** List what you opened, the **Paper type** you selected, and which buttons you clicked. Mention if the problem also happens with **Load sample** or **apa7-practice.docx**.
- **Expected and actual behavior.** Describe what you expected and what happened. Include the exact finding or error text and say whether it happens every time.

GitHub issues are public. Use a short, anonymized example and remove private details from any screenshots, documents, or reports you attach.

## Run both from source

Install Node.js 22.13 or newer, then run:

~~~sh
git clone https://github.com/thedackattack/apa7-assistant.git
cd apa7-assistant
npm ci
npm test
npm run build
~~~

- Load **dist/chromium** as an unpacked extension.
- Run **npm run serve -- --demo** to try the web checker at **http://localhost:3001/demo/**.
- For a locally hosted Word task pane, run **npm run word:cert** to install and trust Microsoft’s localhost development certificate. Run **npm run serve** and leave it running. Use **dist/word-local/manifest.xml** with the Word sideload instructions above. Remove the previous installation before switching manifest URLs. For the CLI, use **npx --yes office-addin-dev-settings@4.0.1 unregister apa7-word-manifest.xml** with the manifest you had registered. Word loads its Office runtime from Microsoft’s CDN. [Microsoft’s Word add-in testing guide](https://learn.microsoft.com/en-us/office/dev/add-ins/quickstarts/word-quickstart-yo)
- Run **npm run word:manifest** to validate the built Word manifest with Microsoft’s validator.

The checker uses document text and formatting in memory. The browser extension uses temporary access to the current tab to import selected text. The Word add-in uses read/write permission to read the active document and apply requested formatting edits. The project has no document upload endpoint, analytics, or account system.

## What it checks

- **Text.** Common author–date citations, probable citation/reference mismatches, reference-list labels and alphabetical order, and DOI/URL formatting.
- **Word documents.** Readable DOCX body paragraphs, section margins when available, double spacing, justified text, and reference heading and entry formatting.
- **Available fixes.** One-inch margins, double line spacing, left alignment for justified text, reference-heading centering and bold, hanging indents, extra spacing between entries, standard reference labels, and plain-text DOI prefixes. In Word, section margin changes require a supported desktop build. Text replacements require a match the checker can safely locate. Linked DOIs, field-generated text, citation matches, and source accuracy may need manual review.
- **Manual review.** Title pages, page numbers, heading levels, fonts, italics, quotations, tables, figures, and source accuracy. The matcher uses author and year heuristics. Uncommon sources, group abbreviations, ambiguous author/year combinations, and complex Word layouts may require manual review.

Use the report alongside your assignment or publication requirements. This is an independent project. [APA Style paper format](https://apastyle.apa.org/style-grammar-guidelines/paper-format) · [APA Style reference list setup](https://apastyle.apa.org/style-grammar-guidelines/paper-format/reference-list) · [APA Style citation guidance](https://apastyle.apa.org/style-grammar-guidelines/citations/basic-principles)

[MIT License](LICENSE)
