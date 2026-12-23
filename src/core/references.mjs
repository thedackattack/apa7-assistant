const months = ["January", "February", "March", "April", "May", "June",
  "July", "August", "September", "October", "November", "December"];

function sourceField(value) {
  return (value ?? "").replace(/[\s\u0000-\u001f\ufffe\uffff]+/gu, " ").trim();
}

function authorNames(lines) {
  return (lines ?? "").split(/\r?\n/u).map(sourceField).filter(Boolean).map(line => {
    const organization = line.replace(/^organization:\s*/iu, "");
    if (organization !== line) {
      if (!organization) throw new Error("Enter the full organization name after Organization:.");
      return { label: organization, family: organization, group: true };
    }
    const [family, ...rest] = line.split(",");
    if (!rest.length) return { label: line, family, group: true };
    const given = rest.join(",").trim();
    if (!family.trim() || !given || rest.length !== 1 || !/\p{L}/u.test(given)) {
      throw new Error("Enter individual authors as Last name, First name. Put each author on a separate line.");
    }
    const initials = given.split(/\s+/u).map(word => word.split(/[-‑]/u).map(part => {
      if (/^(?:\p{L}\p{M}*\.)+$/u.test(part)) return part.match(/\p{L}\p{M}*\./gu).join(" ").toUpperCase();
      const letter = part.match(/\p{L}\p{M}*/u)?.[0];
      return letter ? letter.toUpperCase() + "." : "";
    }).filter(Boolean).join("-")).filter(Boolean).join(" ");
    return { label: family.trim() + ", " + initials, family: family.trim(), group: false };
  });
}

function byline(authors) {
  const names = authors.map(author => author.label);
  if (names.length === 1) return names[0];
  if (names.length > 20) return names.slice(0, 19).join(", ") + ", … " + names.at(-1);
  return names.slice(0, -1).join(", ") + ", & " + names.at(-1);
}

function publicationDate(value, webpage) {
  if (!value) return "n.d.";
  if (/^n\.d\.(?:-[a-z])?$/iu.test(value)) return value.toLowerCase();
  const date = value.match(/^([12]\d{3}[a-z]?)(?:-(\d\d)(?:-(\d\d))?)?$/u);
  if (!date || (!webpage && date[2])) {
    throw new Error(webpage ? "Enter a date as YYYY, YYYY-MM, or YYYY-MM-DD." : "Enter the four-digit publication year.");
  }
  const [, year, month, day] = date;
  if (!month) return year;
  const monthName = months[Number(month) - 1];
  const lastDay = new Date(Date.UTC(Number.parseInt(year, 10), Number(month), 0)).getUTCDate();
  if (!monthName || (day && (Number(day) < 1 || Number(day) > lastDay))) {
    throw new Error("Enter a valid publication date.");
  }
  return year + ", " + monthName + (day ? " " + Number(day) : "");
}

function sourceLink(value, webpage) {
  if (!value && !webpage) return "";
  const doi = value.match(/^(?:(?:https?:\/\/)?(?:dx\.)?doi\.org\/|doi:\s*)?(10\.\d{4,9}\/[^\s<>"\\]+)$/iu);
  if (doi) return "https://doi.org/" + doi[1];
  try {
    const url = new URL(value);
    if (/^https?:$/u.test(url.protocol) && !url.username && !url.password && !/\s/u.test(value)) return value;
  } catch {
    // Show the same validation message for invalid and missing URLs.
  }
  throw new Error(webpage ? "Enter the webpage’s full URL, starting with https:// or http://." : "Enter a DOI or a full web URL.");
}

function period(text) {
  return /[.!?]$/u.test(text) ? "" : ".";
}

export function formatReference(fields) {
  const { type } = fields;
  const journal = type === "journal";
  const webpage = type === "webpage";
  if (!journal && !webpage && type !== "book") throw new Error("Choose a source type.");
  const title = sourceField(fields.title);
  if (!title) throw new Error("Enter the title as it appears on the source.");
  const source = sourceField(fields.source);
  if (!source && !webpage) throw new Error(journal ? "Enter the journal name." : "Enter the publisher.");

  const authors = authorNames(fields.authors);
  const date = "(" + publicationDate(sourceField(fields.date), webpage) + ").";
  const link = sourceLink(sourceField(fields.link), webpage);
  const segments = [];
  const add = (text, italic = false) => segments.push({ text, italic });
  const edition = !webpage && !journal ? sourceField(fields.edition).replace(/\bed$/iu, "ed.") : "";
  if (authors.length) {
    const names = byline(authors);
    add(names + period(names) + " " + date + " ");
  }
  add(title, !journal);
  if (edition) add(" (" + edition + ").");
  else add(period(title));
  if (!authors.length) add(" " + date);

  const samePublisher = authors.length === 1 && authors[0].group
    && source.toLocaleLowerCase("en") === authors[0].label.toLocaleLowerCase("en");
  if (journal) {
    const volume = sourceField(fields.volume);
    const issue = sourceField(fields.issue);
    const pages = sourceField(fields.pages).replace(/(\d)\s*-\s*(\d)/gu, "$1–$2");
    if (issue && !volume) throw new Error("Enter the volume when an issue number is provided.");
    add(" ");
    add(source + (volume ? ", " + volume : ""), true);
    if (issue) add("(" + issue + ")");
    if (pages) add(", " + pages);
    add(period(pages || (issue ? ")" : volume || source)));
  } else if (source && !samePublisher) {
    add(" " + source + period(source));
  }
  if (link) add(" " + link);

  return {
    segments: segments.filter(segment => segment.text),
    text: segments.map(segment => segment.text).join(""),
    sortAuthor: authors[0]?.family ?? title
  };
}
