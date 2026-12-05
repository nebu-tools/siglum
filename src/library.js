// Reference libraries: BibTeX, RIS, CSL-JSON, PubMed/MEDLINE, Web of Science,
// CSV and more via Pinakes (WebAssembly), returning CSL-JSON items.
// Every item carries its citation key as `id`.

import { loadPinakes, getPinakes } from "#pinakes";

export { loadPinakes };

const FORMAT_BY_EXT = {
  ris: "ris",
  bib: "bibtex",
  json: "csl-json",
  nbib: "medline",
  xml: "pubmed-xml",
  csv: "csv",
};

const EXT_BY_FORMAT = {
  "csl-json": "json",
  bibtex: "bib",
  biblatex: "bib",
  ris: "ris",
  hayagriva: "yaml",
};

function formatForName(name) {
  const s = String(name ?? "").toLowerCase();
  const dot = s.lastIndexOf(".");
  if (dot < 0) return undefined;
  return FORMAT_BY_EXT[s.slice(dot + 1)];
}

/** Parses a library file via Pinakes. The format comes from the file name or auto-detection. */
export async function parseLibrary(text, name = "") {
  const pinakes = await loadPinakes();
  const format = formatForName(name);
  const read = pinakes.read(text, format ? { format } : undefined);
  const errors = read.diagnostics.filter((d) => d.severity === "error");
  if (errors.length) {
    throw new Error(errors.map((d) => d.message).join("; "));
  }
  if (!read.references.length) return [];
  const isCslJson = read.format === "csl-json";
  const normalised = pinakes.normalise(read.references).references;
  const keyed = pinakes.assignKeys(normalised);
  return normalised.map((ref, i) => {
    const { "citation-key": existingKey, ...rest } = ref;
    const rawId = ref.id == null ? "" : String(ref.id);
    const keepId = rawId && (isCslJson || !/^\d+$/.test(rawId)) && KEY_RE.test(rawId.normalize("NFC"));
    const id = existingKey || (keepId ? rawId : keyed[i]["citation-key"] || rawId);
    return id ? { ...rest, id: String(id) } : rest;
  });
}

/**
 * Exports the document's sources for download: `{ name, text }`.
 * Defaults to lossless CSL-JSON (`siglum-sources.json`); other writable Pinakes
 * formats (`bibtex`, `biblatex`, `ris`, `hayagriva`) are written via Pinakes.
 */
export async function exportLibrary(sources, format = "csl-json") {
  const list = Object.values(sources);
  if (format === "csl-json") {
    return { name: "siglum-sources.json", text: JSON.stringify(list, null, 2) + "\n" };
  }
  const pinakes = await loadPinakes();
  const prepared = list.map((item) =>
    item.id && !item["citation-key"] ? { ...item, "citation-key": String(item.id) } : item,
  );
  const written = pinakes.write(prepared, format);
  const ext = EXT_BY_FORMAT[format] ?? "txt";
  return { name: `siglum-sources.${ext}`, text: written.text, diagnostics: written.diagnostics };
}

// ---- keys and merging -------------------------------------------------------

/** Lower-case ASCII for keys and search: "Müller" → "mueller", "Señor" → "senor". */
export function fold(s) {
  return String(s ?? "")
    .toLowerCase()
    .replace(/ä/g, "ae").replace(/ö/g, "oe").replace(/ü/g, "ue").replace(/ß/g, "ss")
    .normalize("NFKD").replace(/[\u0300-\u036f]/g, "");
}

export function year(item) {
  const d = item.issued;
  const y = d?.["date-parts"]?.[0]?.[0] ?? /\d{4}/.exec(d?.literal ?? d?.raw ?? "")?.[0];
  return y ? String(y) : "";
}

/** A key like `mueller2020`, with a letter added until it is free. */
export function makeKey(item, taken) {
  const a = item.author?.[0] ?? item.editor?.[0];
  const name = a?.family ?? a?.literal ?? item.title ?? "source";
  const stem = (fold(name).match(/[a-z0-9]+/g) ?? ["source"]).filter((w) => !["the", "a", "der", "die", "das"].includes(w))[0] ?? "source";
  const base = stem.slice(0, 20) + (year(item) || "");
  if (!taken.has(base)) return base;
  for (let n = 0; ; n++) {
    let suffix = "";
    let k = n;
    do { suffix = String.fromCharCode(97 + (k % 26)) + suffix; k = Math.floor(k / 26) - 1; } while (k >= 0);
    if (!taken.has(base + suffix)) return base + suffix;
  }
}

function normaliseIdentifier(kind, value) {
  const raw = String(value ?? "").trim();
  if (!raw) return "";
  const pinakes = getPinakes();
  if (pinakes) {
    try { return pinakes.normaliseId(kind, raw); } catch { /* Keep non-standard identifiers comparable. */ }
  }
  return kind === "doi" ? raw.replace(/^https?:\/\/(dx\.)?doi\.org\//i, "").toLowerCase() : raw;
}

/** What makes two records the same work, independent of their keys. */
export function identities(item) {
  const out = [];
  const doi = normaliseIdentifier("doi", item.DOI);
  if (doi) out.push("doi:" + doi.toLowerCase());
  const pmid = normaliseIdentifier("pmid", item.PMID);
  if (pmid) out.push("pmid:" + pmid);
  const t = fold(item.title).replace(/<[^>]+>/g, "").replace(/[^a-z0-9]+/g, "");
  if (t.length >= 12) out.push("title:" + t + ":" + year(item));
  return out;
}

/**
 * A citation key, as a pattern: what a typed `@key` marker can spell. These
 * are Typst's label characters: letters, combining marks, digits, "_", "-",
 * ":" and ".". A key does not start with a combining mark and does not end in
 * "." or ":", so the full stop of "see @smith2020." stays in the sentence.
 * Keys are stored and compared in Unicode's composed form (NFC).
 */
export const KEY = String.raw`(?!\p{M})[\p{L}\p{M}\p{N}_\-:.]*[\p{L}\p{M}\p{N}_\-]`;
const KEY_RE = new RegExp(`^${KEY}$`, "u");

/**
 * Adds incoming records to a library. A record that is already there, by DOI,
 * PMID, title and year, or key, updates the existing entry.
 * Returns the new library and counts.
 */
export function mergeItems(library, incoming) {
  const out = { ...library };
  const taken = new Set(Object.keys(out));
  const byIdentity = new Map();
  for (const [k, it] of Object.entries(out)) for (const id of identities(it)) byIdentity.set(id, k);
  let added = 0;
  let updated = 0;
  for (const raw of incoming) {
    const { id, ...rest } = raw;
    const wanted = id?.normalize("NFC");
    const same = identities(rest).map((x) => byIdentity.get(x)).find(Boolean);
    let key;
    // A known work keeps its key, so citations in the document stay valid. A
    // key the file shares with a work of another DOI or PMID gets a new key;
    // without such ids the file's entry counts as a correction.
    const strong = (it) => identities(it).filter((x) => !x.startsWith("title:"));
    const clash = wanted && out[wanted] && strong(out[wanted]).length && strong(rest).length;
    if (same) key = same;
    else if (wanted && KEY_RE.test(wanted) && !clash) key = wanted;
    else key = makeKey(rest, taken);
    if (out[key]) updated++; else added++;
    out[key] = { ...rest, id: key };
    taken.add(key);
    for (const x of identities(rest)) byIdentity.set(x, key);
  }
  return { library: out, added, updated };
}
