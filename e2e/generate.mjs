// Generates a large test document: pages of text in B sections, C citations
// spread through them, a bibliography at the end of each section and R
// sources, all in the add-in's stored form (names from src/model.js). It can
// also cite in footnotes, endnotes, text boxes and one header per section. The
// numbers and bibliographies come from the add-in's own plan() and citeproc,
// so the document is current when Word opens it. With --stale every citation
// reads "[?]" and every bibliography "…".
//
//   node e2e/generate.mjs --pages 20 --citations 100 --bibs 1 --refs 50 [--footnotes F] [--endnotes E] [--boxes X] [--headers] [--stale] [--seed 1] [--pane] out.docx
//
// --pane adds a task pane for the measuring page that opens with the document.
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";
import { createRenderer } from "../src/render.js";
import { mergeItems } from "../src/library.js";
import { CITE_PREFIX, BIB_TAG, CITE_NEW, emptyStore, storeToXml, citeTitle, newId, plan } from "../src/model.js";
import { documentText } from "../src/messages.js";
import { root, XML, W, EMPTY, esc, addPane, writeDocx, idFor } from "./rig.mjs";

// Namespaces of a document part with text boxes in VML.
const NSS = `${W} xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"`;

/** The add-in's renderer with the style and locales that taskpane.js imports. */
export function nodeRenderer() {
  const src = fs.readFileSync(path.join(root, "src/taskpane.js"), "utf8");
  const imported = [...src.matchAll(/import\s+(\w+)\s+from\s+"\.\.\/csl\/([^"]+)"/g)];
  const style = imported.find(([, , f]) => f.endsWith(".csl"));
  const locales = {};
  for (const [, , f] of imported) {
    const m = /^locales-(.+)\.xml$/.exec(f);
    if (m) locales[m[1]] = fs.readFileSync(path.join(root, "csl", f), "utf8");
  }
  return createRenderer({ style: fs.readFileSync(path.join(root, "csl", style[2]), "utf8"), locales });
}

/** A small seeded random generator, so the same arguments give the same document. */
function rng(seed) {
  let s = seed >>> 0 || 1;
  return () => ((s = (s * 1664525 + 1013904223) >>> 0) / 2 ** 32);
}

const FAMILY = ["Müller", "Schmidt", "Fischer", "Weber", "Smith", "Johnson", "Lee", "García", "Martin", "Brown", "Nguyen", "Kowalski", "Rossi", "Dubois", "Tanaka", "Andersen", "Novak", "Silva", "Okafor", "Haddad"];
const GIVEN = ["Anna", "Jan", "Lena", "Paul", "Maria", "Tom", "Eva", "Karl", "Sofia", "Ben", "Mia", "Noah"];
const JOURNAL = ["J Ecol", "Glob Change Biol", "Quat Sci Rev", "Clim Dyn", "Holocene", "J Glaciol", "Earth Surf Process Landf", "Geomorphology", "Ecol Lett", "Methods Ecol Evol"];
const WORDS = ("the of and in to a is that for on with as by at from this be are was it an or which were not have has its can these "
  + "glacier summer temperature tree ring record site sample snow depth survey model data analysis result change trend "
  + "valley slope basin core sediment climate season growth response effect estimate method field series region station").split(" ");
const TITLE = ("tree ring evidence of summer temperature in the alpine valley glacier retreat snow cover change since a regional "
  + "survey of long records from lake sediment cores and their response to climate variability over the last millennium").split(" ");

function library(n, rand) {
  const items = [];
  for (let i = 0; i < n; i++) {
    const author = Array.from({ length: 1 + Math.floor(rand() * 6) }, () => ({ family: FAMILY[Math.floor(rand() * FAMILY.length)], given: GIVEN[Math.floor(rand() * GIVEN.length)] }));
    const title = Array.from({ length: 8 + Math.floor(rand() * 8) }, () => TITLE[Math.floor(rand() * TITLE.length)]).join(" ");
    const y = 1995 + Math.floor(rand() * 31);
    const start = 1 + Math.floor(rand() * 2000);
    items.push({
      type: "article-journal", author, title: title[0].toUpperCase() + title.slice(1) + ` (${i})`,
      "container-title": JOURNAL[Math.floor(rand() * JOURNAL.length)], issued: { "date-parts": [[y]] },
      volume: String(1 + Math.floor(rand() * 400)), issue: String(1 + Math.floor(rand() * 12)), page: `${start}-${start + Math.floor(rand() * 15)}`,
      DOI: `10.9999/gen.${y}.${i}`,
    });
  }
  // The add-in's own merge gives the keys that an import would.
  return mergeItems({}, items).library;
}

function runXml(run) {
  const pr = [run.bold && "<w:b/>", run.italic && "<w:i/>", run.superscript && '<w:vertAlign w:val="superscript"/>', run.subscript && '<w:vertAlign w:val="subscript"/>'].filter(Boolean).join("");
  const rpr = pr ? `<w:rPr>${pr}</w:rPr>` : "";
  return run.text.split("\t").map((t, i) => (i ? `<w:r>${rpr}<w:tab/></w:r>` : "") + (t ? `<w:r>${rpr}<w:t xml:space="preserve">${esc(t)}</w:t></w:r>` : "")).join("");
}

/** Text of the heading above bibliography `n` (from 1). */
export const bibHeading = (n) => `References ${n}`;

const NOTE_KINDS = { footnote: "footnotes", endnote: "endnotes" };

/**
 * Builds the document. Returns {parts, store, stats}. A citation cites one
 * source (80 %), two (15 %) or three (5 %), now and then with a page; sources
 * are reused with a skew, and each section draws from a window of its own.
 *
 * `footnotes` and `endnotes` are counts of citations in notes: one per note,
 * two in every fifth note. `boxes` is a count of text boxes with one citation
 * each. With `headers`, each section is a Word section of its own whose
 * header holds one citation. Notes and boxes are spread through the text.
 */
export function generate({ pages = 20, citations = 100, bibs = 1, refs = 50, seed = 1, stale = false, paragraphsPerPage = 5, wordsPerParagraph = 95, footnotes = 0, endnotes = 0, boxes = 0, headers = false } = {}) {
  const rand = rng(seed);
  const lib = library(refs, rand);
  const keys = Object.keys(lib);
  const paragraphs = pages * paragraphsPerPage;
  const spread = (n) => {
    const m = new Map();
    for (let i = 0; i < n; i++) {
      const p = Math.floor((i + 0.5) * paragraphs / n);
      m.set(p, (m.get(p) ?? 0) + 1);
    }
    return m;
  };
  const at = spread(citations);
  // Notes hold one citation each, every fifth one two.
  const noteSizes = (n) => { const out = []; for (let left = n; left > 0;) { const k = out.length % 5 === 4 && left > 1 ? 2 : 1; out.push(k); left -= k; } return out; };
  const notes = { footnote: noteSizes(footnotes), endnote: noteSizes(endnotes) };
  const noteAt = { footnote: spread(notes.footnote.length), endnote: spread(notes.endnote.length) };
  const boxAt = spread(boxes);
  const perSection = Math.ceil(paragraphs / bibs);
  const sectionCount = Math.ceil(paragraphs / perSection);
  const stored = {};
  const controls = [];
  const body = [];
  const noteXml = { footnote: [], endnote: [] };
  const headerXml = [];
  let sdtId = 1000;
  let boxId = 1;
  const pickItems = (sec) => {
    const count = rand() < 0.8 ? 1 : rand() < 0.75 ? 2 : 3;
    const items = [];
    while (items.length < count) {
      const key = keys[(Math.floor(rand() ** 2 * Math.min(keys.length, 400)) + sec * 97) % keys.length];
      if (!items.some((x) => x.id === key)) items.push(rand() < 0.1 && count === 1 ? { id: key, locator: String(1 + Math.floor(rand() * 300)), label: "page" } : { id: key });
    }
    return items;
  };
  /** A new citation control in `place`; returns its chunk for the XML. */
  const newCite = (sec, place) => {
    const items = pickItems(sec);
    const id = newId() + controls.length.toString(36);
    stored[id] = items;
    controls.push({ kind: "cite", tag: CITE_PREFIX + id, title: citeTitle(items), current: CITE_NEW, original: CITE_NEW, sdt: sdtId++, place });
    return { cite: controls.length - 1 };
  };
  const sectPr = (sec) => `<w:sectPr>${headers ? `<w:headerReference w:type="default" r:id="rIdHdr${sec + 1}"/>` : ""}<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1134" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>`;
  for (let p = 0; p < paragraphs; p++) {
    const sec = Math.floor(p / perSection);
    if (p % perSection === 0) {
      if (p && !headers) body.push('<w:p><w:r><w:br w:type="page"/></w:r></w:p>');
      // A header is not in the reading order: its citation counts at its section's start.
      if (headers) headerXml.push([`<w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr>${runXml({ text: `Running head ${sec + 1} ` })}`, newCite(sec, "header"), "</w:p>"]);
      body.push(`<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr>${runXml({ text: `Section ${sec + 1}` })}</w:p>`);
    }
    const n = at.get(p) ?? 0;
    const words = Array.from({ length: wordsPerParagraph }, () => WORDS[Math.floor(rand() * WORDS.length)]);
    const chunks = [];
    for (let b = boxAt.get(p) ?? 0; b > 0; b--) {
      // A text box anchored at the paragraph's start: its citation counts there.
      const inner = [`<w:r><w:pict><v:shape id="siglumBox${boxId}" type="#_x0000_t202" style="position:absolute;margin-left:300pt;margin-top:0;width:150pt;height:40pt;z-index:${boxId}"><v:textbox><w:txbxContent><w:p>${runXml({ text: `Box ${boxId++} ` })}`, newCite(sec, "box"), "</w:p></w:txbxContent></v:textbox></v:shape></w:pict></w:r>"];
      chunks.push(...inner);
    }
    const step = Math.floor(words.length / (n + 1));
    for (let k = 0; k <= n; k++) {
      chunks.push(runXml({ text: (k ? " " : "") + words.slice(k * step, k === n ? undefined : (k + 1) * step).join(" ") + (k < n ? " " : ".") }));
      // The notes of this paragraph follow its first piece of text, before its citations.
      if (k === 0) {
        for (const kind of ["footnote", "endnote"]) {
          for (let m = noteAt[kind].get(p) ?? 0; m > 0; m--) {
            const id = noteXml[kind].length + 1;
            const size = notes[kind][id - 1];
            const note = [`<w:${kind} w:id="${id}"><w:p><w:pPr><w:pStyle w:val="${kind === "footnote" ? "FootnoteText" : "EndnoteText"}"/></w:pPr><w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Ref/></w:r>${runXml({ text: " See " })}`];
            for (let c = 0; c < size; c++) { if (c) note.push(runXml({ text: " and " })); note.push(newCite(sec, kind)); }
            note.push(`${runXml({ text: "." })}</w:p></w:${kind}>`);
            noteXml[kind].push(note);
            chunks.push(`<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Reference w:id="${id}"/></w:r>`);
          }
        }
      }
      if (k === n) break;
      chunks.push(newCite(sec, "body"));
    }
    const last = p === paragraphs - 1 || (p + 1) % perSection === 0;
    if (last && sec < bibs) {
      body.push(["<w:p>", ...chunks, "</w:p>"]);
      body.push(`<w:p><w:pPr><w:pStyle w:val="Heading2"/></w:pPr>${runXml({ text: bibHeading(sec + 1) })}</w:p>`);
      controls.push({ kind: "bib", current: "", sdt: sdtId++ });
      body.push({ bib: controls.length - 1 });
      // A Word section per bibliography, so that each has a header of its own.
      if (headers && sec < sectionCount - 1) body.push(`<w:p><w:pPr>${sectPr(sec)}</w:pPr></w:p>`);
    } else {
      body.push(["<w:p>", ...chunks, "</w:p>"]);
    }
  }
  const locale = "en-US";
  const store = { ...emptyStore(locale), sources: lib, citations: stored };
  const renderer = nodeRenderer();
  const text = documentText(locale);
  const t0 = performance.now();
  const planned = plan(controls, store, renderer, { locale, bibEmpty: text.bibEmpty });
  const renderMs = performance.now() - t0;
  const citeRuns = new Map(planned.citations.map((c) => [c.index, c.runs]));
  const bibEntries = new Map(planned.bibs.map((b) => [b.index, b.entries]));

  const citeXml = (i) => {
    const c = controls[i];
    const runs = stale ? [{ text: CITE_NEW }] : citeRuns.get(i) ?? [{ text: CITE_NEW }];
    return `<w:sdt><w:sdtPr><w:alias w:val="${esc(c.title)}"/><w:tag w:val="${esc(c.tag)}"/><w:id w:val="${c.sdt}"/></w:sdtPr><w:sdtContent>${runs.map(runXml).join("")}</w:sdtContent></w:sdt>`;
  };
  const bibXml = (i) => {
    const entries = stale ? [[{ text: "…" }]] : bibEntries.get(i) ?? [[{ text: "…" }]];
    const ps = entries.map((runs) => `<w:p><w:pPr><w:ind w:left="567" w:hanging="567"/></w:pPr>${runs.map(runXml).join("")}</w:p>`).join("");
    return `<w:sdt><w:sdtPr><w:alias w:val="${esc(text.bibTitle)}"/><w:tag w:val="${esc(BIB_TAG)}"/><w:id w:val="${controls[i].sdt}"/></w:sdtPr><w:sdtContent>${ps}</w:sdtContent></w:sdt>`;
  };
  const flat = (b) => (typeof b === "string" ? b : Array.isArray(b) ? b.map(flat).join("") : b.cite != null ? citeXml(b.cite) : bibXml(b.bib));
  const xml = body.map(flat).join("");

  const parts = { ...EMPTY };
  parts["word/document.xml"] = `${XML}<w:document ${NSS}><w:body>${xml}${sectPr(sectionCount - 1)}</w:body></w:document>`;
  parts["word/styles.xml"] = `${XML}<w:styles ${W}><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri" w:eastAsia="Calibri"/><w:sz w:val="22"/><w:lang w:val="en-US"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>`
    + `<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>`
    + `<w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/></w:rPr></w:style>`
    + `<w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:sz w:val="26"/></w:rPr></w:style>`
    + `<w:style w:type="paragraph" w:styleId="FootnoteText"><w:name w:val="footnote text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr></w:style>`
    + `<w:style w:type="paragraph" w:styleId="EndnoteText"><w:name w:val="endnote text"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:rPr><w:sz w:val="20"/></w:rPr></w:style>`
    + `<w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/><w:basedOn w:val="Normal"/></w:style></w:styles>`;
  Object.assign(parts, storeParts(store, seed));
  const rels = ['<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>', '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/>'];
  const types = ['<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>', '<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>'];
  for (const kind of ["footnote", "endnote"]) {
    if (!noteXml[kind].length) continue;
    const plural = NOTE_KINDS[kind];
    const sep = `<w:${kind} w:type="separator" w:id="-1"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`;
    parts[`word/${plural}.xml`] = `${XML}<w:${plural} ${NSS}>${sep}${noteXml[kind].map(flat).join("")}</w:${plural}>`;
    rels.push(`<Relationship Id="rId${plural}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/${plural}" Target="${plural}.xml"/>`);
    types.push(`<Override PartName="/word/${plural}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${plural}+xml"/>`);
  }
  headerXml.forEach((h, i) => {
    parts[`word/header${i + 1}.xml`] = `${XML}<w:hdr ${NSS}>${flat(h)}</w:hdr>`;
    rels.push(`<Relationship Id="rIdHdr${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header${i + 1}.xml"/>`);
    types.push(`<Override PartName="/word/header${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>`);
  });
  parts["word/_rels/document.xml.rels"] = `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rels.join("")}</Relationships>`;
  parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace("</Types>", types.join("") + "</Types>");

  const cited = new Set(Object.values(stored).flat().map((x) => x.id));
  const count = (place) => controls.filter((c) => c.kind === "cite" && c.place === place).length;
  return {
    parts,
    store,
    stats: {
      pages, paragraphs, citations: count("body"), bibs: controls.filter((c) => c.kind === "bib").length,
      footnotes: count("footnote"), endnotes: count("endnote"), boxes: count("box"), headers: count("header"),
      refs: keys.length, cited: cited.size,
      storeBytes: Buffer.byteLength(parts["customXml/item1.xml"]), documentBytes: Buffer.byteLength(parts["word/document.xml"]),
      nodeRenderMs: Math.round(renderMs), stale,
      // Sources that no citation uses yet: citing one at the start shifts every number.
      fresh: keys.filter((k) => !cited.has(k)).slice(0, 8),
    },
  };
}

/** The custom XML part that holds `store`, with its properties. Add the relationship to it yourself. */
export function storeParts(store, seed = 1) {
  return {
    "customXml/item1.xml": storeToXml(store),
    "customXml/itemProps1.xml": `${XML}<ds:datastoreItem ds:itemID="{6C3F2B1A-0000-4000-8000-${String(seed).padStart(12, "0")}}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/></ds:datastoreItem>`,
    "customXml/_rels/item1.xml.rels": `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps" Target="itemProps1.xml"/></Relationships>`,
  };
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const argv = process.argv.slice(2);
  const opt = (n, d) => { const i = argv.indexOf("--" + n); return i >= 0 ? +argv[i + 1] : d; };
  const flags = new Set(["--stale", "--pane", "--headers"]);
  const out = argv.find((a, i) => !a.startsWith("--") && !(i > 0 && argv[i - 1].startsWith("--") && !flags.has(argv[i - 1])));
  if (!out) { console.error("usage: node e2e/generate.mjs --pages N --citations C --bibs B --refs R [--footnotes F] [--endnotes E] [--boxes X] [--headers] [--stale] [--seed S] [--pane] out.docx"); process.exit(2); }
  const g = generate({
    pages: opt("pages", 20), citations: opt("citations", 100), bibs: opt("bibs", 1), refs: opt("refs", 50), seed: opt("seed", 1), stale: argv.includes("--stale"),
    footnotes: opt("footnotes", 0), endnotes: opt("endnotes", 0), boxes: opt("boxes", 0), headers: argv.includes("--headers"),
  });
  writeDocx(argv.includes("--pane") ? addPane(g.parts, idFor("measure.html")) : g.parts, path.resolve(out));
  console.log(JSON.stringify(g.stats));
}
