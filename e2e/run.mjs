// The end-to-end suite in real Word (npm run e2e). Each scenario opens a
// document in a Word instance of its own; e2e/page.js in the pane drives the
// real pane, checks what Word holds and reports pass or fail per check. The
// harness then checks the saved file.
//
//   npm run e2e                 every scenario
//   npm run e2e -- markers      only those, by name
//
// The results are in dist-e2e/<scenario>.docx.
import fs from "node:fs";
import path from "node:path";
import { dist, build, requireWindows, withPane, inWord, readDocx, stop, EMPTY, XML, esc } from "./rig.mjs";
import { BIB_TAG, CITE_PREFIX, CITE_NEW, NS, storeFromXml, emptyStore, citeTitle } from "../src/model.js";
import { generate, storeParts } from "./generate.mjs";

requireWindows();
build();

const file = (n) => path.join(dist, n);
const results = [];

const same = (a, b) => JSON.stringify(a) === JSON.stringify(b);
function check(name, pass, detail, known) {
  results.push({ name, ok: !!pass || !!known, known: known && !pass });
  const mark = pass ? "ok  " : known ? "KNOWN" : "FAIL";
  console.log(`${mark} ${name}${pass ? "" : "  " + JSON.stringify(detail)}${known && !pass ? "\n      " + known : ""}`);
  return !!pass || !!known;
}

/** Opens `docx` with the e2e page, which runs `scenario`. Returns whether all its checks passed. */
async function session(name, scenario, docx, out) {
  console.log(`\n== ${name}`);
  fs.writeFileSync(file("e2e-config.json"), JSON.stringify({ scenario }));
  let checks = 0;
  let failed = 0;
  const r = await inWord({
    docx, out, page: "e2e.html", timeout: 900,
    onMessage: (msg) => {
      if (msg.check) {
        checks++;
        if (!check(`${scenario}: ${msg.check}`, msg.ok, msg.detail, msg.known)) failed++;
      } else if (!msg.done) {
        console.log("    " + JSON.stringify(msg));
      }
    },
  });
  if (r.info) console.log(`    Word ${r.info.version} build ${r.info.build}, pid ${r.info.pid}, open ${r.info.openSeconds?.toFixed(1)} s, pane ${r.info.paneSeconds?.toFixed(1)} s`);
  const ok = r.code === 0 && (r.saved || !out) && r.done?.ok === true && checks > 0 && !failed;
  if (!ok) check(`${scenario}: session`, false, { code: r.code, saved: r.saved, done: r.done, checks });
  return ok;
}

const saved = (n) => readDocx(file(n));
const tagged = (xml, tag) => (xml.match(new RegExp(`<w:tag w:val="${tag}`, "g")) ?? []).length;
const storeOf = (parts) => {
  const xml = Object.entries(parts).filter(([k, v]) => /^customXml\/item\d+\.xml$/.test(k) && typeof v === "string" && v.includes(NS));
  return { parts: xml.length, store: xml.length ? storeFromXml(xml[0][1]) : null };
};

const empty = (name) => () => withPane(null, file(`${name}-in.docx`));

/**
 * Two sections, each a Word section with a header and a bibliography, with
 * citations in the text, footnotes, an endnote and a text box, all reading
 * "[?]". Tags end in names the e2e page knows: a1 is the first body
 * citation, fn1 the one in footnote 1, hd1 the first section's header.
 */
function notesDoc() {
  const NSS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office"';
  const work = (id, family) => ({ id, type: "article-journal", author: [{ family, given: "A" }], title: `Work ${id}`, "container-title": "Test J", issued: { "date-parts": [[2020]] } });
  const sources = Object.fromEntries([["a", "Alpha"], ["b", "Beta"], ["c", "Gamma"], ["d", "Delta"], ["e", "Epsilon"], ["f", "Zeta"], ["g", "Eta"], ["h", "Theta"], ["i", "Iota"], ["j", "Kappa"], ["k", "Lambda"]].map(([k, n]) => [k, work(k, n)]));
  const citations = {};
  let sdt = 700;
  const cite = (name, key) => {
    citations[name] = [{ id: key }];
    return `<w:sdt><w:sdtPr><w:alias w:val="${esc(citeTitle([{ id: key }]))}"/><w:tag w:val="${CITE_PREFIX}${name}"/><w:id w:val="${sdt++}"/></w:sdtPr><w:sdtContent><w:r><w:t>${esc(CITE_NEW)}</w:t></w:r></w:sdtContent></w:sdt>`;
  };
  const run = (t) => `<w:r><w:t xml:space="preserve">${esc(t)}</w:t></w:r>`;
  const p = (...xs) => `<w:p>${xs.join("")}</w:p>`;
  const bib = () => `<w:sdt><w:sdtPr><w:alias w:val="Bibliography"/><w:tag w:val="${BIB_TAG}"/><w:id w:val="${sdt++}"/></w:sdtPr><w:sdtContent>${p(run("…"))}</w:sdtContent></w:sdt>`;
  const ref = (kind, id) => `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Reference w:id="${id}"/></w:r>`;
  const sect = (n) => `<w:sectPr><w:headerReference w:type="default" r:id="rIdHd${n}"/><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1417" w:right="1417" w:bottom="1134" w:left="1417" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>`;
  const body = [
    p(run("Section 1")),
    p(run("One "), cite("a1", "a"), run(".")),
    p(run("Two"), ref("footnote", 1), run(" "), cite("c1", "c"), run(".")),
    p(run("Box: "), `<w:r><w:pict><v:shape id="box1" type="#_x0000_t202" style="position:absolute;margin-left:300pt;width:150pt;height:40pt;z-index:1"><v:textbox><w:txbxContent>${p(run("In a box "), cite("box1", "d"))}</w:txbxContent></v:textbox></v:shape></w:pict></w:r>`),
    p(run("Three "), cite("a2", "a"), run(" and an endnote"), ref("endnote", 1), run(".")),
    p(run("References 1")), bib(),
    `<w:p><w:pPr>${sect(1)}</w:pPr></w:p>`,
    p(run("Section 2")),
    p(run("Four "), cite("g2", "g"), run(" and a note"), ref("footnote", 2), run(".")),
    p(run("References 2")), bib(),
  ];
  const note = (kind, id, ...xs) => `<w:${kind} w:id="${id}">${p(`<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:${kind}Ref/></w:r>`, ...xs)}</w:${kind}>`;
  const sep = (kind) => `<w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}><w:${kind} w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:${kind}>`;
  const parts = { ...EMPTY };
  parts["word/document.xml"] = `${XML}<w:document ${NSS}><w:body>${body.join("")}${sect(2)}</w:body></w:document>`;
  parts["word/footnotes.xml"] = `${XML}<w:footnotes ${NSS}>${sep("footnote")}${note("footnote", 1, run(" See "), cite("fn1", "b"), run("."))}${note("footnote", 2, run(" See "), cite("fn2", "h"), run("."))}</w:footnotes>`;
  parts["word/endnotes.xml"] = `${XML}<w:endnotes ${NSS}>${sep("endnote")}${note("endnote", 1, run(" See "), cite("en1", "e"), run("."))}</w:endnotes>`;
  parts["word/header1.xml"] = `${XML}<w:hdr ${NSS}>${p(run("Head one "), cite("hd1", "f"))}</w:hdr>`;
  parts["word/header2.xml"] = `${XML}<w:hdr ${NSS}>${p(run("Head two "), cite("hd2", "a"))}</w:hdr>`;
  Object.assign(parts, storeParts({ ...emptyStore("en-US"), sources, citations }, 41));
  parts["word/_rels/document.xml.rels"] = `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`
    + '<Relationship Id="rIdFn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes" Target="footnotes.xml"/>'
    + '<Relationship Id="rIdEn" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes" Target="endnotes.xml"/>'
    + '<Relationship Id="rIdHd1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>'
    + '<Relationship Id="rIdHd2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>'
    + '<Relationship Id="rIdStore" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml" Target="../customXml/item1.xml"/></Relationships>';
  parts["[Content_Types].xml"] = parts["[Content_Types].xml"].replace("</Types>", [
    ["/word/footnotes.xml", "wordprocessingml.footnotes"], ["/word/endnotes.xml", "wordprocessingml.endnotes"],
    ["/word/header1.xml", "wordprocessingml.header"], ["/word/header2.xml", "wordprocessingml.header"], ["/customXml/itemProps1.xml", "customXmlProperties"],
  ].map(([n, t]) => `<Override PartName="${n}" ContentType="application/vnd.openxmlformats-officedocument.${t}+xml"/>`).join("") + "</Types>");
  return parts;
}
const again = (from) => (name) => withPane(file(`${from}.docx`), file(`${name}-in.docx`));
// [name, what it does, how its input is made]. A later one opens an earlier one's result.
const SCENARIOS = [
  ["main", "an empty document: citing, markers, bibliographies, deleting, track changes, lookup", empty("main")],
  ["main-reopen", "main's result, saved, closed and opened again", again("main")],
  ["template", "a template with headings and placeholders", empty("template")],
  ["template-reopen", "template's result, opened again", again("template")],
  ["markers", "typed markers next to fields, tracked changes, comments, controls and in long groups", empty("markers")],
  ["sections", "copy, cut and move of citations between sections, tracked moves", empty("sections")],
  ["sections-reopen", "sections' result, opened again", again("sections")],
  ["renumber", "a document of 300 citations renumbered in batches: a second action, a deletion and a closed pane meanwhile", (name) => withPane(generate({ pages: 30, citations: 300, bibs: 2, refs: 120, seed: 3 }).parts, file(`${name}-in.docx`))],
  ["renumber-reopen", "renumber's result, saved while the batches ran, opened again", again("renumber")],
  ["fastpath", "a single-section document of 600 citations renumbered in one body write: a text box, a person's bookmark and a comment thread", (name) => withPane(generate({ pages: 60, citations: 600, bibs: 1, refs: 200, seed: 7 }).parts, file(`${name}-in.docx`))],
  ["edit", "citing, then editing the citation's locator in the pane and removing it", (name) => withPane(generate({ pages: 2, citations: 2, bibs: 1, refs: 10, seed: 5 }).parts, file(`${name}-in.docx`))],
  ["style", "citing, switching to APA and back, omitting the author meanwhile", (name) => withPane(generate({ pages: 2, citations: 2, bibs: 1, refs: 10, seed: 5 }).parts, file(`${name}-in.docx`))],
  ["library", "citing, damaging the stored data, restoring the backup, then unlinking", (name) => withPane(generate({ pages: 2, citations: 2, bibs: 1, refs: 10, seed: 7 }).parts, file(`${name}-in.docx`))],
  ["notes", "citations in footnotes, an endnote, a text box and headers, in two sections: citing, a typed marker, moving and deleting notes, track changes, a comment", (name) => withPane(notesDoc(), file(`${name}-in.docx`))],
  ["notes-reopen", "notes' result, opened again", again("notes")],
  ["notes-fast", "a generated document of 1,100 citations in two sections with footnotes, endnotes, text boxes and headers, renumbered in one write", (name) => withPane(generate({ pages: 80, citations: 1100, bibs: 2, refs: 300, seed: 9, footnotes: 80, endnotes: 16, boxes: 8, headers: true }).parts, file(`${name}-in.docx`))],
];

async function scenario([name, what, make]) {
  if (make === undefined) return;
  try { make(name); } catch (e) { check(`${name}: input`, false, String(e.message)); return; }
  if (!await session(what, name, file(`${name}-in.docx`), file(`${name}.docx`))) return;
  const parts = saved(`${name}.docx`);
  const doc = parts["word/document.xml"];
  const { parts: n } = storeOf(parts);
  if (name === "library") check("library: the saved file holds no store", n === 0, n);
  else check(`${name}: the saved file holds one store`, n === 1, n);
  if (name === "main") {
    check("main: saved citations are content controls", tagged(doc, CITE_PREFIX) >= 8, tagged(doc, CITE_PREFIX));
    check("main: saved with two bibliographies", tagged(doc, BIB_TAG + '"') === 2, tagged(doc, BIB_TAG + '"'));
  }
  if (name === "notes") {
    const others = Object.entries(parts).filter(([k]) => /^word\/(endnotes|header\d+)\.xml$/.test(k)).map(([, v]) => v).join("") + (doc.match(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/g) ?? []).join("");
    const saved = ["en1", "box1", "hd1", "hd2"].map((x) => new RegExp(`${CITE_PREFIX}${x}"[\\s\\S]*?<w:t(?: [^>]*)?>([^<]*)<`).exec(others)?.[1]);
    check("notes: the saved endnote, text box and headers hold their numbers", same(saved, ["[4]", "[3]", "[5]", "[2]"]), saved);
  }
  if (name === "fastpath") {
    check("fastpath: the person's bookmark is saved", doc.includes('w:name="keepMe"'), doc.match(/<w:bookmarkStart\b[^>]*>/)?.[0]);
    check("fastpath: the text box text is saved", doc.includes("shape keeps"), doc.includes("shape keeps"));
  }
}

const want = process.argv.slice(2);
for (const w of want) {
  if (!SCENARIOS.some(([n]) => n === w)) check(`${w}: input`, false, `no such scenario (one of ${SCENARIOS.map(([n]) => n).join(", ")})`);
}
// A reopen scenario needs its first run's document: include it.
for (const [n] of SCENARIOS) {
  const first = n.replace(/-reopen$/, "");
  if (first !== n && want.includes(n) && !want.includes(first)) want.unshift(first);
}
try {
  for (const sc of SCENARIOS) if (!want.length || want.includes(sc[0])) await scenario(sc);
} finally {
  stop();
}
const failed = results.filter((r) => !r.ok);
const knownFails = results.filter((r) => r.known);
const knownLine = knownFails.length ? `\n${knownFails.length} known defect(s), listed in the README's limits:\n${knownFails.map((r) => "  " + r.name).join("\n")}` : "";
console.log((failed.length ? `\nE2E failed: ${failed.length} of ${results.length} checks.\n${failed.map((r) => "  " + r.name).join("\n")}` : `\nE2E passed: ${results.length} checks.`) + knownLine);
process.exit(failed.length ? 1 : 0);
