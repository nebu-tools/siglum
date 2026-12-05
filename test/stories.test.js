// Citations in footnotes, endnotes, headers, text boxes and comments: their
// place in the reading order, what is read from Word, and what is written.
import { test } from "node:test";
import assert from "node:assert/strict";
import { readControls, refresh, writeChunk } from "../src/word.js";
import { OoxmlError } from "../src/ooxml.js";
import { FAST_CITES_MIN, linksHeaders } from "../src/fast.js";
import { CITE_PREFIX } from "../src/model.js";
import { fakeStories } from "./fake-stories.js";

// Numbers by first appearance, like a numeric style.
const renderer = {
  render(secs) {
    return secs.map((s) => {
      const order = [];
      for (const c of s.citations) for (const x of c.items) if (!order.includes(x.id)) order.push(x.id);
      return { citations: s.citations.map((c) => [{ text: `[${c.items.map((x) => order.indexOf(x.id) + 1).join(",")}]` }]), entries: order.map((id, i) => [{ text: `${i + 1}. ${id}` }]) };
    });
  },
};
const session = () => ({ renderer, locale: "en-US" });
const t = (n) => CITE_PREFIX + n;
const sources = Object.fromEntries("abcdefgh".split("").map((k) => [k, { id: k }]));
const storeOf = (cites) => ({ sources, citations: Object.fromEntries(Object.entries(cites).map(([id, keys]) => [id, keys.split("").map((k) => ({ id: k }))])), settings: { locale: "en-US" } });
const order = (r) => r.controls.map((c) => `${c.place}:${c.tag.slice(CITE_PREFIX.length)}`);
// The reading order a refresh left in the session.
const kept = (s) => s.order.map((o) => `${o.story}:${o.tag.slice(CITE_PREFIX.length)}`);
const texts = (doc) => Object.fromEntries(doc.controls.filter((c) => !c.gone).map((c) => [c.tag.slice(CITE_PREFIX.length), c.text]));

test("a note's citations take their place at its reference mark, a text box's at its anchor", async () => {
  const { context } = fakeStories([
    { story: "body", tag: t("a"), text: "[1]" },
    { story: "footnote", note: 1, tag: t("f1"), text: "[2]" },
    { story: "footnote", note: 1, tag: t("f2"), text: "[3]" },
    { story: "box", tag: t("x"), text: "[4]" },
    { story: "body", tag: t("b"), text: "[5]" },
    { story: "endnote", note: 1, tag: t("e"), text: "[6]" },
  ]);
  const r = await readControls(context, session());
  assert.deepEqual(order(r), ["body:a", "footnote:f1", "footnote:f2", "box:x", "body:b", "endnote:e"]);
  assert.equal(r.ooxml, true);
});

test("numbers follow the reading order: a footnote before an earlier body citation's source", async () => {
  const { doc, context } = fakeStories([
    { story: "body", tag: t("1"), text: "[?]" },
    { story: "footnote", note: 1, tag: t("2"), text: "[?]" },
    { story: "body", tag: t("3"), text: "[?]" },
  ]);
  await refresh(context, session(), { store: storeOf({ 1: "a", 2: "b", 3: "a" }) });
  assert.deepEqual(texts(doc), { [1]: "[1]", [2]: "[2]", [3]: "[1]" });
});

test("a refresh that follows the known order reads no OOXML; a new note or a doubt reads it", async () => {
  const s = session();
  const { doc, context } = fakeStories([
    { story: "body", tag: t("1"), text: "[1]" },
    { story: "footnote", note: 1, tag: t("2"), text: "[2]" },
    { story: "body", tag: t("3"), text: "[3]" },
    { story: "body", tag: t("4"), text: "[4]" },
  ]);
  const store = storeOf({ 1: "a", 2: "b", 3: "c", 4: "d" });
  await refresh(context, s, { store });
  assert.equal(doc.ooxmlReads, 1);
  await refresh(context, s, { store });
  assert.equal(doc.ooxmlReads, 1, "nothing changed");
  // A new body citation between two body citations: its place is clear.
  doc.controls.splice(3, 0, { story: "body", tag: t("5"), text: "[?]", id: 900, section: 0, title: "" });
  let r = await refresh(context, s, { store: storeOf({ 1: "a", 2: "b", 3: "c", 4: "d", 5: "e" }) });
  assert.equal(doc.ooxmlReads, 1);
  assert.equal(r.cited, 5);
  assert.deepEqual(kept(s), ["body:1", "footnote:2", "body:3", "body:5", "body:4"]);
  // One between a body citation and a note: before or after the note? The OOXML says.
  doc.controls.splice(1, 0, { story: "body", tag: t("6"), text: "[?]", id: 901, section: 0, title: "" });
  r = await refresh(context, s, { store: storeOf({ 1: "a", 2: "b", 3: "c", 4: "d", 5: "e", 6: "f" }) });
  assert.equal(doc.ooxmlReads, 2);
  assert.equal(r.cited, 6);
  assert.deepEqual(kept(s), ["body:1", "body:6", "footnote:2", "body:3", "body:5", "body:4"]);
  // A new citation in a note.
  doc.controls.splice(3, 0, { story: "footnote", note: 1, tag: t("7"), text: "[?]", id: 902, section: 0, title: "" });
  r = await refresh(context, s, { store: storeOf({ 1: "a", 2: "b", 3: "c", 4: "d", 5: "e", 6: "f", 7: "g" }) });
  assert.equal(doc.ooxmlReads, 3);
  assert.equal(r.cited, 7);
  assert.deepEqual(kept(s).slice(0, 4), ["body:1", "body:6", "footnote:2", "footnote:7"]);
});

test("a footnote moved before an earlier citation renumbers both", async () => {
  const s = session();
  const { doc, context } = fakeStories([
    { story: "body", tag: t("1"), text: "[?]" },
    { story: "body", tag: t("2"), text: "[?]" },
    { story: "footnote", note: 1, tag: t("3"), text: "[?]" },
  ]);
  const store = storeOf({ 1: "a", 2: "b", 3: "c" });
  await refresh(context, s, { store });
  assert.deepEqual(texts(doc), { [1]: "[1]", [2]: "[2]", [3]: "[3]" });
  // Word gives a moved note's citation a new id.
  const moved = doc.controls.splice(2, 1)[0];
  doc.controls.unshift({ ...moved, id: 950 });
  await refresh(context, s, { store });
  assert.deepEqual(texts(doc), { [3]: "[1]", [1]: "[2]", [2]: "[3]" });
});

test("a footnote deleted without track changes: its citations go, and their stored entries", async () => {
  const s = session();
  const { doc, context } = fakeStories([
    { story: "footnote", note: 1, tag: t("1"), text: "[?]" },
    { story: "body", tag: t("2"), text: "[?]" },
  ]);
  await refresh(context, s, { store: storeOf({ 1: "a", 2: "b" }) });
  assert.deepEqual(texts(doc), { [1]: "[1]", [2]: "[2]" });
  doc.controls[0].gone = true;
  const r = await refresh(context, s, { store: storeOf({ 1: "a", 2: "b" }) });
  assert.deepEqual(texts(doc), { [2]: "[1]" });
  assert.deepEqual(Object.keys(r.store.citations), ["2"]);
});

test("a footnote deleted with track changes keeps its citation pending, like a tracked deletion in the body", async () => {
  const { doc, context } = fakeStories([
    { story: "body", tag: t("1"), text: "[1]" },
    { story: "footnote", note: 1, tag: t("2"), text: "", original: "[2]", shown: "[2]", noteDeleted: true },
    { story: "body", tag: t("3"), text: "[3]" },
  ], { tracked: { footnote: 1 } });
  const r = await refresh(context, session(), { store: storeOf({ 1: "a", 2: "b", 3: "c" }) });
  assert.equal(r.pending, 1);
  assert.deepEqual(r.removes, []);
  assert.deepEqual(Object.keys(r.store.citations).sort(), ["1", "2", "3"]);
  assert.equal(texts(doc)[3], "[2]");
  assert.ok(doc.asked.includes("ooxml"));
});

test("a source cited only in a footnote is in the bibliography's scope and is never pruned", async () => {
  const s = session();
  const { doc, context } = fakeStories([
    { story: "body", tag: t("1"), text: "[?]" },
    { story: "footnote", note: 1, tag: t("2"), text: "[?]" },
  ]);
  const store = storeOf({ 1: "a", 2: "b" });
  let r = await refresh(context, s, { store });
  assert.equal(r.cited, 2);
  // The body citation goes: the read checks the OOXML before anything is pruned.
  doc.controls[0].gone = true;
  r = await refresh(context, s, { store });
  assert.deepEqual(Object.keys(r.store.citations), ["2"]);
  assert.equal(texts(doc)[2], "[1]");
});

test("headers: a source cited in the text keeps its number, one cited only there is numbered last in its section", async () => {
  const { doc, context } = fakeStories([
    { story: "header", section: 0, tag: t("h1"), text: "[?]" },
    { story: "header", section: 0, tag: t("h2"), text: "[?]" },
    { story: "body", tag: t("1"), text: "[?]" },
    { story: "footnote", note: 1, tag: t("2"), text: "[?]" },
  ]);
  const r = await refresh(context, session(), { store: storeOf({ h1: "c", h2: "b", 1: "a", 2: "b" }) });
  assert.deepEqual(texts(doc), { h1: "[3]", h2: "[2]", [1]: "[1]", [2]: "[2]" });
  assert.equal(r.cited, 4);
});

test("each section's header goes with that section's citations", async () => {
  const { doc, context } = fakeStories([
    { story: "body", section: 0, tag: t("1"), text: "[?]" },
    { story: "body", section: 0, tag: t("bib1"), text: "[?]" },
    { story: "header", section: 1, tag: t("h"), text: "[?]" },
    { story: "body", section: 1, tag: t("2"), text: "[?]" },
  ]);
  // No bibliography here: one scope, and the header's citation comes last in it.
  await refresh(context, session(), { store: storeOf({ 1: "a", bib1: "b", h: "c", 2: "d" }) });
  assert.equal(texts(doc).h, "[4]");
});

test("citations in comments are left alone, listed as not managed, and keep their stored entries", async () => {
  const { doc, context } = fakeStories([
    { story: "body", tag: t("1"), text: "[?]" },
    { story: "comment", tag: t("c"), text: "[7]" },
  ]);
  const r = await refresh(context, session(), { store: storeOf({ 1: "a", c: "b" }) });
  assert.deepEqual(r.unmanaged, [{ place: "comment", id: "c", text: "[7]" }]);
  assert.deepEqual(Object.keys(r.store.citations).sort(), ["1", "c"]);
  assert.equal(texts(doc).c, "[7]");
});

test("tracked changes in a footnote: the texts come from the OOXML", async () => {
  const s = session();
  const { doc, context } = fakeStories([
    { story: "body", tag: t("1"), text: "[1]" },
    { story: "footnote", note: 1, tag: t("2"), text: "[2]", original: "[9]", shown: "[9][2]" },
  ], { tracked: { footnote: 1 } });
  await readControls(context, s);
  const r = await readControls(context, s);
  assert.equal(doc.ooxmlReads, 2, "tracked: every read");
  assert.deepEqual(r.controls.map((c) => [c.current, c.original]), [["[1]", "[1]"], ["[2]", "[9]"]]);
});

test("a citation that reads empty outside the body is checked in the OOXML", async () => {
  const s = session();
  const { doc, context } = fakeStories([
    { story: "body", tag: t("1"), text: "[1]" },
    { story: "footnote", note: 1, tag: t("2"), text: "[2]" },
  ]);
  await readControls(context, s);
  doc.controls[1].shown = "";
  await readControls(context, s);
  assert.equal(doc.ooxmlReads, 2);
});

test("a text box's citation comes from the OOXML, and between reads keeps the text last written", async () => {
  const s = session();
  const { doc, context } = fakeStories([
    { story: "body", tag: t("1"), text: "[?]" },
    { story: "box", tag: t("2"), text: "[?]" },
  ]);
  const store = storeOf({ 1: "a", 2: "b" });
  await refresh(context, s, { store });
  assert.deepEqual(texts(doc), { [1]: "[1]", [2]: "[2]" });
  const r = await refresh(context, s, { store });
  assert.equal(doc.ooxmlReads, 1);
  assert.deepEqual([r.citations.length, r.bibs.length], [0, 0]);
});

test("an OOXML that does not hold a note Word lists refuses before anything is written", async () => {
  const { doc, context, ooxml } = fakeStories([
    { story: "body", tag: t("1"), text: "[1]" },
    { story: "footnote", note: 1, tag: t("2"), text: "[2]" },
    { story: "footnote", note: 2, tag: t("3"), text: "[3]" },
  ]);
  const real = context.document.body.getOoxml;
  context.document.body.getOoxml = () => { const x = real(); const was = ooxml; void was; return { get value() { return x.value?.replace(/<w:footnote w:id="2">[\s\S]*?<\/w:footnote>/, ""); } }; };
  await assert.rejects(readControls(context, session()), (e) => e instanceof OoxmlError && e.key === "error.ooxmlMismatch" && e.params.listed === 3 && e.params.read === 2);
  assert.deepEqual(doc.writes, []);
});

test("a host whose OOXML leaves the footnotes out: they are not managed, and the body goes on", async () => {
  const { context } = fakeStories([
    { story: "body", tag: t("1"), text: "[1]" },
    { story: "footnote", note: 1, tag: t("2"), text: "[2]" },
  ]);
  const real = context.document.body.getOoxml;
  context.document.body.getOoxml = () => { const x = real(); return { get value() { return x.value?.replace(/<pkg:part pkg:name="\/word\/footnotes.xml"[\s\S]*?<\/pkg:part>/, ""); } }; };
  const r = await readControls(context, session());
  assert.deepEqual(order(r), ["body:1"]);
  assert.deepEqual(r.unmanaged, [{ place: "footnote", id: "2", text: "[2]" }]);
});

test("a host without WordApi 1.5: only the body, and the citations elsewhere are reported", async () => {
  const { doc, context } = fakeStories([
    { story: "body", tag: t("1"), text: "[?]" },
    { story: "footnote", note: 1, tag: t("2"), text: "[?]" },
  ]);
  const s = { ...session(), reach: { stories: false } };
  const r = await refresh(context, s, { store: storeOf({ 1: "b", 2: "a" }) });
  assert.deepEqual(kept(s), ["body:1"]);
  assert.deepEqual(r.unmanaged, [{ place: "elsewhere", id: "2", text: "[?]" }]);
  assert.deepEqual(texts(doc), { [1]: "[1]", [2]: "[?]" });
  assert.deepEqual(Object.keys(r.store.citations).sort(), ["1", "2"]);
});

test("batches write citations in every story, by id", async () => {
  const { doc, context } = fakeStories([
    { story: "footnote", note: 1, tag: t("1"), text: "[?]" },
    { story: "header", tag: t("2"), text: "[?]" },
    { story: "box", tag: t("3"), text: "[?]" },
  ]);
  const [f, h, b] = doc.controls;
  await writeChunk(context, { citations: [f, h, b].map((c) => ({ story: c.story, id: String(c.id), tag: c.tag, runs: [{ text: "[x]" }] })), done: 0, total: 3 });
  assert.deepEqual(texts(doc), { [1]: "[x]", [2]: "[x]", [3]: "[x]" });
});

test("one body write renumbers the body, the notes and the text boxes; headers are written per control", async () => {
  const entries = [{ story: "header", tag: t("h"), text: "[?]" }];
  for (let i = 0; i < FAST_CITES_MIN; i++) entries.push({ story: i % 10 ? "body" : i % 20 ? "footnote" : "box", note: i, tag: t(i), text: "[?]" });
  const cites = Object.fromEntries(entries.map((e, i) => [e.tag.slice(CITE_PREFIX.length), "abcdefgh"[i % 8]]));
  const { doc, context } = fakeStories(entries);
  const r = await refresh(context, session(), { store: storeOf(cites) });
  assert.equal(r.fast, true);
  assert.equal(doc.inserted.length, 1);
  assert.ok(Object.values(texts(doc)).every((x) => x !== "[?]"));
  assert.deepEqual(doc.writes.filter((w) => w[0] === "insertText").map((w) => w[1]), ["header"]);
});

test("a section that links a header holding a control keeps the fast path off; linking an empty one does not", () => {
  const PKG = "http://schemas.microsoft.com/office/2006/xmlPackage";
  const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const PR = "http://schemas.openxmlformats.org/package/2006/relationships";
  const sect = (refs) => `<w:sectPr>${refs.map((x) => `<w:headerReference w:type="${x.split(":")[0]}" r:id="${x.split(":")[1]}"/>`).join("")}</w:sectPr>`;
  const part = (name, x) => `<pkg:part pkg:name="${name}"><pkg:xmlData>${x}</pkg:xmlData></pkg:part>`;
  const pack = (s0, s1, relXml = `<Relationships xmlns="${PR}"><Relationship Id="h1" Target="header1.xml"/><Relationship Id="h2" Target="header2.xml"/><Relationship Id="e1" Target="header3.xml"/></Relationships>`) => `<pkg:package xmlns:pkg="${PKG}">${part("/word/document.xml", `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body><w:p><w:pPr>${s0}</w:pPr></w:p>${s1}</w:body></w:document>`)}`
    + part("/word/_rels/document.xml.rels", relXml)
    + part("/word/header1.xml", `<w:hdr xmlns:w="${W}"><w:p><w:sdt><w:sdtPr/></w:sdt></w:p></w:hdr>`) + part("/word/header2.xml", `<w:hdr xmlns:w="${W}"/>`) + part("/word/header3.xml", `<w:hdr xmlns:w="${W}"><w:p/></w:hdr>`) + "</pkg:package>";
  assert.equal(linksHeaders(pack(sect(["default:h1"]), sect(["default:h2"]))), false);
  assert.equal(linksHeaders(pack(sect(["default:h1"]), sect([]))), true);
  assert.equal(linksHeaders(pack(sect(["default:h1"]), "<w:sectPr/>")), true);
  assert.equal(linksHeaders(pack(sect(["default:h1"]), sect([]), `<rel:Relationships xmlns:rel="${PR}"><rel:Relationship Id="h1" Target="header1.xml"/></rel:Relationships>`)), true);
  assert.equal(linksHeaders(pack(sect(["default:h1", "even:e1"]), sect(["default:h2"]))), false);
  assert.equal(linksHeaders(pack(sect([]), sect([]))), false);
});

test("moving the sole body citation into a new text box keeps its stored entry", async () => {
  const s = session();
  const { doc, context } = fakeStories([{ story: "body", tag: t("1"), text: "[1]" }]);
  const store = storeOf({ 1: "a" });
  await refresh(context, s, { store });
  assert.equal(doc.ooxmlReads, 1);
  doc.controls[0].story = "box";
  const r = await refresh(context, s, { store });
  assert.equal(doc.ooxmlReads, 2);
  assert.deepEqual(Object.keys(r.store.citations), ["1"]);
  assert.equal(r.cited, 1);
});

test("moving the sole body citation into an existing comment keeps its stored entry", async () => {
  const s = session();
  const { doc, context } = fakeStories([{ story: "body", tag: t("1"), text: "[1]" }]);
  context.document.body.getComments = () => ({ items: [{ id: "existing" }], load() {} });
  const store = storeOf({ 1: "a" });
  await refresh(context, s, { store });
  assert.equal(doc.ooxmlReads, 1);
  doc.controls[0].story = "comment";
  const r = await refresh(context, s, { store });
  assert.equal(doc.ooxmlReads, 2);
  assert.deepEqual(Object.keys(r.store.citations), ["1"]);
  assert.deepEqual(r.unmanaged, [{ place: "comment", id: "1", text: "[1]" }]);
});

for (const kind of ["footnote", "endnote"]) {
  test(`tracked deletion of only a ${kind} reference keeps its citation pending`, async () => {
    const { context } = fakeStories([
      { story: "body", tag: t("1"), text: "[1]" },
      { story: kind, note: 1, tag: t("2"), text: "[2]", noteDeleted: true },
    ], { tracked: { body: 1 } });
    const r = await refresh(context, session(), { store: storeOf({ 1: "a", 2: "b" }) });
    assert.equal(r.pending, 1);
    assert.equal(r.cited, 1);
    assert.deepEqual(Object.keys(r.store.citations).sort(), ["1", "2"]);
  });
}

test("a citation in a text box that Word does not list is left alone, reported, and not numbered", async () => {
  const { doc, context } = fakeStories([
    { story: "box", tag: t("x"), text: "[?]" },
    { story: "body", tag: t("1"), text: "[?]" },
  ]);
  const real = context.document.contentControls;
  Object.defineProperty(context.document, "contentControls", { get() { const c = real; c.getByTag = () => ({ items: [], load() {} }); return c; } });
  const s = session();
  const r = await refresh(context, s, { store: storeOf({ x: "b", 1: "a" }) });
  assert.deepEqual(r.unmanaged, [{ place: "box", id: "x", text: "[?]" }]);
  assert.deepEqual(texts(doc), { x: "[?]", [1]: "[1]" });
  const again = await refresh(context, s, { store: storeOf({ x: "b", 1: "a" }) });
  assert.deepEqual(again.unmanaged, [{ place: "box", id: "x", text: "[?]" }]);
  assert.equal(again.citations.length, 0);
});
