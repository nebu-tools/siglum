// A stand-in for the parts of Word's API that reading and writing citations
// in every story uses (src/stories.js, src/word.js, src/fast.js). Like Word,
// it queues work and gives values only after sync().
//
// The document is a list of controls in reading order, each
// {story, tag, text, title?, original?, note?, section?, shown?}:
// `story` is "body", "footnote", "endnote", "header", "box" or "comment";
// a note's controls share `note`, the note's number, and sit where its
// reference mark is; a header's control carries the `section` it belongs to,
// and a body control the section it is in. `original` is the text with
// tracked changes rejected, when it differs; `shown` is what Word's `text`
// gives, when that differs from the text. From this list the fake answers
// Word's lists per story and builds the OOXML that body.getOoxml returns.

import { markup, pkg, W } from "./ooxml-fixtures.js";
import { documentControls } from "../src/ooxml.js";

const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const { r, p, del, ins } = markup();
const sdt = (tag, id, content) => `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/><w:id w:val="${id}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;

export function fakeStories(entries, { tracked = {}, failInsert = false, mode = "Off", linked = false } = {}) {
  let nextId = 100;
  const doc = {
    controls: entries.map((e) => ({ section: 0, ...e, id: e.id ?? nextId++, title: e.title ?? "" })),
    syncs: 0, asked: [], writes: [], ooxmlReads: 0, inserted: [], parts: [], mode,
  };
  let queue = [];
  const later = (f) => queue.push(f);
  const live = () => doc.controls.filter((c) => !c.gone);

  const content = (c) => {
    const now = c.text;
    const was = c.original ?? c.text;
    if (now === was) return r(now);
    return (was ? del(was) : "") + (now ? ins(r(now)) : "");
  };
  function ooxml() {
    const byNote = (kind) => {
      const notes = new Map();
      for (const c of live().filter((x) => x.story === kind)) {
        if (!notes.has(c.note)) notes.set(c.note, []);
        notes.get(c.note).push(c);
      }
      return notes;
    };
    const footnotes = byNote("footnote");
    const endnotes = byNote("endnote");
    const sections = Math.max(1, ...live().map((c) => c.section + 1));
    const body = [];
    const refs = new Set();
    let section = 0;
    const sectPr = (s) => (live().some((c) => c.story === "header" && c.section === s) || (linked && s > 0 && !live().some((c) => c.story === "header" && c.section === s) && false)
      ? `<w:sectPr><w:headerReference w:type="default" r:id="rIdH${s}"/></w:sectPr>` : "<w:sectPr/>");
    for (const c of live()) {
      while (c.story !== "header" && c.story !== "comment" && c.section > section) { body.push(p(r(""), sectPr(section))); section++; }
      if (c.story === "body") body.push(p(sdt(c.tag, c.id, content(c))));
      else if (c.story === "box") body.push(p(`<w:r><w:pict><v:textbox><w:txbxContent>${p(sdt(c.tag, c.id, content(c)))}</w:txbxContent></v:textbox></w:pict></w:r>`));
      else if ((c.story === "footnote" || c.story === "endnote") && !refs.has(`${c.story}:${c.note}`)) {
        refs.add(`${c.story}:${c.note}`);
        const mark = `<w:r><w:${c.story}Reference w:id="${c.note}"/></w:r>`;
        body.push(p(c.noteDeleted ? `<w:del w:id="9" w:author="A">${mark}</w:del>` : mark));
      }
    }
    while (section < sections - 1) { body.push(p(r(""), sectPr(section))); section++; }
    const notesPart = (kind, notes) => [`/word/${kind}s.xml`, `application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}s+xml`,
      `<pkg:xmlData><w:${kind}s xmlns:w="${W}">${[...notes].map(([n, cs]) => `<w:${kind} w:id="${n}">${p(`<w:r><w:${kind}Ref/></w:r>` + cs.map((c) => sdt(c.tag, c.id, content(c))).join(""))}</w:${kind}>`).join("")}</w:${kind}s></pkg:xmlData>`];
    const parts = [];
    if (footnotes.size) parts.push(notesPart("footnote", footnotes));
    if (endnotes.size) parts.push(notesPart("endnote", endnotes));
    const headers = [...new Set(live().filter((c) => c.story === "header").map((c) => c.section))];
    if (headers.length) {
      parts.push(["/word/_rels/document.xml.rels", "application/vnd.openxmlformats-package.relationships+xml", `<pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${headers.map((s) => `<Relationship Id="rIdH${s}" Type="${REL}/header" Target="header${s}.xml"/>`).join("")}</Relationships></pkg:xmlData>`]);
      for (const s of headers) parts.push([`/word/header${s}.xml`, "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml", `<pkg:xmlData><w:hdr xmlns:w="${W}">${p(live().filter((c) => c.story === "header" && c.section === s).map((c) => sdt(c.tag, c.id, content(c))).join(""))}</w:hdr></pkg:xmlData>`]);
    }
    const comments = live().filter((c) => c.story === "comment");
    if (comments.length) parts.push(["/word/comments.xml", "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml", `<pkg:xmlData><w:comments xmlns:w="${W}"><w:comment w:id="0">${p(comments.map((c) => sdt(c.tag, c.id, content(c))).join(""))}</w:comment></w:comments></pkg:xmlData>`]);
    const last = sectPr(sections - 1);
    return pkg(`<w:document xmlns:w="${W}" xmlns:r="${REL}" xmlns:v="urn:schemas-microsoft-com:vml"><w:body>${body.join("")}${last}</w:body></w:document>`, parts);
  }

  function proxy(c) {
    return {
      get tag() { return c.tag; },
      set tag(v) { c.tag = v; },
      get title() { return c.title; },
      set title(v) { c.title = v; },
      get id() { return c.id; },
      get text() { return c.shown ?? c.text; },
      placeholderText: "",
      load() {},
      insertText(text) { doc.writes.push(["insertText", c.story, c.tag, text]); c.text = text; delete c.shown; delete c.original; return { font: {} }; },
      delete() { doc.writes.push(["delete", c.story, c.tag]); c.gone = true; },
      getTrackedChanges() { const t = { load() { later(() => { t.items = Array(tracked[c.story] ?? 0).fill({}); }); } }; return t; },
    };
  }
  const collection = (filter) => {
    const coll = {
      items: undefined,
      load() { later(() => { coll.items = live().filter(filter).map(proxy); }); },
      getByIdOrNullObject(id) {
        const c = live().find((x) => filter(x) && x.id === id);
        const out = c ? proxy(c) : { load() {} };
        out.isNullObject = !c;
        return out;
      },
    };
    return coll;
  };
  const trackedOf = (story) => () => {
    doc.asked.push("trackedChanges:" + story);
    const t = { load() { if (tracked[story] === "move") later(() => { throw new Error("GeneralException"); }); else later(() => { t.items = Array(tracked[story] ?? 0).fill({}); }); } };
    return t;
  };
  const story = (name) => ({ get contentControls() { return collection((c) => c.story === name); }, getTrackedChanges: trackedOf(name) });
  const notesOf = (kind) => {
    const n = { load() { later(() => { n.items = [...new Set(live().filter((c) => c.story === kind).map((c) => c.note))].map(() => ({})); }); } };
    return n;
  };
  const sectionCount = () => Math.max(1, ...live().map((c) => c.section + 1));
  const headerOf = (s, kind) => ({
    // A linked header shows the first section's.
    get contentControls() { return collection((c) => c.story === "header" && kind === "Primary" && (c.section === s || (linked && c.section === 0))); },
    getTrackedChanges: trackedOf("header"),
  });

  const nsOf = (xml) => /xmlns="([^"]+)"/.exec(xml)?.[1] ?? "";
  const context = {
    document: {
      get changeTrackingMode() { return doc.mode; },
      set changeTrackingMode(v) { doc.mode = v; },
      load() {},
      body: {
        ...story("body"),
        get footnotes() { return notesOf("footnote"); },
        get endnotes() { return notesOf("endnote"); },
        getComments() { const c = { load() { later(() => { c.items = live().filter((x) => x.story === "comment").map((x) => ({ id: String(x.id) })); }); } }; return c; },
        getOoxml() { doc.asked.push("ooxml"); doc.ooxmlReads++; const x = {}; later(() => { x.value = ooxml(); }); return x; },
        insertOoxml(xml) {
          doc.inserted.push(xml);
          later(() => {
            if (failInsert) throw new Error("Word is busy");
            const read = documentControls(xml).controls;
            for (const c of live()) {
              if (c.story === "header" || c.story === "comment") continue;
              const x = read.find((y) => y.tag === c.tag && y.place === c.story);
              if (x) c.text = x.current;
            }
          });
        },
      },
      getFootnoteBody: () => story("footnote"),
      getEndnoteBody: () => story("endnote"),
      get sections() {
        const s = { items: undefined, load() { later(() => { s.items = Array.from({ length: sectionCount() }, (_, i) => ({ getHeader: (k) => headerOf(i, k), getFooter: () => ({ contentControls: collection(() => false), getTrackedChanges: trackedOf("footer") }) })); }); } };
        return s;
      },
      get contentControls() {
        const all = collection((c) => c.story !== "comment");
        all.getByTag = (tag) => collection((c) => c.story !== "comment" && c.tag === tag);
        return all;
      },
      get customXmlParts() {
        return {
          getByNamespace(ns) { const c = { load() {}, items: doc.parts.filter((x) => x.ns === ns) }; return c; },
          add(xml) {
            const part = { ns: nsOf(xml), xml, setXml(x) { part.xml = x; }, getXml() { const y = {}; later(() => { y.value = part.xml; }); return y; }, delete() { doc.parts.splice(doc.parts.indexOf(part), 1); } };
            doc.parts.push(part);
            return part;
          },
        };
      },
    },
    async sync() {
      doc.syncs++;
      const todo = queue;
      queue = [];
      for (const f of todo) f();
    },
  };
  return { doc, context, ooxml };
}
