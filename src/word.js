// Reads and writes the document through Office.js. All decisions are in model.js.
//
// Every operation takes a session: {renderer, locale}. `locale` is the
// language a new document gets for its citations and bibliographies.
/* global Word */

import {
  NS, BACKUP_NS, CITE_PREFIX, BIB_TAG, CITE_NEW,
  emptyStore, storeToXml, storeFromXml, newId, citeTitle, findMarkers, mayTouch, plan, paragraphsOf, resolveStyle,
} from "./model.js";
import { documentText, UserError } from "./messages.js";
import { paragraphStyle, runXml, runsText, escapeXml } from "./ooxml.js";
import { fastEligible, fastCites } from "./fast.js";
import { isCite, isOurs, readControls, readLists, findControls, resolveControls, reachesStories, idKey, signatureOf as signatureOfLists, signature as storySignature } from "./stories.js";
import { followOrder, STORIES } from "./order.js";

export { readControls };

// Hanging indent of bibliography entries, in points (1 cm).
const HANG = 28.35;

// The store's custom XML part, as openStore found it in a request context.
const storePart = new WeakMap();
// The backup's custom XML part, likewise.
const backupPart = new WeakMap();

/**
 * Queues the store's save. It is written with the next sync; queue it with
 * other writes to save a round trip. `save` syncs at once.
 *
 * The backup goes in the same batch: the last saved store survives a damaged
 * main part. Saved stores always parse, so rotating needs no extra read.
 */
async function queueStore(context, store) {
  let part = storePart.get(context);
  let backup = backupPart.get(context);
  if (part === undefined || backup === undefined) {
    const parts = context.document.customXmlParts.getByNamespace(NS);
    const backups = context.document.customXmlParts.getByNamespace(BACKUP_NS);
    parts.load("items");
    backups.load("items");
    await context.sync();
    part = parts.items[0] ?? null;
    backup = backups.items[0] ?? null;
    storePart.set(context, part);
    backupPart.set(context, backup);
  }
  const backupXml = storeToXml(store, BACKUP_NS);
  if (part) part.setXml(storeToXml(store));
  else storePart.set(context, context.document.customXmlParts.add(storeToXml(store)));
  if (backup) backup.setXml(backupXml);
  else backupPart.set(context, context.document.customXmlParts.add(backupXml));
}

async function saveStore(context, store) {
  await queueStore(context, store);
  await context.sync();
}

/**
 * The document's store. Every operation starts here. A document without one
 * gets an empty store in the session's language; the next save keeps it.
 */
export async function openStore(context, session) {
  const parts = context.document.customXmlParts.getByNamespace(NS);
  parts.load("items");
  await context.sync();
  if (!parts.items.length) return emptyStore(session.renderer.resolve(session.locale));
  storePart.set(context, parts.items[0]);
  const xml = parts.items[0].getXml();
  await context.sync();
  return storeFromXml(xml.value);
}

/**
 * Health of the store and its backup: each is "ok", "missing", or "broken"
 * (present but unreadable). The pane offers a restore exactly when the main
 * store is not ok but the backup is.
 */
export async function backupStatus(context) {
  const statusOf = async (ns) => {
    const parts = context.document.customXmlParts.getByNamespace(ns);
    parts.load("items");
    await context.sync();
    if (!parts.items.length) return "missing";
    const xml = parts.items[0].getXml();
    await context.sync();
    try {
      storeFromXml(xml.value);
      return "ok";
    } catch {
      return "broken";
    }
  };
  return { main: await statusOf(NS), backup: await statusOf(BACKUP_NS) };
}

/**
 * Reads the backup, validates it and writes it over a missing or damaged
 * main store. Returns the restored store; the caller selects its renderer
 * and refreshes, so an APA document does not refresh as NLM first. Throws
 * when there is no backup to restore.
 */
export async function restoreBackup(context, session) {
  const backups = context.document.customXmlParts.getByNamespace(BACKUP_NS);
  backups.load("items");
  await context.sync();
  const backup = backups.items[0];
  if (!backup) throw new UserError("error.noBackup");
  const xml = backup.getXml();
  await context.sync();
  const store = storeFromXml(xml.value);
  const mains = context.document.customXmlParts.getByNamespace(NS);
  mains.load("items");
  await context.sync();
  if (mains.items[0]) mains.items[0].setXml(storeToXml(store));
  else context.document.customXmlParts.add(storeToXml(store));
  return store;
}

/**
 * Removes Siglum from the document: our content controls keep their text
 * but lose the controls, and the store and its backup go with them. A
 * refresh afterwards writes nothing.
 */
export async function unlinkDocument(context, session) {
  const parts = [NS, BACKUP_NS].map((ns) => context.document.customXmlParts.getByNamespace(ns));
  for (const p of parts) p.load("items");
  await context.sync();
  const read = await readControls(context, session, { force: true });
  await resolveControls(context, session, read, read.items.map((_, i) => i));
  for (const p of parts) for (const part of p.items) part.delete();
  await writeUntracked(context, () => {
    for (const x of read.items) x.cc?.delete(true);
  });
  session.order = null;
  return refresh(context, session);
}

function setFont(range, run) {
  range.font.italic = !!run.italic;
  range.font.bold = !!run.bold;
  range.font.superscript = !!run.superscript;
  range.font.subscript = !!run.subscript;
}

const plain = (runs) => runs.every((r) => !r.italic && !r.bold && !r.superscript && !r.subscript);

/**
 * Replaces the text of a citation or a bibliography entry. Plain text is one
 * write; only formatted runs cost a write each. Every write into a citation
 * costs Word about as much as the next (15–20 ms in a document of 4,000
 * citations), so the count of writes is the cost.
 */
function writeRuns(target, runs) {
  if (plain(runs)) { target.insertText(runsText(runs), "Replace"); return; }
  runs.forEach((run, i) => setFont(target.insertText(run.text, i ? "End" : "Replace"), run));
}

/**
 * A bibliography's entries as one OOXML package, each a paragraph with a
 * hanging indent and the paragraph style `style` of the bibliography's first
 * paragraph (its style, not its list, indent or run properties), so its style
 * stays. Word takes 300 entries in one piece in
 * a quarter of a second, against about 6 ms for each single entry.
 */
function entriesOoxml(entries, style) {
  const props = `<w:pPr>${style ? `<w:pStyle w:val="${escapeXml(style)}"/>` : ""}<w:ind w:left="${Math.round(HANG * 20)}" w:hanging="${Math.round(HANG * 20)}"/></w:pPr>`;
  const body = entries.map((runs) => `<w:p>${props}${runs.map((run) => runXml(run)).join("")}</w:p>`).join("");
  return `<pkg:package xmlns:pkg="http://schemas.microsoft.com/office/2006/xmlPackage"><pkg:part pkg:name="/_rels/.rels" pkg:contentType="application/vnd.openxmlformats-package.relationships+xml"><pkg:xmlData><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships></pkg:xmlData></pkg:part><pkg:part pkg:name="/word/document.xml" pkg:contentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"><pkg:xmlData><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>${body}</w:body></w:document></pkg:xmlData></pkg:part></pkg:package>`;
}

/**
 * Reads what writing the bibliographies `bibs` needs, in one sync, and
 * returns a function that queues the writes: entry by entry where the plan
 * has hunks and the bibliography still has the paragraphs the plan was made
 * from, otherwise the whole bibliography in one piece.
 */
async function prepareBibliographies(context, bibs) {
  const all = bibs.map((b) => {
    const cc = context.document.body.contentControls.getByIdOrNullObject(b.id);
    const ps = cc.paragraphs;
    ps.load("items/text");
    return { b, cc, ps, first: cc.paragraphs.getFirst().getOoxml() };
  });
  if (all.length) await context.sync();
  // Read before anything is written: an unreadable paragraph stops the refresh.
  for (const x of all) x.style = x.cc.isNullObject ? null : paragraphStyle(x.first.value);
  return () => {
    for (const { b, cc, ps, style } of all) {
      if (cc.isNullObject) continue;
      // Word can drop the whole control when its last paragraph is deleted
      // (seen before a section break), so trailing paragraphs go as one
      // range that ends before the last paragraph mark. With none to keep in
      // front of them, the bibliography is written whole.
      const dropsAll = b.hunks?.some((h) => h.at + h.remove === ps.items.length && h.at + Math.min(h.remove, h.insert.length) === 0);
      if (!b.hunks || ps.items.length !== b.paragraphs || dropsAll) {
        cc.getRange("Content").insertOoxml(entriesOoxml(b.entries, style), "Replace");
        continue;
      }
      for (const h of [...b.hunks].reverse()) {
        const keep = Math.min(h.remove, h.insert.length);
        for (let t = 0; t < keep; t++) writeRuns(ps.items[h.at + t], b.entries[h.insert[t]]);
        // A paragraph added before the first or after the last one goes in
        // through the control, so that it stays inside it.
        const extra = h.insert.slice(keep).map((j) => b.entries[j]);
        const after = h.at + keep - 1;
        const add = (where) => (runs) => {
          const q = where === "After" ? ps.items[after].insertParagraph("", "After") : cc.insertParagraph("", where);
          writeRuns(q, runs);
          q.leftIndent = HANG;
          q.firstLineIndent = -HANG;
        };
        if (after === ps.items.length - 1) extra.forEach(add("End"));
        else if (after < 0) [...extra].reverse().forEach(add("Start"));
        else [...extra].reverse().forEach(add("After"));
        const from = h.at + keep;
        const to = h.at + h.remove;
        if (to > from && to === ps.items.length) {
          ps.items[from - 1].getRange("Content").getRange("End").expandTo(ps.items[to - 1].getRange("Content").getRange("End")).delete();
        } else {
          for (let t = from; t < to; t++) ps.items[t].delete();
        }
      }
    }
  };
}

/**
 * Queues `write` with track changes off and the mode restored in the same
 * batch, so nothing the person types meanwhile goes untracked.
 */
async function writeUntracked(context, write) {
  const doc = context.document;
  doc.load("changeTrackingMode");
  await context.sync();
  const was = doc.changeTrackingMode;
  if (was !== "Off") doc.changeTrackingMode = "Off";
  try {
    write();
  } finally {
    if (was !== "Off") doc.changeTrackingMode = was;
    await context.sync();
  }
}

async function withTracking(context, mode, fn) {
  const doc = context.document;
  doc.load("changeTrackingMode");
  await context.sync();
  const was = doc.changeTrackingMode;
  if (was === mode) return fn();
  doc.changeTrackingMode = mode;
  await context.sync();
  try {
    return await fn();
  } finally {
    doc.changeTrackingMode = was;
    await context.sync();
  }
}

/** Citations per batch while numbers change: about half a second of Word's time in a large document. */
export const CHUNK = 30;

/**
 * Brings numbers and bibliographies up to date. Citations in `fresh` (Word
 * content control ids) were just added by the person and follow the
 * document's track-changes mode. Everything else is derived and is written
 * untracked, so renumbering does not bury the real changes in review.
 *
 * It writes only what differs: removed leftovers, the store, the
 * bibliographies and the first `CHUNK` citations. What is left comes back as
 * `work`, for writeChunk; the pane writes it in batches while it stays
 * usable. A document left half written, by a closed pane or document, is put
 * right by the next refresh, which plans from what the document holds.
 *
 * With track changes off, no revisions and enough citations to write, one
 * whole-body OOXML write replaces the per-control writes instead, after
 * bibliographies and leftovers went through the existing path; every
 * rewritten control's text is checked against the plan: what the check
 * or the write leaves behind, the per-control path heals. The result says
 * whether the body write ran (`fast`), so the e2e suite can assert on the
 * path taken.
 */
export async function refresh(context, session, { fresh = [], store } = {}) {
  store = store ?? await openStore(context, session);
  let read = await readControls(context, session);
  const { locale } = store.settings;
  const opts = { locale, bibEmpty: documentText(locale).bibEmpty };
  const planFrom = (r) => plan(r.controls, store, session.renderer, { ...opts, elsewhere: r.unmanaged.map((u) => u.id) });
  // Stored entries of citations in comments and in text boxes Word does not
  // list are kept from the last OOXML read; readControls reads it again when
  // a comment comes or goes.
  let p = planFrom(read);
  const freshIds = new Set(fresh.map((id) => idKey(id)));
  const missingFresh = freshIds.size && ![...freshIds].every((id) => read.items.some((x) => x.id === id));
  const prunes = Boolean(p.store && Object.keys(store.citations).some((id) => !(id in p.store.citations)));
  if (!read.ooxml && (missingFresh || prunes)) {
    // A citation may have been added or moved where the lists do not reach,
    // such as a text box or an existing comment.
    read = await readControls(context, session, { force: true, lists: read.lists });
    p = planFrom(read);
  }
  // A text box's control is found when it needs a write. One that Word does
  // not list leaves the plan, which is made again without it.
  const isFresh = (i) => freshIds.has(read.items[i].id);
  const touch = (q) => [...q.removes, ...q.citations.filter((c) => isFresh(c.index) || !fastEligible({ tracked: read.tracked, bibs: q.bibs.length, removes: q.removes.length, cites: q.citations.length, withOthers: true })).map((c) => c.index)];
  const lost = await resolveControls(context, session, read, touch(p));
  if (lost.length) {
    const gone = new Set(lost);
    const keep = (_, i) => !gone.has(i);
    read = { ...read, items: read.items.filter(keep), controls: read.controls.filter(keep), unmanaged: [...read.unmanaged, ...lost.map((i) => ({ place: "box", id: read.items[i].tag.slice(CITE_PREFIX.length), text: read.controls[i].current }))] };
    p = planFrom(read);
    await resolveControls(context, session, read, touch(p));
  }
  const { items, controls, tracked } = read;
  const ccs = items.map((x) => x.cc);
  const bibs = p.bibs.map((b) => ({ id: ccs[b.index].id, entries: b.entries, hunks: b.hunks, paragraphs: paragraphsOf(controls[b.index].current).length }));
  const writeBibs = await prepareBibliographies(context, bibs);
  const own = p.citations.filter((c) => isFresh(c.index) && ccs[c.index]);
  for (const c of own) writeRuns(ccs[c.index], c.runs);
  if (p.store) await saveStore(context, p.store);
  else if (own.length) await context.sync();
  const restCites = p.citations.filter((c) => !own.includes(c));
  let rest = restCites.map((c) => ({ story: items[c.index].story, id: items[c.index].id, tag: items[c.index].tag, runs: c.runs }));
  const total = rest.length;
  // Whether the body write ran: the e2e suite asserts on it.
  let fast = false;
  let fastWhy = null;
  if (total || bibs.length || p.removes.length) {
    if (fastEligible({ tracked, bibs: bibs.length, removes: p.removes.length, cites: total, withOthers: true })) {
      // Bibliographies and leftovers go first through the existing path, so
      // the body the fast path reads already holds them; what it leaves
      // behind, the batches below write per control.
      if (bibs.length || p.removes.length) {
        await writeUntracked(context, () => {
          for (const i of p.removes) ccs[i].delete(false);
          writeBibs();
        });
      }
      const out = await fastCites(context, session, items, controls, p.citations, rest);
      rest = out.left;
      fast = out.wrote;
      fastWhy = out.why ?? null;
    } else {
      await writeUntracked(context, () => {
        for (const i of p.removes) ccs[i].delete(false);
        writeBibs();
      });
    }
  }
  // A text box's citation keeps, until the next OOXML read, the text written to it.
  const written = new Map(p.citations.map((c) => [`${items[c.index].story}:${items[c.index].id}`, runsText(c.runs)]));
  for (const o of session.order ?? []) if (o.story === "box" && written.has(`box:${o.id}`)) o.text = written.get(`box:${o.id}`);
  const work = { citations: rest, total, done: total - rest.length };
  // The order of the controls as this refresh leaves it, for the watcher.
  // Text writes change no tags, so this also holds when the first batch below fails.
  const removed = new Set(p.removes.map((i) => items[i]));
  if (removed.size) session.order = session.order.filter((o) => ![...removed].some((x) => x.story === o.story && x.id === o.id));
  const left = Object.fromEntries(Object.entries(read.lists.lists).map(([s, xs]) => [s, xs.filter((x) => !removed.has(x))]));
  const signature = signatureOfLists(left);
  const result = { ...p, store: p.store ?? store, signature, fast, fastWhy, unmanaged: read.unmanaged };
  if (rest.length) {
    // The first batch runs here, before the queue sees the plan: a failure
    // leaves the work untouched for the queue's batches, which plan again
    // after dropped writes, instead of throwing the plan away.
    try {
      await writeChunk(context, work);
    } catch (e) {
      console.error(e);
      return { ...result, work };
    }
  }
  return { ...result, work: work.citations.length ? work : null };
}

/**
 * Writes the next batch of `work.citations` untracked, in whatever story
 * each is, and takes them off the list. A control that is gone meanwhile is
 * skipped.
 */
export async function writeChunk(context, work, size = CHUNK) {
  const batch = work.citations.slice(0, size);
  const found = findControls(context, batch);
  // The controls are found in the same sync that reads the track-changes mode.
  await writeUntracked(context, () => {
    found().forEach((cc, i) => { if (cc) writeRuns(cc, batch[i].runs); });
  });
  work.citations = work.citations.slice(batch.length);
  work.done += batch.length;
  return work;
}

function tagCitation(cc, id, items, text) {
  cc.tag = CITE_PREFIX + id;
  cc.title = citeTitle(items);
  cc.placeholderText = text.citePlaceholder;
  cc.appearance = "BoundingBox";
}

/**
 * The citation at the cursor, for the edit UI: its store id and items, or
 * null when the cursor is not in a citation. Read-only, so the pane calls
 * it outside the queue.
 */
export async function citationAtCursor(context, session) {
  const store = await openStore(context, session);
  const sel = context.document.getSelection();
  const host = sel.parentContentControlOrNullObject;
  host.load("tag");
  await context.sync();
  if (host.isNullObject || !isCite(host)) return null;
  const id = host.tag.slice(CITE_PREFIX.length);
  return { id, items: store.citations[id] ?? [] };
}

/**
 * Replaces one citation's items and brings the document up to date. With no
 * items the citation is deleted instead, like a leftover: the refresh drops
 * it and prunes the store. The pane runs this through the queue, like every
 * other operation, so it cannot interleave with batches that are still
 * writing.
 */
export async function editCitation(context, session, id, items, { store } = {}) {
  store = store ?? await openStore(context, session);
  const read = await readControls(context, session);
  const at = read.items.findIndex((x) => x.tag === CITE_PREFIX + id);
  if (at < 0 || (await resolveControls(context, session, read, [at])).length) throw new UserError("error.noSuchCitation");
  const ccs = read.items.map((x) => x.cc);
  if (!items.length) {
    await writeUntracked(context, () => { ccs[at].delete(false); });
    return refresh(context, session, { store });
  }
  ccs[at].title = citeTitle(items);
  const next = { ...store, citations: { ...store.citations, [id]: items } };
  await saveStore(context, next);
  return refresh(context, session, { store: next });
}

/**
 * Cites `items` at the cursor. Inside an existing citation the items join it,
 * so a click on [3] and a pick gives [3,4]. With track changes on they become a
 * citation of their own right after it, which review can reject on its own.
 *
 * The cursor may be in the body, a note, a header or a text box. A new
 * citation in the body gets its number first, from the order of the tags in
 * each story and the reading order the last refresh left, and `onVisible`
 * is called; then refresh brings the rest up to date. Anywhere else, or
 * where that order leaves a doubt, refresh gives the number.
 */
export async function insertCitation(context, session, items, { onVisible } = {}) {
  const store = await openStore(context, session);
  const sel = context.document.getSelection();
  const host = sel.parentContentControlOrNullObject;
  host.load("tag,title,id");
  context.document.load("changeTrackingMode");
  await context.sync();
  let cc;
  let all = items;
  const inCite = !host.isNullObject && isCite(host);
  if (inCite && context.document.changeTrackingMode === "Off") {
    const before = store.citations[host.tag.slice(CITE_PREFIX.length)] ?? [];
    all = [...before, ...items.filter((x) => !before.some((b) => b.id === x.id))];
    cc = host;
  } else if (inCite) {
    cc = host.getRange("After").insertText(CITE_NEW, "Replace").insertContentControl();
  } else if (!host.isNullObject && host.tag === BIB_TAG) {
    throw new UserError("error.inBibliography");
  } else {
    cc = sel.insertText(CITE_NEW, "End").insertContentControl();
  }
  // A new id each time, so copies of a citation elsewhere keep their items.
  const id = newId();
  const { locale } = store.settings;
  tagCitation(cc, id, all, documentText(locale));
  cc.load("id");
  await context.sync();
  const next = { ...store, citations: { ...store.citations, [id]: all } };
  // Its number, from the order of the tags alone: texts cost twice as much to read.
  const { lists } = await readLists(context, session, { texts: false });
  const order = followOrder(session.order, Object.fromEntries(STORIES.map((s) => [s, (lists[s] ?? []).map((x) => x.id)])));
  if (order) {
    const byId = new Map(STORIES.flatMap((s) => (lists[s] ?? []).map((x) => [`${s}:${x.id}`, x])));
    const ours = order.map((o) => byId.get(`${o.story}:${o.id}`));
    const at = ours.findIndex((x) => x.cc && x.cc.id === cc.id);
    const quick = ours.map((x) => (isCite(x) ? { kind: "cite", tag: x.tag, title: x.title, current: CITE_NEW, original: CITE_NEW, place: x.story } : { kind: "bib", current: "" }));
    const first = plan(quick, next, session.renderer, { locale }).citations.find((c) => c.index === at);
    if (first) writeRuns(cc, first.runs);
  }
  cc.getRange("After").select("End");
  // The number, the cursor and the store go to Word in one batch.
  await saveStore(context, next);
  if (order) onVisible?.();
  return refresh(context, session, { fresh: [cc.id], store: next });
}

/**
 * Adds a bibliography for the citations since the previous one. An empty or
 * fully selected paragraph, such as a placeholder in a template, becomes the
 * bibliography; otherwise it goes below the cursor's paragraph. Like its
 * entries, the bibliography is written untracked.
 */
export async function insertBibliography(context, session) {
  const store = await openStore(context, session);
  await withTracking(context, "Off", () => addBibliography(context, documentText(store.settings.locale)));
  return refresh(context, session, { store });
}

async function addBibliography(context, text) {
  const sel = context.document.getSelection();
  const host = sel.parentContentControlOrNullObject;
  host.load("tag");
  sel.load("text");
  const para = sel.paragraphs.getFirst();
  para.load("text,styleBuiltIn");
  await context.sync();
  if (!host.isNullObject && isOurs(host)) throw new UserError("error.inControl");
  const whole = !para.text.trim() || sel.text.trim() === para.text.trim();
  const target = whole ? para : para.insertParagraph("", "After");
  if (!whole && /^Heading/.test(para.styleBuiltIn)) target.styleBuiltIn = Word.Style.normal;
  target.load("isListItem");
  await context.sync();
  // The entries bring their own numbers.
  if (target.isListItem) target.detachFromList();
  target.insertText(text.bibEmpty, "Replace");
  const cc = target.insertContentControl();
  cc.tag = BIB_TAG;
  cc.title = text.bibTitle;
  cc.appearance = "BoundingBox";
  await context.sync();
}

// Beyond this many "@" in the body, all paragraphs are read at once instead of one per "@".
const PARAGRAPHS_MAX = 400;

// Word's literal search takes at most this many characters, and "^" starts a
// special code such as "^p" in it, so a caret is searched as "^^".
const SEARCH_MAX = 255;
const searchText = (s) => s.replace(/\^/g, "^^");
// Where a search text may be cut: not inside a surrogate pair, and not before
// a combining mark or a joiner, which belong to the character before them.
const ATTACHES = /[\p{M}\u200c\u200d]|[\udc00-\udfff]/u;

/** The longest piece of `text` from its start (or its end) that one search can take. */
function piece(text, fromEnd) {
  let n = 0;
  let len = 0;
  for (const c of fromEnd ? [...text].reverse() : text) {
    // Word counts UTF-16 units, and the caret is searched doubled.
    len += c === "^" ? 2 : c.length;
    if (len > SEARCH_MAX) break;
    n += c.length;
  }
  if (fromEnd) { while (n > 0 && ATTACHES.test(text[text.length - n])) n--; return text.slice(text.length - n); }
  while (n > 0 && ATTACHES.test(text[n])) n--;
  return text.slice(0, n);
}

// How a range compares with a content control's range: inside it, or clear of it.
// Any other relation means that the two overlap.
const INSIDE = new Set(["Inside", "InsideStart", "InsideEnd", "Equal"]);
const APART = new Set(["Before", "After", "AdjacentBefore", "AdjacentAfter", "Unrelated"]);

/** Where `needle` starts in `text`, without overlaps and in order, as Word's search reports it. */
function occurrences(text, needle) {
  const at = new Map();
  for (let i = text.indexOf(needle); i !== -1; i = text.indexOf(needle, i + needle.length)) at.set(i, at.size);
  return at;
}

/**
 * Finds the typed `@key` markers: [{range, items, text}], and in `lost` the
 * texts of markers that the search could not pin down.
 *
 * Word's wildcard search cannot do this. There "@" is an operator, and a
 * pattern cannot say "at the start of a word". So a plain search first tells
 * whether the document has an "@" at all. If it has, model.findMarkers reads
 * each paragraph's text, and a plain search inside the paragraph gives each
 * group's range: one search for the group's text, or for a group longer than
 * a search can be, one for its start and one for its end and the range
 * between them. Each distinct text is searched once per paragraph, and the
 * group is the hit at its place among the text's occurrences. Only the
 * paragraphs with an "@" are read, and the controls only when there is a marker. A group whose
 * range does not read exactly as the paragraph's text does is lost, and so is
 * one that reaches into or over a citation or a bibliography, so nothing is
 * replaced on a guess.
 *
 * It searches the body, the footnotes, the endnotes and every section's
 * headers and footers, unless the host does not reach them (`session.reach`)
 * or there is no session. Text boxes are not searched. In the body alone all
 * this takes four syncs; the other stories add one, and three more for each
 * that holds an "@".
 */
export async function locateMarkers(context, session = { reach: { stories: false } }) {
  const doc = context.document;
  const bodies = [doc.body];
  if (reachesStories(session)) {
    // Word refuses the notes' body of a document without notes: count them first.
    const notes = [doc.body.footnotes, doc.body.endnotes];
    for (const n of notes) n.load("items");
    const sections = doc.sections;
    sections.load("items");
    await context.sync();
    if (notes[0].items.length) bodies.push(doc.getFootnoteBody());
    if (notes[1].items.length) bodies.push(doc.getEndnoteBody());
    for (const sec of sections.items) for (const kind of ["Primary", "FirstPage", "EvenPages"]) bodies.push(sec.getHeader(kind), sec.getFooter(kind));
  }
  const probes = bodies.map((b) => { const r = b.search("@", { matchCase: true }); r.load("items"); return r; });
  await context.sync();
  const markers = [];
  const lost = [];
  // A linked header is searched once for each section that shows it: its paragraphs count once.
  const seen = new Set();
  for (let i = 0; i < bodies.length; i++) {
    if (!probes[i].items.length) continue;
    const r = await locateIn(context, bodies[i], probes[i].items, i ? seen : null);
    markers.push(...r.markers);
    lost.push(...r.lost);
  }
  return { markers, lost };
}

/** locateMarkers in one body, whose search for "@" found `hits`. Outside the main body, `seen` holds the paragraphs read before. */
async function locateIn(context, body, hits, seen) {
  // Only the paragraphs that hold an "@" are read: a document with a few
  // e-mail addresses does not pay for reading all of its text.
  let paragraphs;
  if (!seen && hits.length > PARAGRAPHS_MAX) {
    paragraphs = body.paragraphs;
    paragraphs.load("items/text");
    await context.sync();
    paragraphs = paragraphs.items;
  } else {
    const each = hits.map((r) => { const p = r.paragraphs.getFirst(); p.load(seen ? "text,uniqueLocalId" : "text"); return p; });
    const same = each.map((p, i) => (i ? p.getRange("Whole").compareLocationWith(each[i - 1].getRange("Whole")) : null));
    await context.sync();
    paragraphs = each.filter((p, i) => !i || same[i].value !== "Equal");
    if (seen) {
      paragraphs = paragraphs.filter((p) => !seen.has(p.uniqueLocalId));
      for (const p of paragraphs) seen.add(p.uniqueLocalId);
    }
  }
  const lost = [];
  const groups = [];
  const marked = paragraphs.filter((p) => p.text.includes("@")).map((p) => ({ p, groups: findMarkers(p.text) })).filter((x) => x.groups.length);
  if (!marked.length) return { markers: [], lost: [] };
  const controls = body.contentControls;
  controls.load("items/tag,items/text");
  for (const { p, groups: found } of marked) {
    const searches = new Map();
    const find = (text, at) => {
      let s = searches.get(text);
      if (!s) {
        s = { at: occurrences(p.text, text), hits: p.search(searchText(text), { matchCase: true }) };
        s.hits.load("items");
        searches.set(text, s);
      }
      return { s, nth: s.at.get(at) };
    };
    for (const g of found) {
      if (searchText(g.text).length <= SEARCH_MAX) { groups.push({ g, ends: [find(g.text, g.start)] }); continue; }
      const head = piece(g.text, false);
      const tail = piece(g.text, true);
      if (!head || !tail) { lost.push(g.text); continue; }
      groups.push({ g, ends: [find(head, g.start), find(tail, g.end - tail.length)] });
    }
  }
  await context.sync();
  // A marker must not touch a citation or a bibliography, at any depth. Word
  // compares a group's range only with the controls whose text can meet it.
  const ours = controls.items.filter(isOurs);
  const whole = new Map();
  for (const group of groups) {
    group.near = ours.filter((cc) => mayTouch(group.g.text, cc.text));
    for (const cc of group.near) if (!whole.has(cc)) whole.set(cc, cc.getRange("Whole"));
  }

  const found = [];
  for (const { g, ends, near } of groups) {
    // The paragraph's text and the search must agree on where the marker is.
    if (ends.some(({ s, nth }) => nth === undefined || s.hits.items.length !== s.at.size)) { lost.push(g.text); continue; }
    const [head, tail] = ends.map(({ s, nth }) => s.hits.items[nth]);
    const range = tail ? head.expandTo(tail) : head;
    range.load("text");
    found.push({ range, g, inside: near.map((cc) => range.compareLocationWith(whole.get(cc))) });
  }
  await context.sync();
  const markers = [];
  for (const { range, g, inside } of found) {
    if (range.text !== g.text) lost.push(g.text);
    else if (inside.every((x) => APART.has(x.value))) markers.push({ range, items: g.items, text: g.text });
    else if (!inside.some((x) => INSIDE.has(x.value))) lost.push(g.text);
  }
  return { markers, lost };
}
/**
 * Turns typed `@key` markers into citations and brings the document up to
 * date. A marker with an unknown key stays as text and comes back in
 * `unknownMarkers`.
 */
export async function convertMarkers(context, session) {
  const store = await openStore(context, session);
  const { markers, lost } = await locateMarkers(context, session);
  const text = documentText(store.settings.locale);
  const citations = { ...store.citations };
  const made = [];
  const unknown = [];
  for (const m of markers) {
    const missing = m.items.filter((x) => !store.sources[x.id]).map((x) => x.id);
    if (missing.length) { unknown.push({ text: m.text, keys: missing }); continue; }
    const id = newId();
    const cc = m.range.insertText(CITE_NEW, "Replace").insertContentControl();
    tagCitation(cc, id, m.items, text);
    cc.load("id");
    citations[id] = m.items;
    made.push(cc);
  }
  await context.sync();
  const next = { ...store, citations };
  if (made.length) await saveStore(context, next);
  const res = await refresh(context, session, { fresh: made.map((cc) => cc.id), store: next });
  return { ...res, converted: made.length, unknownMarkers: unknown, lostMarkers: lost };
}

/** Adds sources to the document. `merge(sources)` returns {library, added, updated}. */
export async function addSources(context, session, merge) {
  const store = await openStore(context, session);
  const r = merge(store.sources);
  const next = { ...store, sources: r.library };
  await saveStore(context, next);
  return { ...r, store: next };
}

/** Sets the language of the document's citations and bibliographies. */
export async function setLocale(context, session, locale) {
  const store = await openStore(context, session);
  const next = { ...store, settings: { ...store.settings, locale: session.renderer.resolve(locale) } };
  await saveStore(context, next);
  return refresh(context, session, { store: next });
}

/** Switches the document's citation style; unknown ids fall back to NLM. */
export async function setStyle(context, session, id) {
  const store = await openStore(context, session);
  const next = { ...store, settings: { ...store.settings, style: resolveStyle({ style: id }) } };
  await saveStore(context, next);
  return refresh(context, session, { store: next });
}

/**
 * A cheap fingerprint of the content controls' order, to notice deletions and
 * pastes. It takes every tag as it is, so it needs no knowledge of formats.
 */
export async function signature(context, session = {}) {
  return storySignature(context, session);
}
