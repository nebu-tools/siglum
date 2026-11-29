// Reads Siglum's content controls from every story of the document through
// Office.js: the body, footnotes, endnotes, headers and footers, and text
// boxes, in reading order. Everything else in word.js works on what this
// returns, whatever story a control is in.
//
// A comment's controls are not managed: Office.js lists none of them. On a
// host without WordApi 1.5, notes, headers and text boxes are not managed
// either; their citations are reported and none of them is changed.
/* global Word */

import { CITE_PREFIX, BIB_TAG } from "./model.js";
import { documentControls, OoxmlError } from "./ooxml.js";
import { followOrder, STORIES } from "./order.js";

export const isCite = (cc) => cc.tag?.startsWith(CITE_PREFIX);
export const isOurs = (cc) => isCite(cc) || cc.tag === BIB_TAG;
const PROPS = "items/tag,items/title,items/id,items/text,items/placeholderText";
const TAGS = "items/tag,items/title,items/id";
const HEADERS = ["Primary", "FirstPage", "EvenPages"];

// Word gives a control's id as a signed 32-bit number, OOXML as text.
export const idKey = (id) => String(Number(id) | 0);

/** Whether this host reaches notes, headers and text boxes: WordApi 1.5. */
export function reachesStories(session) {
  return session.reach?.stories !== false;
}

/**
 * The controls of each story as Word lists them, ours only: {story: [item]},
 * an item {cc, story, id, tag, title, text?, placeholderText?, section?}.
 * Bibliographies count only in the body. `boxTags` are the tags of the text
 * boxes' controls: Office.js lists those only by tag. With `texts` the texts
 * are loaded too, and `tracked` says whether any story holds tracked changes.
 * `comments` names the document's comments, whose controls only the OOXML
 * shows. Three syncs, two without texts.
 */
export async function readLists(context, session, { texts = true, boxTags = [] } = {}) {
  const doc = context.document;
  const props = texts ? PROPS : TAGS;
  const reach = reachesStories(session);
  const body = doc.body.contentControls;
  body.load(props);
  // Word refuses the notes' body of a document without notes: count them first.
  const notes = reach ? { footnote: doc.body.footnotes, endnote: doc.body.endnotes } : {};
  for (const n of Object.values(notes)) n.load("items");
  const sections = doc.sections;
  const comments = reach ? doc.body.getComments() : null;
  if (reach) {
    sections.load("items");
    comments.load("items/id");
  }
  await context.sync();
  const bodies = { body: doc.body };
  const colls = { body };
  for (const [story, n] of Object.entries(notes)) {
    if (!n.items.length) continue;
    bodies[story] = story === "footnote" ? doc.getFootnoteBody() : doc.getEndnoteBody();
    colls[story] = bodies[story].contentControls;
    colls[story].load(props);
  }
  const headerBodies = [];
  const headerColls = [];
  if (reach) {
    sections.items.forEach((sec, i) => {
      for (const kind of HEADERS) {
        for (const b of [sec.getHeader(kind), sec.getFooter(kind)]) {
          const c = b.contentControls;
          c.load(props);
          headerBodies.push(b);
          headerColls.push({ c, section: i });
        }
      }
    });
  }
  const boxColls = reach ? byTags(context, boxTags, props) : [];
  if (reach) await context.sync();

  const make = (cc, story, extra) => item(cc, story, extra, texts);
  const lists = { body: [], footnote: [], endnote: [] };
  const seen = new Set();
  for (const [story, c] of Object.entries(colls)) {
    lists[story] = c.items.filter((cc) => (story === "body" ? isOurs(cc) : isCite(cc))).map((cc) => make(cc, story));
    for (const x of lists[story]) seen.add(x.id);
  }
  lists.header = [];
  for (const { c, section } of headerColls) {
    for (const cc of c.items) {
      // A linked header is the same story as the one it follows.
      if (!isCite(cc) || seen.has(idKey(cc.id))) continue;
      seen.add(idKey(cc.id));
      lists.header.push(make(cc, "header", { section }));
    }
  }
  lists.box = boxItems(boxColls, seen, texts);

  let tracked = false;
  if (texts) {
    tracked = true;
    try {
      const changes = [...Object.values(bodies), ...headerBodies, ...lists.box.map((x) => x.cc)].map((b) => {
        const t = b.getTrackedChanges();
        t.load("items");
        return t;
      });
      await context.sync();
      tracked = changes.some((t) => t.items.length > 0);
    } catch {
      // Word cannot list a document's tracked changes when one of them is a move.
    }
  }
  return { lists, tracked, reach, comments: comments ? comments.items.map((c) => c.id).join("|") : "" };
}

// Office.js lists a text box's controls only by tag, from all stories at once.
function byTags(context, tags, props) {
  return [...new Set(tags)].map((tag) => {
    const c = context.document.contentControls.getByTag(tag);
    c.load(props);
    return c;
  });
}
const item = (cc, story, extra = {}, texts = true) => ({
  cc, story, id: idKey(cc.id), tag: cc.tag, title: cc.title, ...(texts ? { text: cc.text, placeholderText: cc.placeholderText } : {}), ...extra,
});
// The text boxes' controls among those found by tag: the ones no other story lists.
function boxItems(colls, seen, texts = true) {
  const out = [];
  for (const c of colls) {
    for (const cc of c.items) {
      if (seen.has(idKey(cc.id))) continue;
      seen.add(idKey(cc.id));
      out.push(item(cc, "box", {}, texts));
    }
  }
  return out;
}

/** The order of the tags in the body and the notes, to notice deletions and pastes. */
export const signatureOf = (lists) => ["body", "footnote", "endnote"].map((s) => (lists[s] ?? []).map((x) => x.tag).join("|")).join("||");

/** The signature of the document as it is now: one sync, two when it has notes. */
export async function signature(context, session) {
  const doc = context.document;
  const body = doc.body.contentControls;
  body.load("items/tag");
  const reach = reachesStories(session);
  const notes = reach ? [doc.body.footnotes, doc.body.endnotes] : [];
  for (const n of notes) n.load("items");
  await context.sync();
  const colls = notes.map((n, i) => {
    if (!n.items.length) return null;
    const c = (i ? doc.getEndnoteBody() : doc.getFootnoteBody()).contentControls;
    c.load("items/tag");
    return c;
  });
  if (colls.some(Boolean)) await context.sync();
  return signatureOf({
    body: body.items.filter(isOurs),
    footnote: colls[0]?.items.filter(isCite) ?? [],
    endnote: colls[1]?.items.filter(isCite) ?? [],
  });
}

// An emptied control shows its placeholder: like the reviewed texts, that reads as no text.
const shown = (x) => (x.placeholderText && x.text === x.placeholderText ? "" : x.text);

/**
 * Citations and bibliographies in reading order, with their texts `current`
 * and `original`: with tracked changes accepted and rejected.
 *
 * The order comes from the last OOXML read, followed through the stories'
 * lists (order.js), or from a new read of the body's OOXML, which holds the
 * notes, headers, footers and comments beside the main part. The texts come
 * from Word's `text`, unless a story holds tracked changes: `text` follows
 * how Word shows them, so then they come from the OOXML too. `force` reads
 * the OOXML in any case; `lists` reuses lists read before.
 *
 * Returns {items, controls, tracked, ooxml, signature, unmanaged, lists}:
 * `items[i]` is the Word control for `controls[i]` (plan's input), and
 * `unmanaged` the citations Siglum leaves alone: [{place, id, text}].
 *
 * Throws an OoxmlError, before anything is written, when the OOXML is not
 * well-formed or its controls are not the ones Word lists: then the texts
 * cannot be trusted, and a citation read as empty would be removed.
 */
export async function readControls(context, session, { force = false, lists: given } = {}) {
  const known = session.order ?? null;
  const boxTags = (known ?? []).filter((x) => x.story === "box").map((x) => x.tag);
  const read = given ?? await readLists(context, session, { boxTags });
  const { lists, tracked, reach } = read;
  const unmanaged = reach ? [] : await outside(context, lists);
  let order = null;
  // A comment added or removed since the last OOXML read may hold a citation.
  if (!force && !tracked && read.comments === (session.comments ?? "")) {
    order = followOrder(known, Object.fromEntries(STORIES.map((s) => [s, (lists[s] ?? []).map((x) => x.id)])));
    // A citation that reads empty may be a tracked deletion that Word does not list, as in a text box.
    if (order && STORIES.some((s) => s !== "body" && (lists[s] ?? []).some((x) => !shown(x)))) order = null;
  }
  let items;
  let texts;
  let ooxml = false;
  if (order) {
    const byId = new Map(STORIES.flatMap((s) => (lists[s] ?? []).map((x) => [`${s}:${x.id}`, x])));
    items = order.map((o) => byId.get(`${o.story}:${o.id}`));
    texts = items.map((x) => ({ current: shown(x), original: shown(x) }));
    unmanaged.push(...(session.unreached ?? []));
  } else {
    const full = await readOoxml(context, read);
    items = full.items;
    texts = full.texts;
    unmanaged.push(...full.unmanaged);
    session.comments = read.comments;
    // What only the OOXML shows: citations in comments and in text boxes Office.js does not list.
    session.unreached = full.unmanaged.filter((u) => u.place === "comment" || u.place === "box");
    ooxml = true;
  }
  session.order = items.map((x) => ({ story: x.story, id: x.id, tag: x.tag }));
  const controls = items.map((x, i) => (isCite(x)
    ? { kind: "cite", tag: x.tag, title: x.title, current: texts[i].current, original: texts[i].original, place: x.story }
    : { kind: "bib", current: texts[i].current }));
  return { items, controls, tracked, ooxml, signature: signatureOf(lists), unmanaged, lists: read };
}

/**
 * Reads the body's OOXML and puts Word's controls in its reading order, with
 * the OOXML's texts. Each story's controls are matched by tag, in order. A
 * story that Word lists but the OOXML leaves out, as a host might, is not
 * managed; its citations are reported.
 */
async function readOoxml(context, read) {
  const { lists } = read;
  const ooxml = context.document.body.getOoxml();
  await context.sync();
  const { controls: found, comments } = documentControls(ooxml.value);
  const ours = found.filter((c) => (c.place === "body" ? isOurs(c) : isCite(c)));
  // Text boxes are listed by tag: find the ones this read brings.
  const boxTags = [...new Set(ours.filter((c) => c.place === "box").map((c) => c.tag))];
  const listed = new Set((lists.box ?? []).map((x) => x.tag));
  if (read.reach && boxTags.some((t) => !listed.has(t))) {
    const colls = byTags(context, boxTags, PROPS);
    await context.sync();
    lists.box = boxItems(colls, new Set(STORIES.filter((s) => s !== "box").flatMap((s) => (lists[s] ?? []).map((x) => x.id))), true);
  }
  const unmanaged = comments.filter(isCite).map((c) => ({ place: "comment", id: c.tag.slice(CITE_PREFIX.length), text: c.current }));
  const queues = new Map();
  const skip = new Set();
  for (const story of STORIES) {
    const listedHere = lists[story] ?? [];
    const readHere = ours.filter((c) => c.place === story);
    if (story !== "body" && !readHere.length && listedHere.length) {
      // This host's OOXML does not hold this story: leave its citations alone.
      skip.add(story);
      unmanaged.push(...listedHere.map((x) => ({ place: story, id: x.tag.slice(CITE_PREFIX.length), text: shown(x) })));
      continue;
    }
    for (const x of listedHere) {
      const key = `${story}:${x.tag}`;
      if (!queues.has(key)) queues.set(key, []);
      queues.get(key).push(x);
    }
  }
  const items = [];
  const texts = [];
  let missing = 0;
  // Within a story, Word and the OOXML agree on the order; headers come by section and kind.
  const index = new Map(STORIES.map((s) => [s, new Map((lists[s] ?? []).map((x, i) => [x, i]))]));
  const last = new Map();
  for (const c of ours) {
    if (skip.has(c.place)) continue;
    if (!read.reach && c.place !== "body") continue;
    const x = queues.get(`${c.place}:${c.tag}`)?.shift();
    // Office.js does not reach every text box: one made through Word's object model it may not list.
    if (!x && c.place === "box") { unmanaged.push({ place: "box", id: c.tag.slice(CITE_PREFIX.length), text: c.current }); continue; }
    const at = x && index.get(c.place).get(x);
    if (!x || (c.place !== "header" && at < (last.get(c.place) ?? -1))) { missing++; continue; }
    last.set(c.place, at);
    items.push(x);
    texts.push({ current: c.current, original: c.original });
  }
  const left = [...queues.values()].reduce((n, q) => n + q.length, 0);
  if (missing || left) {
    const managed = STORIES.filter((s) => !skip.has(s) && (read.reach || s === "body"));
    throw new OoxmlError("error.ooxmlMismatch", {
      listed: managed.reduce((n, s) => n + (lists[s] ?? []).length, 0),
      read: ours.filter((c) => managed.includes(c.place)).length,
    });
  }
  return { items, texts, unmanaged };
}

/**
 * On a host without WordApi 1.5: the citations outside the body, which
 * document.contentControls lists but Siglum cannot place or write.
 */
async function outside(context, lists) {
  const all = context.document.contentControls;
  all.load("items/tag,items/id,items/text");
  await context.sync();
  const inBody = new Set(lists.body.map((x) => x.id));
  return all.items.filter((cc) => isCite(cc) && !inBody.has(idKey(cc.id))).map((cc) => ({ place: "elsewhere", id: cc.tag.slice(CITE_PREFIX.length), text: cc.text }));
}

/**
 * Queues the lookup of the controls `targets` ([{story, id, tag}]) for a
 * write in the next sync, in whatever story they are. Returns a function
 * that gives each target's control after that sync, or null when it is gone.
 */
export function findControls(context, targets) {
  const doc = context.document;
  const found = targets.map((t) => {
    if (t.story === "body" || t.story === "footnote" || t.story === "endnote") {
      const coll = t.story === "body" ? doc.body.contentControls : t.story === "footnote" ? doc.getFootnoteBody().contentControls : doc.getEndnoteBody().contentControls;
      const cc = coll.getByIdOrNullObject(Number(t.id));
      cc.load("id");
      return { one: cc };
    }
    const many = doc.contentControls.getByTag(t.tag);
    many.load("items/id");
    return { many, id: t.id };
  });
  return () => found.map((f) => (f.one ? (f.one.isNullObject ? null : f.one) : f.many.items.find((cc) => idKey(cc.id) === f.id) ?? null));
}
