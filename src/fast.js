// The fast whole-body path of refresh (see word.js): many citations rewritten
// with one body OOXML write instead of one write per control, verified
// against the plan, with the per-control path as fallback. The body's
// package holds the footnotes, endnotes and text boxes too, so their
// citations go in the same write. Works without Word; the Office.js calls
// run against the given context.

import { bookmarkNames, rewriteCitationTexts, runsText, documentControls } from "./ooxml.js";
import { readLists, idKey } from "./stories.js";
import { STORIES } from "./order.js";

/** Citations rewritten by one whole-body OOXML write instead of one write per
 * control when at least this many need it. Rewriting the whole body changed
 * 4,000 citations in 5.5–6.9 s against 106–341 s one by one, with track
 * changes off: the fixed cost is about one OOXML read, the write and one
 * verification read. Below this count the per-control path is no slower.
 */
export const FAST_CITES_MIN = 500;

// Word's own bookmarks start with an underscore; a person's own bookmarks do
// not. A whole-body write has grown a person's bookmark by a character per
// write, so the fast path stays off while the document holds any of theirs.
// Images and other embedded objects pass through byte-identical, but this is
// untested with them, with threaded comments and with co-authoring.
const personBookmark = (name) => !name.startsWith("_");

/**
 * Whether the fast whole-body path may run: no tracked changes, enough
 * citations to write, and, unless `withOthers` says their writes already
 * went through the existing path, nothing but citations. Bibliographies keep
 * their own one-piece path, and leftovers their deletes.
 */
export function fastEligible({ tracked, bibs, removes, cites, withOthers = false }) {
  return !tracked && (withOthers || (!bibs && !removes)) && cites >= FAST_CITES_MIN;
}

/** The text of the package part `name`, or null. */
function partOf(ooxml, name) {
  const at = ooxml.indexOf(`pkg:name="${name}"`);
  if (at < 0) return null;
  const end = ooxml.indexOf("</pkg:part>", at);
  return ooxml.slice(at, end < 0 ? undefined : end);
}

/**
 * Whether a section takes a header or footer that holds a content control
 * from the section before it. Word then turns the linked header into a copy
 * of its own when the body is written whole, and repeats the text boxes'
 * controls; so the fast path stays off. A section links every kind its own
 * properties do not name. Word gives the first section empty headers and
 * footers of every kind, and linking those is harmless.
 */
export function linksHeaders(ooxml) {
  const main = partOf(ooxml, "/word/document.xml") ?? ooxml;
  const rels = new Map([...(partOf(ooxml, "/word/_rels/document.xml.rels") ?? "").matchAll(/<Relationship\b[^>]*>/g)]
    .map((m) => [/\bId="([^"]*)"/.exec(m[0])?.[1], /\bTarget="([^"]*)"/.exec(m[0])?.[1]]));
  const holdsControl = (rid) => {
    const target = rels.get(rid);
    return Boolean(target && /<[\w.-]+:sdt\b/.test(partOf(ooxml, "/word/" + target.replace(/^\/?(word\/)?/, "")) ?? ""));
  };
  const inherited = new Map(); // kind → r:id of the last section that named it
  let first = true;
  for (const m of main.matchAll(/<([\w.-]+):sectPr\b[^>]*>([\s\S]*?)<\/\1:sectPr>/g)) {
    const own = new Map([...m[2].matchAll(/<[\w.-]+:(header|footer)Reference\b([^>]*)>/g)].map((r) => [`${r[1]}:${/:type="(\w+)"/.exec(r[2])?.[1]}`, /:id="([^"]*)"/.exec(r[2])?.[1]]));
    if (!first) for (const [kind, rid] of inherited) if (!own.has(kind) && holdsControl(rid)) return true;
    for (const [kind, rid] of own) inherited.set(kind, rid);
    first = false;
  }
  return false;
}

// The stories whose citations one body write rewrites: the body's package
// holds the notes and the text boxes beside the main part. Headers are
// written per control.
const WHOLE = new Set(["body", "footnote", "endnote", "box"]);

/**
 * Rewrites the citations in `rest` ([{story, id, tag, runs}]) with one body
 * OOXML write, then checks every rewritten control's text against what the
 * plan wants. `items` and `controls` are the refresh's read and `planned`
 * all the plan's citations with their positions. Returns `{left, wrote}`:
 * the citations that still need the per-control path, and whether the body
 * write ran. `left` is all of `rest` when the fast path does not apply or its
 * write fails, and the mismatches and the headers' citations when it ran.
 * `why` says why the write did not run. Never throws: the per-control path
 * below writes what is left.
 */
export async function fastCites(context, session, items, controls, planned, rest) {
  const fallback = (why) => ({ left: rest, wrote: false, why });
  try {
    const doc = context.document;
    doc.load("changeTrackingMode");
    await context.sync();
    if (doc.changeTrackingMode !== "Off") return fallback("tracking");
    const oo = doc.body.getOoxml();
    await context.sync();
    if (bookmarkNames(oo.value).some(personBookmark)) return fallback("bookmark");
    if (linksHeaders(oo.value)) return fallback("linked header");
    const whole = rest.filter((c) => WHOLE.has(c.story));
    const rewrites = new Map(whole.map((c) => [c.tag, c.runs]));
    const { xml, applied, skipped } = rewriteCitationTexts(oo.value, rewrites, { parts: ["/word/document.xml", "/word/footnotes.xml", "/word/endnotes.xml"] });
    if (skipped.length || applied.length !== whole.length) return fallback(`skipped ${skipped.length}: ${[...new Set(skipped.map((x) => x.reason))].join(", ")}`);
    doc.body.insertOoxml(xml, "Replace");
    await context.sync();
    // Every citation the plan writes, including the fresh ones already
    // written above, reads back as planned; the rest stays as it was.
    const wantRuns = new Map(planned.map((c) => [c.index, runsText(c.runs)]));
    const want = new Map(items.map((x, i) => [`${x.story}:${x.id}`, wantRuns.has(i) ? wantRuns.get(i) : controls[i].current]));
    const { lists } = await readLists(context, session);
    const now = new Map(STORIES.flatMap((s) => (lists[s] ?? []).filter((x) => x.cc).map((x) => [`${s}:${x.id}`, x.text])));
    if (whole.some((c) => c.story === "box")) {
      // Office.js reaches a text box's control slowly: its text comes from the OOXML.
      const after = doc.body.getOoxml();
      await context.sync();
      for (const c of documentControls(after.value).controls) if (c.place === "box") now.set(`box:${idKey(c.id)}`, c.current);
    }
    const left = rest.filter((c) => !WHOLE.has(c.story) || now.get(`${c.story}:${c.id}`) !== want.get(`${c.story}:${c.id}`));
    return { left, wrote: true };
  } catch (e) {
    console.error(e);
    return fallback(String(e?.message ?? e));
  }
}
