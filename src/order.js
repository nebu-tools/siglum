// The reading order of the citations across the document's stories: the
// body, footnotes, endnotes, headers and footers, and text boxes. Works
// without Word.
//
// Word lists each story's content controls on its own, in that story's
// order, and cheaply. Where a note or a text box sits among the body's
// citations only the document's OOXML says, and reading it costs about a
// second in a large document. So the order of the last OOXML read is kept,
// and the next refresh follows it from the stories' lists as long as they
// leave no doubt.

/** The stories, as `place` names them in ooxml.js. A header stands for headers and footers. */
export const STORIES = ["body", "footnote", "endnote", "header", "box"];

/**
 * The reading order now, from the order of the last OOXML read and the
 * stories' lists. `known` is [{story, id}] in reading order; `lists` maps a
 * story to its controls' ids in Word's order. Returns [{story, id}], or null
 * when only the OOXML can tell:
 *
 * - a control is gone: it leaves the order, the others keep their places;
 * - a control is new in the body: it goes after the body control before it,
 *   unless a note or a text box lies between that one and the next body
 *   control, so that it may come before or after them. Headers do not count:
 *   their citations are numbered after their section's others anyway;
 * - a control is new anywhere else, or a story's controls changed their
 *   order: null.
 */
export function followOrder(known, lists) {
  if (!known) return null;
  const present = new Map(STORIES.map((s) => [s, new Set(lists[s] ?? [])]));
  const knownIn = new Map(STORIES.map((s) => [s, new Set()]));
  for (const x of known) knownIn.get(x.story)?.add(x.id);
  for (const story of STORIES) {
    const now = lists[story] ?? [];
    const was = knownIn.get(story);
    if (story !== "body" && now.some((id) => !was.has(id))) return null;
    // The controls that stay keep their order.
    const stay = now.filter((id) => was.has(id));
    const before = known.filter((x) => x.story === story && present.get(story).has(x.id)).map((x) => x.id);
    if (stay.length !== before.length || stay.some((id, i) => id !== before[i])) return null;
  }
  const order = known.filter((x) => present.get(x.story)?.has(x.id));
  const body = lists.body ?? [];
  let at = -1; // where the last body control so far is in `order`
  for (const id of body) {
    if (knownIn.get("body").has(id)) {
      at = order.findIndex((x, i) => i > at && x.story === "body" && x.id === id);
      continue;
    }
    // A new body control: between the body control before it and the next one.
    let next = at + 1;
    while (next < order.length && order[next].story !== "body") next++;
    const between = order.slice(at + 1, next);
    if (between.some((x) => x.story !== "header")) return null;
    order.splice(next, 0, { story: "body", id });
    at = next;
  }
  return order;
}
