// Following the reading order of the last OOXML read through the stories' lists.
import { test } from "node:test";
import assert from "node:assert/strict";
import { followOrder } from "../src/order.js";

const k = (...xs) => xs.map((x) => { const [story, id] = x.split(":"); return { story, id }; });
const show = (o) => o && o.map((x) => `${x.story}:${x.id}`);

test("nothing changed: the same order", () => {
  const known = k("header:h", "body:1", "footnote:f", "body:2", "box:x", "endnote:e");
  assert.deepEqual(show(followOrder(known, { body: ["1", "2"], footnote: ["f"], endnote: ["e"], header: ["h"], box: ["x"] })), show(known));
});

test("gone controls leave, the others keep their places", () => {
  const known = k("body:1", "footnote:f", "body:2", "body:3");
  assert.deepEqual(show(followOrder(known, { body: ["1", "3"], footnote: ["f"] })), ["body:1", "footnote:f", "body:3"]);
  assert.deepEqual(show(followOrder(known, { body: ["1", "2", "3"] })), ["body:1", "body:2", "body:3"]);
});

test("a new body control goes after the one before it; headers between do not matter", () => {
  const known = k("header:h", "body:1", "body:2");
  assert.deepEqual(show(followOrder(known, { body: ["n", "1", "2"], header: ["h"] })), ["header:h", "body:n", "body:1", "body:2"]);
  assert.deepEqual(show(followOrder(known, { body: ["1", "n", "2"], header: ["h"] })), ["header:h", "body:1", "body:n", "body:2"]);
  assert.deepEqual(show(followOrder(known, { body: ["1", "2", "n", "m"], header: ["h"] })), ["header:h", "body:1", "body:2", "body:n", "body:m"]);
});

test("a new body control next to a note or a text box: only the OOXML can tell", () => {
  assert.equal(followOrder(k("body:1", "footnote:f", "body:2"), { body: ["1", "n", "2"], footnote: ["f"] }), null);
  assert.equal(followOrder(k("box:x", "body:1"), { body: ["n", "1"], box: ["x"] }), null);
  assert.equal(followOrder(k("body:1", "endnote:e"), { body: ["1", "n"], endnote: ["e"] }), null);
});

test("a new control outside the body, a story in another order, or no known order: null", () => {
  assert.equal(followOrder(k("body:1", "footnote:f"), { body: ["1"], footnote: ["f", "g"] }), null);
  assert.equal(followOrder(k("footnote:f", "footnote:g"), { footnote: ["g", "f"] }), null);
  assert.equal(followOrder(k("body:1", "body:2"), { body: ["2", "1"] }), null);
  assert.equal(followOrder(null, { body: [] }), null);
});
