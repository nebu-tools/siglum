import { test } from "node:test";
import assert from "node:assert/strict";
import { MESSAGES, LANGUAGES, pickLanguage, translator } from "../src/messages.js";

const params = (msg) => [...String(msg).matchAll(/\{(\w+)\}/g)].map((m) => m[1]).sort();

test("every language has every message", () => {
  const want = Object.keys(MESSAGES.en).sort();
  assert.deepEqual(Object.keys(MESSAGES).sort(), Object.keys(LANGUAGES).sort());
  for (const [lang, table] of Object.entries(MESSAGES)) {
    assert.deepEqual(Object.keys(table).sort(), want, lang);
    for (const [key, msg] of Object.entries(table)) {
      const forms = [msg].flat();
      assert.ok(forms.every((m) => typeof m === "string" && m.trim()), `${lang} ${key} is empty`);
      assert.equal(Array.isArray(msg), Array.isArray(MESSAGES.en[key]), `${lang} ${key}: plural form`);
      if (Array.isArray(msg)) assert.equal(msg.length, 2, `${lang} ${key}`);
      for (const m of forms) assert.deepEqual(params(m), params([MESSAGES.en[key]].flat()[0]), `${lang} ${key}: parameters`);
    }
  }
});

test("the language follows the tag, English when there is no translation", () => {
  assert.equal(pickLanguage("de-DE"), "de");
  assert.equal(pickLanguage("de_AT"), "de");
  assert.equal(pickLanguage("DE"), "de");
  assert.equal(pickLanguage("en-GB"), "en");
  assert.equal(pickLanguage("fr-FR"), "en");
  assert.equal(pickLanguage(undefined), "en");
  assert.equal(pickLanguage("toString"), "en");
});

test("messages take parameters and plurals", () => {
  const en = translator("en-US");
  const de = translator("de-DE");
  assert.equal(en("summary.sources", { n: 1 }), "1 source");
  assert.equal(en("summary.sources", { n: 4 }), "4 sources");
  assert.equal(en("summary.sources", { n: 0 }), "0 sources");
  assert.equal(de("summary.citations", { n: 1 }), "1 Zitat");
  assert.equal(de("summary.citations", { n: 2 }), "2 Zitate");
  assert.equal(en("lookup.added", { key: "lee2010" }), "Added: lee2010");
  assert.equal(translator("fr")("refresh"), "Refresh");
  assert.equal(en("no.such.key"), "no.such.key");
});
