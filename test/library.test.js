import { test } from "node:test";
import assert from "node:assert/strict";
import { findMarkers } from "../src/model.js";
import { parseLibrary, mergeItems, makeKey, fold, exportLibrary } from "../src/library.js";

test("BibTeX entries with LaTeX accents, markup, names, particles and macros", async () => {
  const items = await parseLibrary(`
    @string{jecol = "J Ecol"}
    @comment{ignored {nested}}
    % a line comment
    @article{mueller2020,
      author = {M{\\"u}ller, Anna and John B. Smith and van der Berg, Jan and Ludwig van Beethoven and {World Health Organization}},
      title = {Tree rings of {Pinus cembra} -- \\textit{in vitro} and Stra\\ss{}e},
      journal = jecol,
      year = 2020, month = may,
      volume = "108", number = {4}, pages = {301--310},
      doi = {https://doi.org/10.1000/jecol.1},
    }
    @techreport{survey2023, title={Glacier inventory}, institution={Alpine Survey Office}, number={AS-123}, year={2023}}
  `, "library.bib");
  assert.equal(items.length, 2);
  assert.equal(items[0].id, "mueller2020");
  assert.equal(items[0].type, "article-journal");
  assert.equal(items[0].title, "Tree rings of Pinus cembra – <i>in vitro</i> and Straße");
  assert.deepEqual(items[0].author, [
    { family: "Müller", given: "Anna" },
    { family: "Smith", given: "John B." },
    { family: "Berg", given: "Jan", "non-dropping-particle": "van der" },
    { family: "Beethoven", given: "Ludwig", "non-dropping-particle": "van" },
    { literal: "World Health Organization" },
  ]);
  assert.equal(items[0]["container-title"], "J Ecol");
  assert.equal(items[0].volume, "108");
  assert.equal(items[0].issue, "4");
  assert.equal(items[0].page, "301-310");
  assert.equal(items[0].DOI, "10.1000/jecol.1");
  assert.deepEqual(items[0].issued, { "date-parts": [[2020, 5]] });

  assert.equal(items[1].id, "survey2023");
  assert.equal(items[1].type, "report");
  assert.equal(items[1].number, "AS-123");
  assert.equal(items[1].publisher, "Alpine Survey Office");
});

test("RIS records, including EndNote exports and generated keys", async () => {
  const items = await parseLibrary([
    "TY  - JOUR", "AU  - Müller, Anna", "AU  - Smith, John B.", "TI  - Tree rings", "  of Pinus cembra",
    "T2  - J Ecol", "PY  - 2020/05/01", "VL  - 108", "IS  - 4", "SP  - 301", "EP  - 310",
    "DO  - 10.1000/jecol.1", "AN  - 31234567", "ER  - ", "", "TY  - ELEC", "AU  - Alpine Survey Office",
    "TI  - Snow depth data", "UR  - https://example.org/snow", "PY  - 2024", "Y2  - 2026/11/02", "ER  - ",
  ].join("\r\n"), "export.ris");
  assert.equal(items.length, 2);
  assert.equal(items[0].title, "Tree rings of Pinus cembra");
  assert.equal(items[0].page, "301-310");
  assert.equal(items[0].PMID, "31234567");
  assert.equal(items[0].DOI, "10.1000/jecol.1");
  assert.deepEqual(items[0].issued, { "date-parts": [[2020, 5, 1]] });
  assert.ok(items[0].id && !/^\d+$/.test(items[0].id), `expected generated citation key, got ${items[0].id}`);
  assert.equal(items[1].type, "webpage");
  assert.deepEqual(items[1].author, [{ literal: "Alpine Survey Office" }]);
  assert.deepEqual(items[1].accessed, { "date-parts": [[2026, 11, 2]] });
});

test("PubMed MEDLINE (.nbib) and Web of Science (.txt) import", async () => {
  const medline = await parseLibrary([
    "PMID- 31234567",
    "TI  - Tree rings of Pinus cembra in alpine valleys.",
    "AU  - Müller A",
    "AU  - Smith JB",
    "DP  - 2020 May",
    "JT  - Journal of ecology",
    "VI  - 108",
    "IP  - 4",
    "PG  - 301-310",
    "LID - 10.1000/jecol.1 [doi]",
    "",
  ].join("\n"), "pubmed.nbib");
  assert.equal(medline.length, 1);
  assert.equal(medline[0].PMID, "31234567");
  assert.equal(medline[0].DOI, "10.1000/jecol.1");
  assert.equal(medline[0]["container-title"], "Journal of ecology");
  assert.deepEqual(medline[0].issued, { "date-parts": [[2020, 5]] });
  assert.ok(medline[0].id && !/^\d+$/.test(medline[0].id));

  const wos = await parseLibrary([
    "FN Clarivate Analytics Web of Science",
    "VR 1.0",
    "PT J",
    "AU Müller, A",
    "TI Tree rings of Pinus cembra",
    "SO JOURNAL OF ECOLOGY",
    "VL 108",
    "IS 4",
    "BP 301",
    "EP 310",
    "DI 10.1000/jecol.1",
    "PY 2020",
    "ER",
    "EF",
  ].join("\n"), "savedrecs.txt");
  assert.equal(wos.length, 1);
  assert.equal(wos[0].title, "Tree rings of Pinus cembra");
  assert.equal(wos[0].DOI, "10.1000/jecol.1");
  assert.equal(wos[0].page, "301-310");
  assert.deepEqual(wos[0].issued, { "date-parts": [[2020]] });
});

test("parseLibrary picks the format from name or content and rejects malformed input", async () => {
  assert.equal((await parseLibrary('[{"id":"a","title":"T"}]', "x.json"))[0].id, "a");
  assert.equal((await parseLibrary('[{"id":"café","title":"T"},{"id":"𠀀𠀁𠀂","title":"W"}]', "u.json"))[0].id, "café");
  assert.equal((await parseLibrary('[{"id":"café","title":"T"},{"id":"𠀀𠀁𠀂","title":"W"}]', "u.json"))[1].id, "𠀀𠀁𠀂");
  assert.equal((await parseLibrary("TY  - JOUR\nTI  - T\nER  - \n", "export.txt"))[0].title, "T");
  assert.equal((await parseLibrary("@book{b, title={T}}", "lib.bib"))[0].type, "book");
  await assert.rejects(() => parseLibrary("{broken json", "x.json"), /JSON/i);
  await assert.rejects(() => parseLibrary("@article{a, title={unclosed", "lib.bib"), /brace/i);
  await assert.rejects(() => parseLibrary("not a reference file", "unknown.txt"), /format/i);
});

test("keys from first author and year, unique with letters", () => {
  const taken = new Set(["mueller2020"]);
  const it = { author: [{ family: "Müller" }], issued: { "date-parts": [[2020]] } };
  assert.equal(makeKey(it, taken), "mueller2020a");
  assert.equal(makeKey({ author: [{ literal: "The World Health Organization" }] }, new Set()), "world");
  assert.equal(makeKey({}, new Set()), "source");
  assert.equal(fold("Señor Øresund Straße"), "senor øresund strasse");
});

test("merging keeps keys of known works and updates them", () => {
  const lib = { m20: { id: "m20", title: "Tree rings of Pinus cembra", DOI: "10.1000/A", issued: { "date-parts": [[2020]] } } };
  const r = mergeItems(lib, [
    { title: "Tree rings of Pinus cembra (corrected)", DOI: "https://doi.org/10.1000/a" },
    { id: "m20", title: "Another work with the same key", DOI: "10.1000/B", author: [{ family: "Lee" }], issued: { "date-parts": [[2019]] } },
    { title: "No key at all", author: [{ family: "Smith" }], issued: { "date-parts": [[2021]] } },
    { id: "bad key!", title: "Weird key", author: [{ family: "Smith" }], issued: { "date-parts": [[2021]] } },
  ]);
  assert.equal(r.library.m20.title, "Tree rings of Pinus cembra (corrected)");
  assert.equal(r.library.lee2019.DOI, "10.1000/B");
  assert.equal(r.updated, 1);
  assert.equal(r.added, 3);
  assert.ok(r.library.smith2021);
  assert.ok(r.library.smith2021a);
  // A key that a typed marker cannot spell gets a new one.
  assert.deepEqual(Object.keys(mergeItems({}, [{ id: "lee2019.", title: "T", author: [{ family: "Lee" }], issued: { "date-parts": [[2019]] } }]).library), ["lee2019"]);
  // A key with letters beyond ASCII stays, in composed form, as a marker spells it.
  const accents = mergeItems({}, [{ id: "müller2020", title: "A" }, { id: "café2", title: "B" }]).library;
  assert.deepEqual(Object.keys(accents), ["müller2020", "café2"]);
  assert.deepEqual(Object.keys(accents).map((k) => findMarkers("@" + k)[0].items[0].id), Object.keys(accents));
  // Without ids to compare, an entry under a known key is a correction.
  const fix = mergeItems({ k: { id: "k", title: "Typo" } }, [{ id: "k", title: "Fixed" }]);
  assert.deepEqual(fix.library, { k: { id: "k", title: "Fixed" } });
  for (const [k, v] of Object.entries(r.library)) assert.equal(v.id, k);
});

test("exported sources round-trip through CSL-JSON, BibTeX and RIS", async () => {
  const sources = {
    a: { id: "a", type: "article-journal", title: "T & <U>", author: [{ family: "A", given: "An" }], issued: { "date-parts": [[2020]] } },
    b: { id: "b", type: "book", title: "B", publisher: "P" },
  };
  const jsonOut = await exportLibrary(sources);
  assert.equal(jsonOut.name, "siglum-sources.json");
  assert.deepEqual(Object.fromEntries((await parseLibrary(jsonOut.text, jsonOut.name)).map((x) => [x.id, x])), sources);

  const bibOut = await exportLibrary(sources, "bibtex");
  assert.equal(bibOut.name, "siglum-sources.bib");
  const fromBib = await parseLibrary(bibOut.text, bibOut.name);
  assert.equal(fromBib.length, 2);
  assert.equal(fromBib[0].id, "a");
  assert.equal(fromBib[1].id, "b");
  assert.equal(fromBib[1].publisher, "P");

  const risOut = await exportLibrary(sources, "ris");
  assert.equal(risOut.name, "siglum-sources.ris");
  const fromRis = await parseLibrary(risOut.text, risOut.name);
  assert.equal(fromRis.length, 2);
  assert.equal(fromRis[0].id, "a");
  assert.equal(fromRis[1].id, "b");
});

test("numeric CSL-JSON keys and Unicode BibTeX keys round-trip cleanly", async () => {
  const numericSources = {
    2020: { id: "2020", type: "book", title: "A book" },
  };
  const jsonOut = await exportLibrary(numericSources);
  const reimported = await parseLibrary(jsonOut.text, jsonOut.name);
  assert.equal(reimported.length, 1);
  assert.equal(reimported[0].id, "2020");

  const unicodeSources = {
    café: { id: "café", type: "book", title: "Coffee Notes" },
  };
  const bibOut = await exportLibrary(unicodeSources, "bibtex");
  assert.match(bibOut.text, /@book\{café,/);
  const fromBib = await parseLibrary(bibOut.text, bibOut.name);
  assert.equal(fromBib[0].id, "café");
});

test("browser Pinakes loader recovers after a transient fetch failure", async () => {
  const fs = await import("node:fs");
  const wasmBytes = fs.readFileSync(new URL("../node_modules/pinakes/pkg/pinakes_wasm_bg.wasm", import.meta.url));
  const origFetch = globalThis.fetch;
  const origLocation = globalThis.location;
  let calls = 0;
  globalThis.location = { href: "https://localhost:3000/taskpane.html" };
  globalThis.fetch = async () => {
    calls++;
    if (calls === 1) throw new TypeError("transient network error");
    return new Response(wasmBytes, { status: 200, headers: { "content-type": "application/wasm" } });
  };
  try {
    const { loadPinakes: loadBrowser, getPinakes } = await import("../src/pinakes-browser.js");
    await assert.rejects(() => loadBrowser(), /transient network error/);
    assert.equal(getPinakes(), null);
    const api = await loadBrowser();
    assert.equal(calls, 2);
    assert.equal(typeof api.read, "function");
    assert.equal(getPinakes(), api);
  } finally {
    globalThis.fetch = origFetch;
    if (origLocation === undefined) delete globalThis.location;
    else globalThis.location = origLocation;
  }
});
