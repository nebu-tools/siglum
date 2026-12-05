// Reads what Siglum needs out of OOXML, as Word's getOoxml returns it: the
// texts of content controls, a paragraph's style, bookmark names, and a
// surgical rewrite of citation texts that leaves every other byte alone.
// Works without Word.
//
// The XML goes through a strict, namespace-aware parser. Elements are known
// by namespace and local name, so any prefix bound to Word's namespace reads
// the same as "w:". Input that is not well-formed, or that ends before its
// root element does, throws an OoxmlError, and nothing is read from it.
// The rewrite below scans text instead of parsing, so that untouched bytes
// stay untouched; anything it does not fully understand it skips.

import { SaxesParser } from "saxes";
import { UserError } from "./messages.js";

/** WordprocessingML's main namespace. */
export const W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
// The package wrapper that getOoxml returns, and markup compatibility.
const PKG = "http://schemas.microsoft.com/office/2006/xmlPackage";
const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const MAIN_PART = "/word/document.xml";

/**
 * Siglum could not read the document's OOXML, or what it read does not match
 * what Word lists. The operation stops before it writes anything. `cause`
 * holds the parser's message.
 */
export class OoxmlError extends UserError {
  constructor(key, params = {}, cause = undefined) {
    super(key, params);
    this.name = "OoxmlError";
    if (cause !== undefined) this.cause = cause;
  }
}

class ParseFailure extends Error {}

/**
 * Parses `xml` and calls `handler(name)` for each part of the package; it
 * returns {open(node, parent), close(node), text(s)} for a part to read, or
 * null. A bare WordprocessingML root counts as the main part. Parts that are
 * not read are parsed and checked, but their content is not looked at; their
 * binary data can be large. A node is saxes's {uri, local, attributes}.
 * Throws an OoxmlError when the input is not well-formed or has no main part.
 */
function read(xml, handler) {
  const parser = new SaxesParser({ xmlns: true, position: false });
  parser.on("error", (e) => { throw new ParseFailure(e.message); });
  let depth = 0;
  let from = -1; // the depth below which the current part's elements are; -1 when outside one
  let part = null; // the name of the pkg:part being parsed
  let reader = null; // its handler, or null
  let found = false;
  const stack = [];
  parser.on("opentag", (node) => {
    depth++;
    if (from >= 0) {
      if (reader) reader.open(node, stack[stack.length - 1]);
      stack.push(node);
    } else if (depth === 1) {
      if (node.uri === W) {
        from = 0; found = true; reader = handler(MAIN_PART);
        if (reader) reader.open(node, undefined);
        stack.push(node);
      } else if (node.uri !== PKG || node.local !== "package") throw new ParseFailure(`unexpected root element ${node.name}`);
    } else if (depth === 2 && node.uri === PKG && node.local === "part") {
      part = attr(node, PKG, "name");
    } else if (depth === 3 && part && node.uri === PKG && node.local === "xmlData") {
      if (part === MAIN_PART) {
        if (found) throw new ParseFailure(`two parts named ${MAIN_PART}`);
        found = true;
      }
      from = depth;
      reader = handler(part);
    }
  });
  parser.on("closetag", (node) => {
    if (from >= 0 && depth > from) { stack.pop(); if (reader) reader.close(node); }
    else if (depth === from) { from = -1; reader = null; }
    else if (depth === 2) part = null;
    depth--;
  });
  const onText = (s) => { if (reader && from >= 0 && depth > from) reader.text(s); };
  parser.on("text", onText);
  parser.on("cdata", onText);
  try {
    parser.write(xml).close();
  } catch (e) {
    if (e instanceof ParseFailure) throw new OoxmlError("error.ooxml", {}, e.message);
    throw e;
  }
  if (!found) throw new OoxmlError("error.ooxml", {}, `no part named ${MAIN_PART}`);
}

/** The value of the attribute `local` in namespace `uri`. */
function attr(node, uri, local) {
  for (const a of Object.values(node.attributes)) if (a.uri === uri && a.local === local) return a.value;
  return undefined;
}

// An on/off property such as <w:showingPlcHdr/> is on unless its w:val says off.
const on = (node) => !["0", "false", "off"].includes(attr(node, W, "val") ?? "1");

// Revision marks: their content is only in the text with changes accepted
// ("current"), or only in the text with changes rejected ("original").
const ONLY_CURRENT = new Set(["ins", "moveTo"]);
const ONLY_ORIGINAL = new Set(["del", "moveFrom"]);
// What an open element undoes when it closes.
const NONE = 0, SDT = 1, SDT_PR = 2, CURRENT = 3, ORIGINAL = 4, PROPS = 5, P = 6, R = 7, TEXT = 8, SKIP = 9, BOX = 10, NOTE = 11, SECT = 12, ALT = 13;
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
const PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships";
const NOTES = { "/word/footnotes.xml": "footnote", "/word/endnotes.xml": "endnote" };
const HEADER_PART = /^\/word\/(?:header|footer)\d*\.xml$/;
const COMMENTS_PART = "/word/comments.xml";
const RELS_PART = "/word/_rels/document.xml.rels";

/**
 * Reads the content controls of one part, in its order. `place` is where a
 * control is: "body", "header", "footnote", "endnote" or "comment"; a control
 * in a text box of the body is in "box". `emit` gets each control
 * {tag, id, title, current, original, place} when it opens, a note reference
 * {ref: {kind, id}}, and the end of a section {sect: [r:id of its headers
 * and footers]}; a control in a note also carries `note`, the note's id.
 */
function controlReader(place, emit) {
  const controls = []; // the controls around the reading position
  const undo = []; // per open element, what its closing undoes
  const paragraphs = []; // per open paragraph, on which side its mark counts: {current, original}
  const alts = []; // per open mc:AlternateContent, whether one branch has been taken
  let current = 0; // nesting of revision marks that only the current text has
  let original = 0;
  let props = 0; // nesting of property elements, whose revision marks are about formatting
  let run = 0; // inside a run, where a tab or a break is text
  let text = 0; // inside w:t or w:delText
  let skip = 0; // nesting inside a fallback, which repeats its first choice and is not read
  let box = 0; // nesting of text boxes
  let note = null; // the id of the note being read
  let sdtPr = null; // the control whose properties are being read
  let sect = null; // the r:ids of the section whose properties are being read
  let sectHost = null; // the paragraph whose properties hold them: the section ends with it
  const add = (s, toCurrent = !original, toOriginal = !current) => {
    for (const c of controls) {
      if (toCurrent) c.current += s;
      if (toOriginal) c.original += s;
    }
  };
  const kind = (node, parent) => {
    if (node.uri === MC) {
      if (node.local === "AlternateContent") return ALT;
      if (node.local === "Choice" || node.local === "Fallback") {
        if (alts.length && parent?.uri === MC && parent.local === "AlternateContent") {
          if (alts[alts.length - 1]) return SKIP;
          alts[alts.length - 1] = true;
          return NONE;
        }
        return node.local === "Fallback" ? SKIP : NONE;
      }
      return NONE;
    }
    if (node.uri !== W) return NONE;
    const name = node.local;
    if (name === "txbxContent") return BOX;
    if (name === "sdt") return SDT;
    if (name === "sdtPr") return SDT_PR;
    if ((name === "footnote" || name === "endnote") && place === name) return NOTE;
    if (place === "body" && (name === "footnoteReference" || name === "endnoteReference")) {
      emit({ ref: { kind: name.slice(0, -9), id: attr(node, W, "id"), deleted: original > 0, inserted: current > 0 } });
      return NONE;
    }
    if (place === "body" && name === "sectPr" && !box && parent?.local !== "sectPrChange") return SECT;
    if (sect && parent?.local === "sectPr" && (name === "headerReference" || name === "footerReference")) {
      sect.push(attr(node, REL, "id"));
      return NONE;
    }
    if (sdtPr && parent?.local === "sdtPr" && parent.uri === W) {
      if (name === "tag") sdtPr.tag = attr(node, W, "val") ?? "";
      else if (name === "alias") sdtPr.title = attr(node, W, "val") ?? "";
      else if (name === "id") sdtPr.id = attr(node, W, "val") ?? null;
      else if (name === "showingPlcHdr") sdtPr.placeholder = on(node);
    }
    if (ONLY_CURRENT.has(name) || ONLY_ORIGINAL.has(name)) {
      // In a paragraph's run properties it marks the paragraph mark itself.
      if (parent?.local === "rPr" && parent.uri === W && paragraphs.length && props === 2) {
        const mark = paragraphs[paragraphs.length - 1];
        if (ONLY_CURRENT.has(name)) mark.original = false;
        else mark.current = false;
        return NONE;
      }
      if (props) return NONE;
      return ONLY_CURRENT.has(name) ? CURRENT : ORIGINAL;
    }
    if (name.endsWith("Pr")) return PROPS;
    if (name === "p") return P;
    if (name === "r") return R;
    if (name === "t" || name === "delText") return TEXT;
    if (run && !text && !props) {
      if (name === "tab") add("\t");
      else if (name === "br" || name === "cr") add("\v");
    }
    return NONE;
  };
  return {
    open(node, parent) {
      if (skip) { skip++; undo.push(NONE); return; }
      const k = kind(node, parent);
      undo.push(k);
      if (k === SKIP) skip = 1;
      else if (k === SDT) {
        const entry = { tag: null, id: null, title: "", current: "", original: "", place: box && place === "body" ? "box" : place, placeholder: false };
        if (note != null) entry.note = note;
        emit(entry);
        controls.push(entry);
      } else if (k === SDT_PR) { sdtPr = controls[controls.length - 1]; props++; }
      else if (k === CURRENT) current++;
      else if (k === ORIGINAL) original++;
      else if (k === PROPS) props++;
      else if (k === P) paragraphs.push({ current: true, original: true });
      else if (k === R) run++;
      else if (k === TEXT) text++;
      else if (k === BOX) box++;
      else if (k === NOTE) note = attr(node, W, "id");
      else if (k === SECT) { sect = []; sectHost = parent?.local === "pPr" ? paragraphs[paragraphs.length - 1] ?? null : null; props++; }
      else if (k === ALT) alts.push(false);
    },
    close() {
      const k = undo.pop();
      if (skip) { skip--; return; }
      if (k === SDT) {
        const entry = controls.pop();
        if (entry.placeholder) { entry.current = ""; entry.original = ""; }
        delete entry.placeholder;
      } else if (k === SDT_PR) { sdtPr = null; props--; }
      else if (k === CURRENT) current--;
      else if (k === ORIGINAL) original--;
      else if (k === PROPS) props--;
      else if (k === P) {
        const mark = paragraphs.pop();
        add("\r", mark.current && !original, mark.original && !current);
        if (mark.sect) emit({ sect: mark.sect });
      } else if (k === R) run--;
      else if (k === TEXT) text--;
      else if (k === BOX) box--;
      else if (k === NOTE) note = null;
      else if (k === SECT) {
        if (sectHost) sectHost.sect = sect;
        else emit({ sect });
        sect = null;
        sectHost = null;
        props--;
      } else if (k === ALT) alts.pop();
    },
    text(s) {
      if (text && !skip) add(s);
    },
  };
}

/**
 * The content controls of the whole document in `ooxml`, as body.getOoxml
 * returns it with the notes, headers, footers and comments beside the main
 * part. Returns {controls, comments}:
 *
 * - `controls` in reading order, each {tag, id, current, original, place}:
 *   the body's controls; at a note's reference mark the controls of that
 *   note (place "footnote" or "endnote"); in a text box of the body the box's
 *   controls at the box's anchor ("box"); and at the start of each section
 *   the controls of the headers and footers it defines first ("header").
 * - `comments`: the controls in comments, which are not managed.
 *
 * `current` and `original` are a control's text with tracked changes
 * accepted and with them rejected, "" for both while it shows its
 * placeholder. Paragraphs end in "\r", a tab is "\t" and a line break "\v",
 * as in Word's `text`; a paragraph mark that is a tracked insertion or
 * deletion counts only on its side. The fallback of markup-compatibility
 * content repeats its first choice and is left out. `id` is the control's
 * w:id, as a string. Unlike a control's `text`, this does not depend on how
 * Word shows tracked changes, and unlike getReviewedText it tells a move
 * from a deletion. Throws an OoxmlError when `ooxml` is not well-formed.
 */
export function documentControls(ooxml) {
  const main = [];
  const notes = { footnote: new Map(), endnote: new Map() };
  const parts = new Map();
  const rels = new Map();
  read(ooxml, (name) => {
    if (name === MAIN_PART) return controlReader("body", (x) => main.push(x));
    const kind = NOTES[name];
    if (kind) {
      return controlReader(kind, (x) => {
        if (x.tag === undefined) return;
        if (!notes[kind].has(x.note)) notes[kind].set(x.note, []);
        notes[kind].get(x.note).push(x);
      });
    }
    if (HEADER_PART.test(name) || name === COMMENTS_PART) {
      const list = [];
      parts.set(name, list);
      return controlReader(name === COMMENTS_PART ? "comment" : "header", (x) => { if (x.tag !== undefined) list.push(x); });
    }
    if (name === RELS_PART) {
      return {
        open(node) { if (node.local === "Relationship") rels.set(attr(node, "", "Id"), attr(node, "", "Target")); },
        close() {}, text() {},
      };
    }
    return null;
  });
  // Split the body at the ends of its sections, so that each section's
  // headers and footers come first.
  const sections = [{ items: [], refs: [] }];
  for (const x of main) {
    if (x.sect) { sections[sections.length - 1].refs = x.sect; sections.push({ items: [], refs: [] }); } else sections[sections.length - 1].items.push(x);
  }
  if (!sections[sections.length - 1].items.length && sections.length > 1) sections.pop();
  const placed = new Set();
  const controls = [];
  for (const sec of sections) {
    for (const rid of sec.refs) {
      const target = rels.get(rid);
      if (!target) continue;
      const name = "/word/" + target.replace(/^\/?word\//, "").replace(/^\//, "");
      if (placed.has(name)) continue;
      placed.add(name);
      controls.push(...(parts.get(name) ?? []));
    }
    for (const x of sec.items) {
      if (x.ref) {
        for (const c of notes[x.ref.kind].get(x.ref.id) ?? []) {
          controls.push({ ...c, current: x.ref.deleted ? "" : c.current, original: x.ref.inserted ? "" : c.original });
        }
      } else controls.push(x);
    }
  }
  for (const c of controls) delete c.note;
  return { controls, comments: parts.get(COMMENTS_PART) ?? [] };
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
  const sections = [];
  const rels = new Map();
  const hasControl = new Set();
  read(ooxml, (name) => {
    if (name === MAIN_PART) {
      let box = 0;
      let sect = null;
      let sectDepth = 0;
      return {
        open(node, parent) {
          if (sect) sectDepth++;
          if (node.uri !== W) return;
          if (node.local === "txbxContent") box++;
          else if (!sect && node.local === "sectPr" && !box && parent?.local !== "sectPrChange") {
            sect = new Map();
            sectDepth = 1;
            sections.push(sect);
          } else if (sect && sectDepth === 2 && (node.local === "headerReference" || node.local === "footerReference")) {
            const type = attr(node, W, "type");
            const rid = attr(node, REL, "id");
            if (type && rid) sect.set(`${node.local.slice(0, -9)}:${type}`, rid);
          }
        },
        close(node) {
          if (sect) {
            sectDepth--;
            if (!sectDepth) sect = null;
          }
          if (node.uri === W && node.local === "txbxContent") box--;
        },
        text() {},
      };
    }
    if (name === RELS_PART) {
      return {
        open(node) {
          if (node.local === "Relationship" && (!node.uri || node.uri === PKG_REL)) {
            rels.set(attr(node, "", "Id"), attr(node, "", "Target"));
          }
        },
        close() {},
        text() {},
      };
    }
    return {
      open(node) { if (node.uri === W && node.local === "sdt") hasControl.add(name); },
      close() {},
      text() {},
    };
  });
  const holdsControl = (rid) => {
    const target = rels.get(rid);
    if (!target) return false;
    return hasControl.has("/word/" + target.replace(/^\/?word\//, "").replace(/^\//, ""));
  };
  const inherited = new Map(); // kind → r:id of the last section that named it
  for (let i = 0; i < sections.length; i++) {
    const own = sections[i];
    if (i > 0) for (const [kind, rid] of inherited) if (!own.has(kind) && holdsControl(rid)) return true;
    for (const [kind, rid] of own) inherited.set(kind, rid);
  }
  return false;
}

/**
 * The style id of the first paragraph in `ooxml`, from its w:pStyle, or null.
 * Throws an OoxmlError when `ooxml` is not well-formed.
 */
export function paragraphStyle(ooxml) {
  let style = null;
  let seen = false; // the first paragraph has begun
  let depth = 0; // nesting inside the first paragraph: 1 for the paragraph itself
  let pPr = false; // its own properties are open
  read(ooxml, (name) => (name !== MAIN_PART ? null : {
    open(node) {
      if (depth) depth++;
      else if (!seen && node.uri === W && node.local === "p") { seen = true; depth = 1; return; }
      const isW = node.uri === W;
      if (depth === 2) pPr = isW && node.local === "pPr";
      else if (depth === 3 && pPr && isW && node.local === "pStyle") style = attr(node, W, "val") ?? null;
    },
    close() {
      if (depth) depth--;
      if (depth < 2) pPr = false;
    },
    text() {},
  }));
  return style;
}

/** The names of the bookmarkStart elements in `ooxml`, whatever prefix they use. */
export function bookmarkNames(ooxml) {
  const names = [];
  const re = /<[\w.-]+:bookmarkStart\b[^>]*>/g;
  let m;
  while ((m = re.exec(ooxml))) {
    const name = /(?:^|\s)[\w.-]+:name="([^"]*)"/.exec(m[0]);
    if (name) names.push(name[1]);
  }
  return names;
}

const escapeRegExp = (s) => s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");

/**
 * Runs of citation text as OOXML, with `w` as the prefix bound to Word's
 * namespace, as in runXml below. Word writes runs this shape itself.
 */
export const escapeXml = (s) => s.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;");
export const runsText = (runs) => runs.map((r) => r.text).join("");
export const runXml = (run, w = "w") => {
  const pr = [run.bold && `<${w}:b/>`, run.italic && `<${w}:i/>`, run.smallCaps && `<${w}:smallCaps/>`, run.superscript && `<${w}:vertAlign ${w}:val="superscript"/>`, run.subscript && `<${w}:vertAlign ${w}:val="subscript"/>`].filter(Boolean).join("");
  return run.text.split("\t").map((t, i) => (i ? `<${w}:r>${pr && `<${w}:rPr>${pr}</${w}:rPr>`}<${w}:tab/></${w}:r>` : "") + (t ? `<${w}:r>${pr && `<${w}:rPr>${pr}</${w}:rPr>`}<${w}:t xml:space="preserve">${escapeXml(t)}</${w}:t></${w}:r>` : "")).join("");
};

// Element locals that a rewritten citation's content must not hold. Anything
// carrying text, revisions, fields, drawings, hyperlinks, bookmarks, nested
// controls or paragraphs keeps the control on the per-control path.
const REWRITE_DENY = ["ins", "del", "delText", "moveFrom", "moveFromRangeStart", "moveFromRangeEnd", "moveTo", "moveToRangeStart", "moveToRangeEnd", "cellIns", "cellDel", "cellMerge", "fldChar", "instrText", "drawing", "pict", "txbxContent", "AlternateContent", "tab", "br", "cr", "sym", "noBreakHyphen", "hyperlink", "sdt", "sdtPr", "sdtContent", "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "proofErr", "permStart", "permEnd", "p", "pPr", "sectPr", "tbl"];

/**
 * Rewrites the texts of citation controls directly in body OOXML, as the
 * whole-body fast path does before one insertOoxml. `jobs` maps a control's
 * tag to the runs its text becomes. Returns the rewritten package with, per
 * tag, whether it was rewritten or why it was skipped.
 *
 * A control is rewritten only when its tag occurs exactly once, its content
 * is one run with one text element and nothing from REWRITE_DENY, and it
 * does not show its placeholder: everything else stays for the per-control
 * path. Untouched bytes stay byte-identical, so images, comments, fields
 * and other controls come through unchanged. With `parts`, only controls in
 * the package parts of those names count and change. Never throws on odd
 * input: what it does not understand it skips.
 */
export function rewriteCitationTexts(ooxml, jobs, { parts } = {}) {
  const found = new Map();
  const census = /<([\w.-]+):tag\s+\1:val="([^"]*)"\s*(?:\/>|>)/g;
  const spans = parts ? [...ooxml.matchAll(/<pkg:part\b[^>]*\bpkg:name="([^"]*)"/g)].map((x, i, all) => ({ name: x[1], start: x.index, end: all[i + 1]?.index ?? ooxml.length })) : null;
  const allowed = (at) => !spans || spans.some((sp) => parts.includes(sp.name) && sp.start <= at && at < sp.end);
  let m;
  while ((m = census.exec(ooxml))) {
    if (!allowed(m.index)) continue;
    const list = found.get(m[2]) ?? [];
    list.push({ prefix: m[1], start: m.index, end: m.index + m[0].length });
    found.set(m[2], list);
  }
  const applied = [];
  const skipped = [];
  const edits = [];
  for (const [tag, runs] of jobs) {
    const skip = (reason) => skipped.push({ tag, reason });
    const list = found.get(tag) ?? [];
    if (list.length !== 1) { skip(list.length ? "duplicate" : "missing"); continue; }
    const { prefix: P, start: tagStart, end: tagEnd } = list[0];
    const openSdt = `<${P}:sdt`;
    let sdtStart = -1;
    for (let from = tagStart; ;) {
      const i = ooxml.lastIndexOf(openSdt, from);
      if (i < 0) break;
      const c = ooxml[i + openSdt.length];
      if (c === " " || c === ">" || c === "/") { sdtStart = i; break; }
      from = i - 1;
    }
    if (sdtStart < 0) { skip("shape"); continue; }
    const prStart = ooxml.indexOf(`<${P}:sdtPr`, sdtStart);
    const prEnd = prStart < 0 ? -1 : ooxml.indexOf(`</${P}:sdtPr>`, prStart);
    if (prStart < 0 || prEnd < 0 || !(prStart < tagStart && tagEnd <= prEnd)) { skip("shape"); continue; }
    const plc = /<[\w.-]+:showingPlcHdr\b[^>]*>/.exec(ooxml.slice(prStart, prEnd));
    if (plc && !/(?:^|\s)[\w.-]+:val="(?:0|false|off)"/.test(plc[0])) { skip("placeholder"); continue; }
    const cOpen = ooxml.indexOf(`<${P}:sdtContent`, prEnd);
    const cBodyStart = cOpen < 0 ? -1 : ooxml.indexOf(">", cOpen) + 1;
    const cEnd = cBodyStart <= 0 ? -1 : ooxml.indexOf(`</${P}:sdtContent>`, cBodyStart);
    if (cOpen < 0 || cBodyStart <= 0 || cEnd < 0) { skip("shape"); continue; }
    const region = ooxml.slice(cBodyStart, cEnd);
    const sdtRe = new RegExp(`<${escapeRegExp(P)}:sdt(?:[\\s>/])`);
    if (sdtRe.test(region)) { skip("nested"); continue; }
    if (REWRITE_DENY.some((n) => region.includes(`<${P}:${n}`))) { skip("complex"); continue; }
    const tRe = new RegExp(`<${escapeRegExp(P)}:t(?:[\\s>/])`, "g");
    if ([...region.matchAll(tRe)].length !== 1) { skip("complex"); continue; }
    const tAt = region.search(tRe);
    tRe.lastIndex = 0;
    let rStart = -1;
    for (let from = tAt; ;) {
      const i = region.lastIndexOf(`<${P}:r`, from);
      if (i < 0) break;
      const c = region[i + `<${P}:r`.length];
      if (c === " " || c === ">" || c === "/") { rStart = i; break; }
      from = i - 1;
    }
    const rEnd = rStart < 0 ? -1 : region.indexOf(`</${P}:r>`, tAt);
    if (rStart < 0 || rEnd < 0) { skip("complex"); continue; }
    edits.push({ start: cBodyStart + rStart, end: cBodyStart + rEnd + `</${P}:r>`.length, xml: runs.map((run) => runXml(run, P)).join("") });
    applied.push(tag);
  }
  // One pass over the package: a slice per edit would copy it once per citation.
  edits.sort((a, b) => a.start - b.start);
  const pieces = [];
  let at = 0;
  for (const e of edits) { pieces.push(ooxml.slice(at, e.start), e.xml); at = e.end; }
  pieces.push(ooxml.slice(at));
  return { xml: pieces.join(""), applied, skipped };
}
