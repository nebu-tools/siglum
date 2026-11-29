# What a person has to check

`npm run e2e` checks in real Word for Windows what the unit tests cannot: typed markers next to fields, tracked changes, comments, no-break spaces, tabs, carets, combining accents, table cells and other add-ins' content controls; long groups and keys longer than one search; "Use wildcards" left on in Word's Find dialog; copy, cut and move of citations between sections, a tracked move, renumbering with track changes on; citations in footnotes, endnotes, text boxes and headers; save, close and reopen. `node e2e/probe.mjs` shows what happens to citations in each of those places and to citations pasted into another document. See [README.md](README.md).

These points need a person, because Word automation cannot do them or cannot see the result.

## The clipboard and the mouse

The suite copies and moves citations with Word's object model (`Range.FormattedText`), which is what a paste does inside one document, and leaves the system clipboard alone, because other programs on the same computer use it. Check by hand, with track changes off and on:

- Select a citation, press Ctrl+C, and press Ctrl+V in the next section. Then the same with Ctrl+X.
- Drag a sentence with a citation into another section with the mouse.
- Copy a citation into another document that has the same sources, and into one that has only some of them.

After each, move the cursor: the numbers and bibliographies follow within a few seconds.

## Notes, headers and text boxes

The `notes` scenarios check these cases in Word for Windows, through Word's object model where Office.js cannot act:

| Case | Scenario |
| --- | --- |
| A citation inserted from the pane with the cursor in a footnote | `notes` |
| A footnote moved before an earlier citation (a copy of its reference mark, then the old one deleted) | `notes` |
| A footnote deleted without track changes, and with track changes on, then accepted | `notes` |
| An endnote, a text box and a header in each of two sections | `notes`, `notes-reopen` |
| A footnote citation as the only use of a source, after the other citations of the section go | `notes` |
| Two sections with their own bibliographies and notes in each | `notes` |
| A typed marker in a footnote | `notes` |
| A citation in a comment, listed as not managed | `notes` |
| A new first citation with track changes on: only it is tracked, in every story | `notes` |
| One write of the body that renumbers the text, notes and text boxes | `notes-fast` |

Check by hand, because the suite leaves the clipboard alone and cannot see the screen:

- Cut a footnote's reference mark with Ctrl+X and paste it before an earlier citation with Ctrl+V; drag one there with the mouse. Then move the cursor, or click Refresh: the numbers in the note and in the text follow. Siglum keeps the reading order between reads of the document's XML and relies on Word giving a pasted note's citation a new id; if the numbers do not follow, report it.
- Drag a text box with a citation to another page, and paste one from another document. The pasted one gets its number at the next read of the XML (see the README's limits).
- Set "Different first page" and "Link to previous" on a header with a citation, then cite at the start of a long document: the header stays as it was, and the pane renumbers citation by citation.
- Insert a citation in a footnote, a header and a text box in Word for Mac and in Word on the web, and click Refresh. If Word there leaves a place out, the pane lists its citations under "Left as they are".

## Office in another language

With Office's display language in English and then in German, the ribbon button, its tooltip and the add-in's description show the matching texts from `manifest.xml`, and the pane opens in that language. The rig cannot change Office's display language without changing it for everyone who uses the computer.

## Working in a large document

`node e2e/measure.mjs large` records how long Word's window does not answer ("UI stalls"). Whether Word feels usable while Siglum renumbers a large document, and whether the progress line in the pane is clear, needs someone typing in it.

## Other places Word runs

The rig drives Word for Windows only. Check the pane, citing, Refresh and a bibliography by hand in Word for Mac and in Word on the web, and with two people editing one document that is stored in OneDrive or SharePoint.
