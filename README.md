# crossref-check

Checks a Word document before you send it, and shows which "see Figure 3" references are out of date, broken or typed by hand. It runs in your browser: https://abhii04.github.io/crossref-check/

It is for people finishing a thesis, a report or a contract in Word.

The usual advice is to press Ctrl+A, then F9, and search for "Error!". That does not update references in footnotes, it says nothing about numbers someone typed by hand, and it changes the text without showing you what changed. crossref-check works out what Word is going to write and shows it next to what the document says now.

![A sample report. One reference points at a deleted figure, and two will change from Figure 1 to Figure 2, one of them in a footnote.](screenshot.png)

## What it finds

- References whose caption, heading or bookmark was deleted. They look fine until Word writes "Error! Reference source not found."
- References and caption numbers that will change at the next update.
- "Figure 9" typed by hand when there is no Figure 9, or when that figure is about to get another number.
- Figures and tables that the text never mentions.

The file is read on your computer. It is not uploaded, and it is not changed: you make the corrections in Word.

## How it works

A .docx file stores both the instruction behind each reference and the text Word last wrote for it. The page counts through the captions, headings and numbered lists again, follows each reference to its bookmark, and compares the result with the stored text.

The tests hold that against Word itself. `test/make-fixtures.ps1` builds four documents in Word, saves them with out-of-date fields, then lets Word update them and records what it wrote. All 35 predictions for those documents match.

## Limits

- It cannot work out page numbers, "above" and "below", or some relative paragraph numbers. It checks that the target exists and tells you how many it did not predict.
- Tables of contents and lists of figures are skipped.
- Typed references are found by matching the text, so a mention of another book's "Figure 3" can be flagged.
- Outside those four documents it was tried on 28 public theses, reports and templates, 19 of them with captions or references, without Word to confirm the results.
- .docx only. Old .doc files and files with a password have to be saved again first.

## Working on it

The page is plain HTML and JavaScript with no build step. Serve the folder with any static web server. The tests need Node 22 or newer:

```
git clone https://github.com/abhii04/crossref-check
cd crossref-check
npm install
npm test
```

MIT licence.
