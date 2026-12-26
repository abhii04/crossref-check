import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { DOMParser } from '@xmldom/xmldom';
import { calculate, MISSING } from '../src/calculate.js';
import { openDocument } from '../src/document.js';

const STORIES = { 'the text': 1, 'a footnote': 2, 'a text box': 5 };
const tidy = (text) => (text ?? '').replace(/\s+/g, ' ').trim();

// The .word.json files hold what Microsoft Word wrote when it updated the same document.
for (const name of ['report', 'chapters', 'clauses', 'oddities']) {
  test(`${name}: predicts what Word writes`, async () => {
    const file = await readFile(new URL(`fixtures/${name}.docx`, import.meta.url));
    const document = await openDocument(new Uint8Array(file).buffer, new DOMParser());
    const { newResult } = calculate(document);
    const stories = [document.main, ...document.others];
    for (const story of [...stories]) {
      stories.push(...story.tokens.filter((token) => token.type === 'box').map((token) => token.story));
    }
    const fields = stories.flatMap((story) => story.fields.toSorted((a, b) => a.begin - b.begin));
    const expected = JSON.parse(await readFile(new URL(`fixtures/${name}.word.json`, import.meta.url), 'utf8'));

    assert.equal(fields.length, expected.length);
    fields.forEach((field, at) => {
      const word = expected[at];
      assert.equal(tidy(field.code), tidy(word.code));
      assert.equal(STORIES[field.story.name], word.story);
      const result = newResult(field);
      if (result === null) {
        assert.match(word.code, /PAGEREF|\\p|\\r/, `no prediction for ${word.code}`);
        return;
      }
      const written = result === MISSING ? 'Error! Reference source not found.' : result;
      assert.equal(tidy(written), tidy(word.result), word.code);
    });
  });
}
