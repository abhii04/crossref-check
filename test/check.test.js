import assert from 'node:assert/strict';
import { readFile } from 'node:fs/promises';
import { test } from 'node:test';
import { DOMParser } from '@xmldom/xmldom';
import { check } from '../src/check.js';
import { openDocument } from '../src/document.js';
import { findTyped } from '../src/mentions.js';
import { paragraphCounter, ownNumber, readLists, readStyles } from '../src/numbering.js';
import { readStory } from '../src/story.js';

const NAMESPACE = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const parse = (xml) =>
  new DOMParser().parseFromString(`<w:root ${NAMESPACE}>${xml}</w:root>`, 'application/xml').documentElement;
const paragraph = (content) => `<w:p>${content}</w:p>`;
const text = (content) => `<w:r><w:t xml:space="preserve">${content}</w:t></w:r>`;
const field = (code, shown) => `<w:fldSimple w:instr=" ${code} ">${text(shown)}</w:fldSimple>`;

const checkText = (...paragraphs) =>
  check({
    main: readStory(parse(paragraphs.map(paragraph).join('')), 'the text'),
    others: [],
    styles: readStyles(null),
    lists: readLists(null),
  });
const kinds = ({ findings }) => findings.map((finding) => finding.kind);

test('report: finds each problem once', async () => {
  const file = await readFile(new URL('fixtures/report.docx', import.meta.url));
  const { findings } = check(await openDocument(new Uint8Array(file).buffer, new DOMParser()));
  assert.deepEqual(
    findings.map(({ kind, now, next, place }) => [kind, now, next, place]),
    [
      ['stale', 'Figure 1', 'Figure 2', 'the text'],
      ['missing', 'Figure 2', undefined, 'the text'],
      ['stale', 'Figure 1', 'Figure 2', 'a footnote'],
      ['caption', 'Figure 1', 'Figure 2', 'the text'],
      ['typed-moves', 'Figure 1', 'Figure 2', 'the text'],
      ['typed-lost', 'Figure 9', undefined, 'the text'],
      ['unmentioned', 'Table 2', undefined, 'the text'],
    ],
  );
});

test('typed captions need no field, and a sentence is not a caption', () => {
  const result = checkText(
    text('Figure 1 shows the pump.'),
    text('Figure 1: The pump'),
    text('Figure 2 cutaway view'),
    text('See Figures 2 and 3.'),
  );
  assert.equal(result.counts.captions, 2);
  assert.deepEqual(kinds(result), ['typed-lost']);
  assert.equal(result.findings[0].what, 'Figure 3');
});

test('a typed list of figures is not read as references', () => {
  const result = checkText(text('Figure 1: Pump'), text('Figure 1 Pump ........ 4'), text('Figure 7 Valve\t9'), text('See Figure 1.'));
  assert.deepEqual(kinds(result), []);
});

test('long rows of dots and spaces are read quickly', { timeout: 5000 }, () => {
  const long = `Figure 1 ${'.'.repeat(30_000)}${' '.repeat(30_000)}${'a.'.repeat(30_000)}`;
  checkText(text('Figure 1: Pump'), text(long), text(long) + field('SEQ Figure', '2'));
});

test('tracked deletions are ignored and locked references are only counted', () => {
  const result = checkText(
    `<w:del>${field('REF _Ref9', 'Figure 9')}</w:del>`,
    `<w:fldSimple w:instr="REF _Ref8" w:fldLock="1">${text('Figure 8')}</w:fldSimple>`,
  );
  assert.deepEqual(result.findings, []);
  assert.deepEqual([result.counts.references, result.counts.locked], [1, 1]);
});

test('a reference to a name set by a SET field is not called missing', () => {
  const result = checkText(field('SET price 5', ''), field('REF price', '5'), field('REF gone', '5'));
  assert.deepEqual(kinds(result), ['missing']);
});

test('typed references: lists, ranges, plurals and other works', () => {
  const numbers = (sentence, captions = ['1']) =>
    findTyped(sentence, ['Figure'], captions).flatMap((typed) => typed.numbers);
  assert.deepEqual(numbers('see Figures 2, 3 and 5'), ['2', '3', '5']);
  assert.deepEqual(numbers('Figs. 2–4 show'), ['2', '3', '4']);
  assert.deepEqual(numbers('in Figure 2-4 we', ['2-1']), ['2-4']);
  assert.deepEqual(numbers('Figure 3.2. Then'), ['3.2']);
  assert.deepEqual(numbers('Figure 3 in Smith (2019)'), []);
  assert.deepEqual(numbers('configure 3 pumps'), []);
});

test('list levels restart only where the document says so', () => {
  const level = (at, content, extra = '') =>
    `<w:lvl w:ilvl="${at}"><w:start w:val="1"/><w:numFmt w:val="decimal"/>${extra}<w:lvlText w:val="${content}"/></w:lvl>`;
  const lists = readLists(
    parse(
      `<w:abstractNum w:abstractNumId="0">${level(0, '%1')}${level(1, '%1.%2')}` +
        `${level(2, 'Fig %1-%3', '<w:lvlRestart w:val="1"/>')}</w:abstractNum>` +
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>' +
        '<w:num w:numId="2"><w:abstractNumId w:val="0"/><w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>' +
        '<w:lvlOverride w:ilvl="1"><w:startOverride w:val="5"/></w:lvlOverride></w:num>',
    ),
  );
  const next = paragraphCounter(readStyles(null), lists);
  const number = (list, at) => ownNumber(next({ list, level: String(at) }));
  assert.deepEqual(
    [number('1', 0), number('1', 1), number('1', 2), number('1', 1), number('1', 2), number('1', 0), number('1', 2)],
    ['1', '1.1', 'Fig 1-1', '1.2', 'Fig 1-2', '2', 'Fig 2-1'],
  );
  assert.equal(number('2', 1), '2.5');
});
