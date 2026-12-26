import { calculate, isInsideCode, isInsideContents, MISSING, parseCode } from './calculate.js';
import { escapePattern, findTyped } from './mentions.js';
import { readText, shownResult } from './story.js';

const REFERENCES = new Set(['REF', 'PAGEREF', 'NOTEREF']);
// "Figure 3: Flow", "Figure 3 Flow" and "Figure 3 flow", but not "Figure 3 shows the flow."
const typedCaption = (labels) =>
  new RegExp(
    `^\\s*(${labels.map(escapePattern).join('|')})\\s*((?:[A-Z][.–-]?)?\\d+(?:[.–-]\\d+)*)(?![\\d]|[.–-]\\d)` +
      '(?:\\s*[.:–—-]\\s*(?=\\S)|\\s+(?=[\\p{Lu}\\p{Lo}])|\\s+(?=.{0,150}[^.:;,?!]$))',
    'su',
  );

// A line of a typed list of figures ends in dots or a tab, then the page number.
const isContentsLine = (text) => /\t|…|\.{3}/.test(text.trimEnd().replace(/\d{1,4}$/, '').slice(-5));

// Word puts invisible direction marks inside some numbers.
const tidy = (text) => text.replace(/[\u200e\u200f]/g, '').replace(/[\s\u00a0]+/g, ' ').trim();

/**
 * Checks the cross-references of an opened document. Findings have a `kind`:
 *   missing      the reference points at something that was deleted
 *   stale        the reference will change at the next update
 *   caption      the caption's own number will change
 *   typed-lost   typed by hand, and no caption has that number
 *   typed-moves  typed by hand, and the caption it names is about to get another number
 *   unmentioned  a caption that nothing in the text refers to
 */
export function check(document) {
  const { newResult, numberOf, findTarget } = calculate(document);
  const stories = [document.main, ...document.others].flatMap(collectStories);
  const fields = stories.flatMap((story) => story.fields).filter((field) => !isInsideContents(field));
  fields.sort((a, b) => stories.indexOf(a.story) - stories.indexOf(b.story) || a.begin - b.begin);

  const describe = (paragraph, begin, end) => {
    const { tokens } = paragraph.story;
    const heading = paragraph.heading;
    return {
      before: readText(tokens, paragraph.begin, begin, shownResult),
      after: readText(tokens, end, paragraph.end, shownResult),
      section: heading
        ? tidy(`${numberOf(heading) ?? ''} ${readText(heading.story.tokens, heading.begin, heading.end, shownResult)}`)
        : '',
      place: paragraph.story.name,
    };
  };

  const captions = findCaptions(stories, fields, newResult);
  const findings = [];
  const counts = { references: 0, captions: captions.length, unknown: 0, locked: 0, typed: 0 };

  for (const field of fields) {
    const { name } = parseCode(field.code);
    if (!REFERENCES.has(name) || !field.paragraph || field.end === undefined || isInsideCode(field)) continue;
    counts.references += 1;
    if (field.locked) {
      counts.locked += 1;
      continue;
    }
    const target = findTarget(field);
    for (const caption of captions) {
      if (target && covers(target, caption)) caption.mentioned = true;
    }
    const now = tidy(shownResult(field));
    const next = newResult(field);
    const where = () => describe(field.paragraph, field.begin, field.end + 1);
    if (next === MISSING) {
      findings.push({ kind: 'missing', now, visible: /^\S+!/.test(now), ...where() });
    } else if (next === null) {
      counts.unknown += 1;
    } else if (tidy(next) !== now) {
      findings.push({ kind: 'stale', now, next: tidy(next), ...where() });
    }
  }

  for (const caption of captions) {
    if (caption.number === caption.nextNumber) continue;
    findings.push({
      kind: 'caption',
      now: `${caption.label} ${caption.number}`,
      next: `${caption.label} ${caption.nextNumber}`,
      title: caption.title,
      ...describe(caption.paragraph, caption.begin, caption.end),
    });
  }

  const labels = [...new Set(captions.map((caption) => caption.label))];
  const numbers = captions.map((caption) => caption.number);
  for (const story of stories) {
    for (const paragraph of story.paragraphs) {
      if (paragraph.insideField) continue;
      const text = typedText(paragraph, captions);
      if (isContentsLine(text)) continue;
      for (const typed of findTyped(text, labels, numbers)) {
        counts.typed += 1;
        const shown = shownText(paragraph);
        const where = {
          ...describe(paragraph, paragraph.end, paragraph.end),
          before: shown.slice(0, typed.begin),
          after: shown.slice(typed.end),
        };
        for (const number of typed.numbers) {
          const sameLabel = captions.filter((caption) => caption.label === typed.label);
          const candidates = sameLabel.filter((caption) => caption.number === number);
          for (const caption of candidates) caption.mentioned = true;
          const named = candidates.find((caption) => caption.nextNumber !== number) ?? candidates[0];
          const now = typed.text;
          const what = `${typed.label} ${number}`;
          if (!named && !sameLabel.some((caption) => caption.nextNumber === number)) {
            findings.push({ kind: 'typed-lost', now, what, ...where });
          } else if (named && named.nextNumber !== number) {
            const next = `${named.label} ${named.nextNumber}`;
            findings.push({ kind: 'typed-moves', now, what, next, title: named.title, ...where });
          }
        }
      }
    }
  }

  for (const caption of captions.filter((candidate) => !candidate.mentioned)) {
    findings.push({
      kind: 'unmentioned',
      now: `${caption.label} ${caption.number}`,
      title: caption.title,
      ...describe(caption.paragraph, caption.begin, caption.end),
    });
  }
  return { findings, counts };
}

function collectStories(story) {
  const boxes = story.tokens.filter((token) => token.type === 'box').map((token) => token.story);
  return [story, ...boxes.flatMap(collectStories)];
}

const covers = (bookmark, caption) =>
  bookmark.paragraph === caption.paragraph ||
  (bookmark.story === caption.paragraph.story && bookmark.begin <= caption.begin && caption.end <= bookmark.end);

function findCaptions(stories, fields, newResult) {
  const captions = [];
  for (const field of fields) {
    const { paragraph } = field;
    if (parseCode(field.code).name !== 'SEQ' || !paragraph || field.end === undefined || field.parent) continue;
    const { tokens } = field.story;
    const written = (resultOf) => readText(tokens, paragraph.begin, field.end + 1, resultOf);
    const now = splitCaption(written(shownResult));
    const next = splitCaption(
      written((inner) => {
        const result = newResult(inner);
        return typeof result === 'string' ? result : shownResult(inner);
      }),
    );
    if (!now || !next) continue;
    captions.push({
      label: now.label,
      number: now.number ?? now.attached,
      nextNumber: next.number ?? next.attached,
      title: titleAfter(readText(tokens, field.end + 1, paragraph.end, shownResult)),
      paragraph,
      begin: field.begin,
      end: field.end + 1,
    });
  }

  const labels = new Set(['Figure', 'Fig.', 'Table', ...captions.map((caption) => caption.label)]);
  const pattern = typedCaption([...labels]);
  const known = new Set(captions.map((caption) => caption.paragraph));
  for (const paragraph of stories.flatMap((story) => story.paragraphs)) {
    if (known.has(paragraph) || paragraph.insideField) continue;
    const text = handTyped(paragraph);
    const match = pattern.exec(text.trimEnd());
    if (!match || isContentsLine(text)) continue;
    captions.push({
      label: match[1],
      number: match[2],
      nextNumber: match[2],
      title: titleAfter(text.slice(match[0].length)),
      paragraph,
      begin: paragraph.begin,
      end: paragraph.begin,
      typedLength: match[0].length,
    });
  }
  return captions;
}

const splitCaption = (text) =>
  /(?<label>\p{L}[\p{L}.]*)(?:\s+(?<number>\S*\d\S*|[IVXLCivxlc]+|[A-Za-z])|(?<attached>\d\S*))$/u.exec(tidy(text).slice(-80))?.groups;

const titleAfter = (text) => tidy(text).replace(/^[.:–—-]\s*/, '');

const shownText = ({ story, begin, end }) => readText(story.tokens, begin, end, shownResult);

// Stands in for text that was not typed by hand. It keeps the length, so positions match the shown text.
const HIDDEN = '\u0000';

const handTyped = ({ story, begin, end }) =>
  readText(story.tokens, begin, end, (field) => HIDDEN.repeat(shownResult(field).length));

function typedText(paragraph, captions) {
  const text = handTyped(paragraph);
  const own = captions.find((caption) => caption.paragraph === paragraph && caption.typedLength);
  return own ? HIDDEN.repeat(own.typedLength) + text.slice(own.typedLength) : text;
}
