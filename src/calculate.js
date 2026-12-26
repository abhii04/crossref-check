import { bareNumber, formatNumber, fullNumber, ownNumber, paragraphCounter } from './numbering.js';
import { readText, shownResult } from './story.js';

export const MISSING = Symbol('missing');

const SEQ_FORMATS = {
  arabic: 'decimal',
  roman: 'lowerRoman',
  ROMAN: 'upperRoman',
  Roman: 'upperRoman',
  alphabetic: 'lowerLetter',
  ALPHABETIC: 'upperLetter',
};

/** Splits a field code: ` REF _Ref1 \h ` gives name REF, words [_Ref1], switches h. */
export function parseCode(code) {
  const parts = code.match(/"[^"]*"|\\[^\s"]|[^\s"\\]+/g) ?? [];
  const parsed = { name: (parts.shift() ?? '').toUpperCase(), words: [], switches: new Map() };
  const takesValue = parsed.name === 'SEQ' ? /^[*#rs]$/ : /^[*#d]$/;
  while (parts.length) {
    const part = parts.shift();
    if (!part.startsWith('\\')) {
      parsed.words.push(part.replace(/^"|"$/g, ''));
      continue;
    }
    const key = part.slice(1).toLowerCase();
    const argument = takesValue.test(key) && parts.length && !parts[0].startsWith('\\') ? parts.shift() : '';
    if (key === '*' && /^(mergeformat|charformat)$/i.test(argument)) continue;
    parsed.switches.set(key, argument.replace(/^"|"$/g, ''));
  }
  return parsed;
}

export const isInsideContents = (field) => {
  for (let at = field.parent; at; at = at.parent) if (/^\s*(TOC|INDEX|TOA)\b/i.test(at.code)) return true;
  return false;
};

/** True for a field that is part of another field's instructions, as in { IF { REF x } = 1 ... }. */
export const isInsideCode = ({ parent, begin }) => Boolean(parent) && !(parent.separate < begin);

/**
 * Works out what Word would write in each field at the next update.
 * Returns a function from a field to its new text, MISSING when the target is gone,
 * or null when this cannot be known without laying out the pages.
 */
export function calculate({ main, others, styles, lists }) {
  const places = new Map();
  const sequences = new Map();
  const setByFields = new Set();
  const allParagraphs = [];

  for (const top of [main, ...others]) {
    const nextNumber = paragraphCounter(styles, lists);
    const counters = new Map();
    let headingsSeen = Array(10).fill(0);
    let heading = null;

    const visit = (story) => {
      for (const token of story.tokens) {
        if (token.type === 'paragraph') {
          const { paragraph } = token;
          places.set(paragraph, nextNumber(paragraph));
          if (story === main) allParagraphs.push(paragraph);
          const level = styles.headingLevel(paragraph.style);
          if (level) {
            headingsSeen = headingsSeen.map((count, at) => (at >= level ? count + 1 : count));
            heading = paragraph;
          }
          paragraph.heading = heading;
        }
        if (token.type === 'box') visit(token.story);
        if (token.type === 'begin') {
          const parsed = parseCode(token.field.code);
          if (parsed.name === 'SET' || parsed.name === 'ASK') setByFields.add(parsed.words[0]?.toLowerCase());
          if (parsed.name === 'SEQ') sequences.set(token.field, nextInSequence(parsed, counters, headingsSeen));
        }
      }
    };
    visit(top);
  }

  const cache = new Map();
  const running = new Set();

  function newResult(field) {
    if (cache.has(field)) return cache.get(field);
    if (running.has(field)) return null;
    running.add(field);
    const result = field.nested || field.locked ? null : calculateField(field);
    running.delete(field);
    cache.set(field, result);
    return result;
  }

  const numberOf = (paragraph) => {
    const place = places.get(paragraph);
    return place ? ownNumber(place) : null;
  };

  function calculateField(field) {
    const code = parseCode(field.code);
    switch (code.name) {
      case 'SEQ':
        return sequences.get(field) ?? null;
      case 'STYLEREF':
        return styleReference(field, code);
      case 'REF':
        return reference(code);
      case 'PAGEREF':
      case 'NOTEREF':
        return findBookmark(code) ? null : MISSING;
      default:
        return null;
    }
  }

  function findBookmark(code) {
    const bookmark = main.bookmarks.get((code.words[0] ?? '').toLowerCase());
    return bookmark?.end === undefined ? undefined : bookmark;
  }

  function reference(code) {
    if (setByFields.has(code.words[0]?.toLowerCase())) return null;
    const bookmark = findBookmark(code);
    if (!bookmark) return MISSING;
    const { switches } = code;
    if (['p', 'f', 't', 'd', '#'].some((key) => switches.has(key))) return null;
    if (['n', 'r', 'w'].some((key) => switches.has(key))) {
      const place = places.get(paragraphAt(bookmark));
      if (!place) return '0';
      if (switches.has('w')) return fullNumber(place);
      const relativeMayDiffer = switches.has('r') && ownNumber(place) !== fullNumber(place);
      return relativeMayDiffer ? null : ownNumber(place);
    }
    const text = readText(bookmark.story.tokens, bookmark.begin, bookmark.end, (inner) => {
      const result = newResult(inner);
      return typeof result === 'string' ? result : shownResult(inner);
    });
    return withCase(text, switches.get('*'));
  }

  function styleReference(field, code) {
    if (field.story.pageBased) return null;
    const wanted = /^[1-9]$/.test(code.words[0]) ? `heading ${code.words[0]}` : code.words[0]?.toLowerCase();
    const matches = (paragraph) => styles.nameOf(paragraph.style) === wanted;
    const here = allParagraphs.indexOf(field.paragraph);
    if (here < 0) return null;
    const target =
      allParagraphs.slice(0, here + 1).findLast(matches) ?? allParagraphs.slice(here + 1).find(matches);
    if (!target) return null;
    const place = places.get(target);
    if (code.switches.has('s')) return place ? bareNumber(place) : '0';
    if (code.switches.size > 0) return null;
    return readText(target.story.tokens, target.begin, target.end, shownResult);
  }

  return { newResult, numberOf, findTarget: (field) => findBookmark(parseCode(field.code)) };
}

export const paragraphAt = (bookmark) =>
  bookmark.paragraph ?? bookmark.story.paragraphs.find((paragraph) => paragraph.begin >= bookmark.begin);

function nextInSequence({ words, switches }, counters, headingsSeen) {
  if (words.length !== 1) return null;
  const key = words[0].toLowerCase();
  const counter = counters.get(key) ?? { count: 0, headings: 0 };
  counters.set(key, counter);

  if (switches.has('s')) {
    const seen = headingsSeen[Number(switches.get('s'))];
    if (seen !== counter.headings) counter.count = 0;
    counter.headings = seen;
  }
  if (switches.has('r')) counter.count = Number(switches.get('r'));
  else if (!switches.has('c')) counter.count += 1;

  if (switches.has('h') && !switches.has('*')) return '';
  const format = switches.get('*') ?? 'arabic';
  return formatNumber(counter.count, SEQ_FORMATS[format] ?? SEQ_FORMATS[format.toLowerCase()]);
}

function withCase(text, format) {
  switch (format?.toLowerCase()) {
    case undefined:
      return text;
    case 'upper':
      return text.toUpperCase();
    case 'lower':
      return text.toLowerCase();
    default:
      return null;
  }
}

