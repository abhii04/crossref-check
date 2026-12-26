import { child, value } from './story.js';

const roman = (number) => {
  const parts = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'],
    [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
  let text = '';
  for (const [size, letters] of parts) {
    while (number >= size) {
      text += letters;
      number -= size;
    }
  }
  return text;
};

// Word counts a ... z, aa, bb ... zz, aaa.
const letters = (number) =>
  number < 1 ? '' : String.fromCharCode(97 + ((number - 1) % 26)).repeat(Math.ceil(number / 26));

const FORMATS = {
  decimal: String,
  decimalZero: (number) => String(number).padStart(2, '0'),
  lowerLetter: letters,
  upperLetter: (number) => letters(number).toUpperCase(),
  lowerRoman: roman,
  upperRoman: (number) => roman(number).toUpperCase(),
};

/** Writes a number in one of Word's formats, or returns null for a format this does not know. */
export const formatNumber = (number, format) => FORMATS[format]?.(number) ?? null;

const elements = (root, name) => (root ? Array.from(root.childNodes).filter((node) => node.nodeName === name) : []);

export function readStyles(root) {
  const styles = new Map();
  let fallback;
  for (const element of elements(root, 'w:style')) {
    const numbering = child(child(element, 'w:pPr'), 'w:numPr');
    const id = element.getAttribute('w:styleId');
    styles.set(id, {
      name: (value(element, 'w:name') ?? '').toLowerCase(),
      basedOn: value(element, 'w:basedOn'),
      list: value(numbering, 'w:numId'),
      level: value(numbering, 'w:ilvl'),
    });
    if (element.getAttribute('w:type') === 'paragraph' && element.getAttribute('w:default') === '1') fallback = id;
  }

  const chain = function* (id) {
    const seen = new Set();
    for (let at = id ?? fallback; styles.has(at) && !seen.has(at); at = styles.get(at).basedOn) {
      seen.add(at);
      yield [at, styles.get(at)];
    }
  };
  return {
    nameOf: (id) => styles.get(id ?? fallback)?.name ?? '',
    chain,
    headingLevel(id) {
      const match = /^heading ([1-9])$/.exec(styles.get(id ?? fallback)?.name ?? '');
      return match ? Number(match[1]) : null;
    },
  };
}

export function readLists(root) {
  const definitions = new Map();
  for (const element of elements(root, 'w:abstractNum')) {
    definitions.set(element.getAttribute('w:abstractNumId'), readLevels(element));
  }
  const lists = new Map();
  for (const element of elements(root, 'w:num')) {
    const id = value(element, 'w:abstractNumId');
    const levels = new Map(definitions.get(id));
    const restarts = new Map();
    for (const override of elements(element, 'w:lvlOverride')) {
      const level = Number(override.getAttribute('w:ilvl'));
      for (const [key, replaced] of readLevels(override)) levels.set(key, replaced);
      const start = value(override, 'w:startOverride');
      if (start !== undefined) restarts.set(level, Number(start));
    }
    lists.set(element.getAttribute('w:numId'), { definition: id, levels, restarts });
  }
  return lists;
}

function readLevels(element) {
  return new Map(
    elements(element, 'w:lvl').map((level) => [
      Number(level.getAttribute('w:ilvl')),
      {
        start: Number(value(level, 'w:start') ?? 0),
        format: value(level, 'w:numFmt') ?? 'decimal',
        text: value(level, 'w:lvlText') ?? '',
        style: value(level, 'w:pStyle'),
        restart: value(level, 'w:lvlRestart'),
        plainNumbers: Boolean(child(level, 'w:isLgl')),
      },
    ]),
  );
}

/** Counts through numbered paragraphs. Call `next` for every paragraph, in order. */
export function paragraphCounter(styles, lists) {
  const counters = new Map();
  const restarted = new Set();

  return function next(paragraph) {
    const place = findPlace(paragraph, styles, lists);
    if (!place) return null;
    const { listId, list, level } = place;

    if (!counters.has(list.definition)) counters.set(list.definition, []);
    const counts = counters.get(list.definition);
    const use = `${listId}/${level}`;
    if (!restarted.has(use) && list.restarts.has(level)) counts[level] = list.restarts.get(level) - 1;
    restarted.add(use);
    const startOf = (at) => list.levels.get(at)?.start ?? 1;
    counts[level] = (counts[level] ?? startOf(level) - 1) + 1;
    for (const at of list.levels.keys()) {
      // A level restarts after any higher level, unless it names the level that restarts it.
      const restartsAfter = Number(list.levels.get(at).restart ?? at);
      if (at > level && level < restartsAfter) counts[at] = undefined;
    }
    const numbers = Array.from({ length: level + 1 }, (_, at) => counts[at] ?? startOf(at));
    return { levels: list.levels, level, numbers };
  };
}

function findPlace(paragraph, styles, lists) {
  let listId = paragraph.list;
  let level = paragraph.level;
  for (const [id, style] of styles.chain(paragraph.style)) {
    if (listId !== undefined && level !== undefined) break;
    level ??= style.level;
    if (style.list === undefined) continue;
    listId ??= style.list;
    const linked = [...(lists.get(listId)?.levels ?? [])].find(([, definition]) => definition.style === id);
    level ??= linked?.[0];
  }
  const list = lists.get(listId);
  level = Number(level ?? 0);
  return list?.levels.has(level) ? { listId, list, level } : null;
}

/** The number as printed before the paragraph, such as "2.1" or "(b)". Null if unknown. */
export function ownNumber({ levels, level, numbers }, template = levels.get(level).text) {
  let known = true;
  const text = template.replace(/%([1-9])/g, (_, digit) => {
    const at = Number(digit) - 1;
    const format = levels.get(level).plainNumbers ? 'decimal' : levels.get(at)?.format;
    const written = formatNumber(numbers[at], format);
    if (written === null) known = false;
    return written;
  });
  return known && levels.get(level).format !== 'bullet' ? text.replace(/\.$/, '') : null;
}

/** The number with the levels above it, such as "2(b)(i)". */
export function fullNumber(place) {
  const own = ownNumber(place);
  if (own === null || place.level === 0 || place.levels.get(place.level).text.includes('%1')) return own;
  const above = fullNumber({ ...place, level: place.level - 1 });
  return above === null ? null : above + own;
}

/** Only the numbers and what separates them: "Chapter 2." gives "2". */
export function bareNumber(place) {
  const core = /%[1-9](?:.*%[1-9])?/.exec(place.levels.get(place.level).text);
  return core ? ownNumber(place, core[0]) : null;
}
