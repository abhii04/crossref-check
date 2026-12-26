export const escapePattern = (text) => text.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');

/**
 * Finds references that were typed by hand, such as "Figure 3", "Figs. 2 and 4" or "Tables 1–3".
 * `labels` are the caption labels in the document and `numbers` the caption numbers.
 */
export function findTyped(text, labels, numbers) {
  const separators = [...new Set(numbers.flatMap((number) => number.match(/[-–—:]/g) ?? []))].map(escapePattern).join('');
  const joint = `[.${separators}]`;
  const number = `(?:[A-Z]${joint}?)?\\d+(?:${joint}\\d+)*`;
  const between = '(?:\\s*,\\s*(?:and\\s+|&\\s*)?|\\s+(?:and|or|to)\\s+|\\s*[&–-]\\s*)';
  const found = [];

  for (const label of labels) {
    const word = /^fig(ure|\.)?$/i.test(label) ? 'fig(?:ures?|s?\\.?)' : `${escapePattern(label)}s?`;
    const pattern = new RegExp(`(?<![\\p{L}\\d])(${word})${/\p{Lo}$/u.test(label) ? '\\s*' : '\\s+'}(${number}(?:${between}${number})*)`, 'giu');
    for (const match of text.matchAll(pattern)) {
      const end = match.index + match[0].length;
      if (belongsToAnotherWork(text.slice(end))) continue;
      found.push({ label, begin: match.index, end, text: match[0], numbers: expand(match[2], number) });
    }
  }
  return found;
}

// "Figure 3 in Smith (2019)" or "Table 2 of [14]" is about someone else's figure.
const belongsToAnotherWork = (rest) => /^[a-z]?\s+(?:of|in|from)\s+[\p{Lu}[(]/u.test(rest);

function expand(list, number) {
  const parts = list.split(new RegExp(`(${number})`, 'u'));
  const numbers = [];
  for (let at = 1; at < parts.length; at += 2) {
    const isRange = /^\s*(?:to|[–-])\s*$/.test(parts[at - 1]);
    const [from, to] = [Number(numbers.at(-1)), Number(parts[at])];
    if (isRange && to > from && to - from < 50) {
      for (let between = from + 1; between < to; between++) numbers.push(String(between));
    }
    numbers.push(parts[at]);
  }
  return numbers;
}
