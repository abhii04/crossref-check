import { check } from './check.js';
import { openDocument } from './document.js';
import { UnreadableFile } from './zip.js';

const SHORT_LIST = 8;

const GROUPS = [
  {
    kinds: ['missing'],
    title: (count) => `${plural(count, 'reference')} to something that is gone`,
    fix: 'The caption, heading or bookmark was deleted. Word writes “Error!” here at the next update. Insert each reference again, or remove it.',
  },
  {
    kinds: ['stale'],
    title: (count) => `${plural(count, 'reference')} will change`,
    fix: 'If the new text is right, press Ctrl+A, then F9 in Word. If it is wrong, insert the reference again.',
  },
  {
    kinds: ['typed-lost', 'typed-moves'],
    title: (count) => `${plural(count, 'reference')} typed by hand ${count === 1 ? 'needs' : 'need'} a look`,
    fix: 'Word never updates these. Replace them with References > Cross-reference, or correct the number.',
  },
  {
    kinds: ['caption'],
    title: (count) => `${plural(count, 'caption')} will get a new number`,
    fix: 'The same Ctrl+A, then F9 updates these.',
  },
  {
    kinds: ['unmentioned'],
    title: (count) => `${plural(count, 'caption')} that the text never mentions`,
    fix: 'This is fine for some documents. Many journals and universities ask for every figure and table to be mentioned.',
  },
];

const byId = (id) => document.getElementById(id);
const results = byId('results');
const status = byId('status');

const plural = (count, word) => `${count} ${word}${count === 1 ? '' : 's'}`;

function element(name, content, className) {
  const node = document.createElement(name);
  if (className) node.className = className;
  node.append(...[content].flat());
  return node;
}

async function run(name, load) {
  results.replaceChildren();
  status.className = '';
  status.textContent = `Reading ${name}`;
  try {
    show(name, check(await openDocument(await load())));
  } catch (error) {
    status.className = 'error';
    status.textContent =
      error instanceof UnreadableFile ? error.message : `${name} could not be read. The file may be damaged.`;
    if (!(error instanceof UnreadableFile)) console.error(error);
  }
}

function show(name, { findings, counts }) {
  const problems = findings.filter((finding) => finding.kind !== 'unmentioned').length;
  const checked = `${plural(counts.references, 'cross-reference')}, ${plural(counts.captions, 'caption')} and ${plural(counts.typed, 'typed reference')}`;
  if (counts.references + counts.captions + counts.typed === 0) {
    status.textContent = `${name} has no captions or cross-references to check.`;
    return;
  }
  status.textContent = `${name}: ${problems ? plural(problems, 'problem') : 'no problems'} in ${checked}.`;
  results.replaceChildren(
    ...GROUPS.flatMap((group) => showGroup(group, findings.filter((finding) => group.kinds.includes(finding.kind)))),
    showNotes(counts),
  );
}

function showGroup(group, findings) {
  if (findings.length === 0) return [];
  const isShort = group.kinds.includes('unmentioned');
  const list = element('ol', findings.map(isShort ? showCaption : showFinding), isShort ? 'short' : '');
  const outside = findings.filter(({ kind, place }) => kind === 'stale' && /footnote|endnote|page/.test(place));
  const fix = [group.fix];
  if (outside.length) {
    fix.push(` ${outside.length} of them ${outside.length === 1 ? 'is' : 'are'} in notes, headers or footers, which that does not reach: click in there and press Ctrl+A, then F9 again.`);
  }
  const long = isShort && findings.length > SHORT_LIST;
  return element('section', [
    element('h2', group.title(findings.length)),
    element('p', fix, 'fix'),
    long ? element('details', [element('summary', 'Show them'), list]) : list,
  ]);
}

function showFinding(finding) {
  const line = element('p', [shorten(finding.before, 90, 'start')], 'excerpt');
  if (finding.kind === 'stale' || finding.kind === 'caption') {
    // A caption's own label is already in the text before it.
    const [now, next] = finding.kind === 'caption' ? [numberOf(finding.now), numberOf(finding.next)] : [finding.now, finding.next];
    line.append(element('del', now || 'nothing'), ' ', element('ins', shorten(next, 160, 'end') || 'nothing'));
  } else {
    line.append(element('mark', finding.now || 'an empty reference'));
  }
  line.append(shorten(finding.after, 70, 'end'));
  return element('li', [line, element('p', explain(finding), 'where')]);
}

const numberOf = (caption) => caption.slice(caption.lastIndexOf(' ') + 1);

function explain({ kind, what, next, title, visible, section, place }) {
  const parts = [];
  if (kind === 'missing' && visible) parts.push('The error already shows in the document.');
  if (kind === 'typed-lost') parts.push(`No caption is numbered ${what}.`);
  if (kind === 'typed-moves') parts.push(`The caption${title ? ` “${shorten(title, 60, 'end')}”` : ''} becomes ${next}.`);
  parts.push(location(section, place));
  return parts.filter(Boolean).join(' ');
}

function location(section, place) {
  const inside = place === 'the text' ? '' : place;
  const under = section ? `under “${shorten(section, 70, 'end')}”` : '';
  const where = [inside && `in ${inside}`, under].filter(Boolean).join(', ');
  return where && `${where[0].toUpperCase()}${where.slice(1)}.`;
}

const showCaption = ({ now, title, section, place }) =>
  element('li', [`${now}${title ? `. ${shorten(title, 90, 'end')}` : ''}`, element('p', location(section, place), 'where')]);

function showNotes(counts) {
  const notes = ['Tables of contents and lists of figures are not checked. Word rebuilds them when they update.'];
  if (counts.unknown) {
    notes.push(`Not predicted: ${plural(counts.unknown, 'reference')} to a page number or similar. The target exists, but only Word can work out the text.`);
  }
  if (counts.locked) notes.push(`Locked in Word, so never updated: ${plural(counts.locked, 'reference')}.`);
  return element('div', notes.map((note) => element('p', note)), 'notes');
}

/** Cuts text at a space, keeping the side next to the reference. */
function shorten(text, length, keep) {
  const flat = text.replace(/\s+/g, ' ');
  if (flat.length <= length) return flat;
  if (keep === 'start') return `… ${flat.slice(-length).replace(/^\S*\s/, '')}`;
  return `${flat.slice(0, length).replace(/\s\S*$/, '')} …`;
}

function openFile(file) {
  if (file) run(file.name, () => file.arrayBuffer());
}

byId('file').addEventListener('change', (event) => {
  openFile(event.target.files[0]);
  event.target.value = '';
});
byId('sample').addEventListener('click', () => {
  run('Sample report', async () => (await fetch('test/fixtures/report.docx')).arrayBuffer());
});

addEventListener('dragover', (event) => {
  event.preventDefault();
  document.body.classList.add('dragging');
});
addEventListener('dragleave', (event) => {
  if (!event.relatedTarget) document.body.classList.remove('dragging');
});
addEventListener('drop', (event) => {
  event.preventDefault();
  document.body.classList.remove('dragging');
  openFile(event.dataTransfer.files[0]);
});
