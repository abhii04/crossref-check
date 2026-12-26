// A story is one run of text in a Word file: the main text, the footnotes, a header.
// It is read into a flat list of tokens, because fields and bookmarks can start in one
// paragraph and end in another:
//   { type: 'paragraph', paragraph }   { type: 'text', text }   { type: 'box', story }
//   { type: 'bookmark', name }         { type: 'begin' | 'separate' | 'end', field }

// Tracked deletions, and formatting that holds no text.
const SKIPPED = new Set(['w:del', 'w:moveFrom', 'w:pPr', 'w:rPr', 'w:sdtPr', 'w:tblPr', 'w:trPr', 'w:tcPr']);

const children = (node) => Array.from(node.childNodes ?? []);

export const child = (element, name) =>
  element ? children(element).find((node) => node.nodeName === name) : undefined;

export const value = (element, name) => child(element, name)?.getAttribute('w:val') ?? undefined;

export function readStory(root, name, bookmarks = new Map()) {
  const story = { name, tokens: [], fields: [], paragraphs: [] };
  const { tokens } = story;
  const openFields = [];
  const openBookmarks = new Map();
  let paragraph = null;

  const beginField = (code, locked) => {
    const parent = openFields.at(-1) ?? null;
    if (parent && parent.separate === undefined) parent.nested = true;
    const field = { code, locked, parent, paragraph, story, begin: tokens.length, nested: false };
    tokens.push({ type: 'begin', field });
    openFields.push(field);
  };
  const separateField = () => {
    const field = openFields.at(-1);
    if (!field || field.separate !== undefined) return;
    field.separate = tokens.length;
    tokens.push({ type: 'separate', field });
  };
  const endField = () => {
    const field = openFields.pop();
    if (!field) return;
    field.end = tokens.length;
    tokens.push({ type: 'end', field });
    story.fields.push(field);
  };
  const addText = (text) => tokens.push({ type: 'text', text });

  function readParagraph(element) {
    const outer = paragraph;
    const properties = child(element, 'w:pPr');
    const numbering = child(properties, 'w:numPr');
    paragraph = {
      style: value(properties, 'w:pStyle'),
      list: value(numbering, 'w:numId'),
      level: value(numbering, 'w:ilvl'),
      insideField: openFields.length > 0,
      begin: tokens.length,
      story,
    };
    tokens.push({ type: 'paragraph', paragraph });
    story.paragraphs.push(paragraph);
    children(element).forEach(read);
    paragraph.end = tokens.length;
    addText('\n');
    paragraph = outer;
  }

  function readBox(element) {
    const box = readStory(element, 'a text box', bookmarks);
    tokens.push({ type: 'box', story: box });
  }

  function read(node) {
    if (SKIPPED.has(node.nodeName)) return;
    switch (node.nodeName) {
      case 'w:p':
        return readParagraph(node);
      case 'w:t':
      case 'm:t':
        return addText(node.textContent);
      case 'w:tab':
        return addText('\t');
      case 'w:br':
      case 'w:cr':
        return addText('\n');
      case 'w:noBreakHyphen':
        return addText('-');
      case 'w:instrText': {
        const field = openFields.at(-1);
        if (field && field.separate === undefined) field.code += node.textContent;
        return undefined;
      }
      case 'w:fldChar': {
        const type = node.getAttribute('w:fldCharType');
        if (type === 'begin') beginField('', isOn(node.getAttribute('w:fldLock')));
        else if (type === 'separate') separateField();
        else endField();
        return undefined;
      }
      case 'w:fldSimple':
        beginField(node.getAttribute('w:instr') ?? '', isOn(node.getAttribute('w:fldLock')));
        separateField();
        children(node).forEach(read);
        return endField();
      case 'w:bookmarkStart': {
        const bookmark = { story, paragraph, begin: tokens.length };
        const key = (node.getAttribute('w:name') ?? '').toLowerCase();
        openBookmarks.set(node.getAttribute('w:id'), bookmark);
        if (!bookmarks.has(key)) bookmarks.set(key, bookmark);
        return undefined;
      }
      case 'w:bookmarkEnd': {
        const bookmark = openBookmarks.get(node.getAttribute('w:id'));
        if (bookmark) bookmark.end = tokens.length;
        return undefined;
      }
      case 'w:txbxContent':
        return readBox(node);
      case 'mc:AlternateContent': {
        const content = child(node, 'mc:Choice') ?? child(node, 'mc:Fallback');
        return content && children(content).forEach(read);
      }
      default:
        return children(node).forEach(read);
    }
  }

  children(root).forEach(read);
  story.bookmarks = bookmarks;
  return story;
}

const isOn = (flag) => flag === '1' || flag === 'true' || flag === 'on';

/** The visible text between two tokens. `resultOf` gives the text a field shows. */
export function readText(tokens, begin, end, resultOf) {
  let text = '';
  for (let at = begin; at < end; at++) {
    const token = tokens[at];
    if (token.type === 'text') text += token.text;
    if (token.type === 'begin' && token.field.end !== undefined) {
      text += resultOf(token.field);
      at = token.field.end;
    }
  }
  return text;
}

/** The text a field shows now. */
export function shownResult(field) {
  if (field.separate === undefined) return '';
  return readText(field.story.tokens, field.separate + 1, field.end, shownResult);
}
