import { readLists, readStyles } from './numbering.js';
import { child, readStory } from './story.js';
import { openZip, UnreadableFile } from './zip.js';

const RELATIONS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const STRICT_RELATIONS = 'http://purl.oclc.org/ooxml/officeDocument/relationships';

/** Opens a .docx and reads the parts that matter for cross-references. */
export async function openDocument(buffer, parser = new DOMParser()) {
  const readText = openZip(buffer);
  const readXml = async (path) => {
    const text = path && (await readText(path));
    return text ? parser.parseFromString(text, 'application/xml').documentElement : null;
  };

  const [mainPath] = (await related(readXml, '')).officeDocument ?? [];
  const root = await readXml(mainPath);
  const body = child(root, 'w:body');
  if (!body) throw new UnreadableFile('There is no Word text in this file.');

  const parts = await related(readXml, mainPath);
  const main = readStory(body, 'the text');
  const others = [];
  const names = { footnotes: 'a footnote', endnotes: 'an endnote', header: 'a page header', footer: 'a page footer' };
  for (const [kind, name] of Object.entries(names)) {
    for (const path of parts[kind] ?? []) {
      const part = await readXml(path);
      if (!part) continue;
      const story = readStory(part, name, main.bookmarks);
      story.pageBased = kind === 'header' || kind === 'footer';
      others.push(story);
    }
  }
  return {
    main,
    others,
    styles: readStyles(await readXml(parts.styles?.[0])),
    lists: readLists(await readXml(parts.numbering?.[0])),
  };
}

/** Lists the parts a part links to, by kind: { styles: ['word/styles.xml'], ... } */
async function related(readXml, path) {
  const folder = path.slice(0, path.lastIndexOf('/') + 1);
  const root = await readXml(`${folder}_rels/${path.slice(folder.length)}.rels`);
  const parts = {};
  for (const link of Array.from(root?.childNodes ?? [])) {
    if (link.nodeName !== 'Relationship' || link.getAttribute('TargetMode') === 'External') continue;
    const type = link.getAttribute('Type');
    if (!type.startsWith(RELATIONS) && !type.startsWith(STRICT_RELATIONS)) continue;
    const target = link.getAttribute('Target');
    const kind = type.slice(type.lastIndexOf('/') + 1);
    (parts[kind] ??= []).push(target.startsWith('/') ? target.slice(1) : folder + target);
  }
  return parts;
}
