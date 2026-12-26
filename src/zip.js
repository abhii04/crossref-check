const END_OF_DIRECTORY = 0x06054b50;
const DIRECTORY_ENTRY = 0x02014b50;
const OLD_OFFICE_FILE = 0xd0cf11e0;

export class UnreadableFile extends Error {}

/** Reads the directory of a zip file and returns a function that extracts one entry as text. */
export function openZip(buffer) {
  const view = new DataView(buffer);
  if (buffer.byteLength >= 4 && view.getUint32(0) === OLD_OFFICE_FILE) {
    throw new UnreadableFile(
      'This is an old .doc file or it has a password. In Word, save it as a .docx without a password and try again.',
    );
  }

  const end = findEndOfDirectory(view);
  if (end < 0) throw new UnreadableFile('This is not a .docx file, or it is damaged.');

  const entries = new Map();
  let at = view.getUint32(end + 16, true);
  for (let left = view.getUint16(end + 10, true); left > 0; left--) {
    if (at + 46 > buffer.byteLength || view.getUint32(at, true) !== DIRECTORY_ENTRY) {
      throw new UnreadableFile('This .docx file is damaged.');
    }
    const nameLength = view.getUint16(at + 28, true);
    const name = new TextDecoder().decode(new Uint8Array(buffer, at + 46, nameLength));
    entries.set(name, {
      method: view.getUint16(at + 10, true),
      size: view.getUint32(at + 20, true),
      header: view.getUint32(at + 42, true),
    });
    at += 46 + nameLength + view.getUint16(at + 30, true) + view.getUint16(at + 32, true);
  }

  return async function readText(name) {
    const entry = entries.get(name);
    if (!entry) return null;
    const start =
      entry.header + 30 + view.getUint16(entry.header + 26, true) + view.getUint16(entry.header + 28, true);
    const bytes = new Uint8Array(buffer, start, entry.size);
    if (entry.method === 0) return new TextDecoder().decode(bytes);
    if (entry.method !== 8) throw new UnreadableFile('This .docx file uses a compression this page cannot read.');
    const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Response(stream).text();
  };
}

function findEndOfDirectory(view) {
  const lowest = Math.max(0, view.byteLength - 22 - 0xffff);
  for (let at = view.byteLength - 22; at >= lowest; at--) {
    if (view.getUint32(at, true) === END_OF_DIRECTORY) return at;
  }
  return -1;
}
