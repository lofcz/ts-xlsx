// Where the entries of a zip archive lie: its central directory, and the local headers in front of the data.
//
// The entries are taken as their local headers state them, in the order they lie in, so a part the
// directory keeps quiet about is met all the same. The directory answers what a local header may leave out:
// an archive written as a stream states an entry's sizes behind its data, where only the directory says
// how far that is. Nothing here is trusted beyond the bytes there are.

import {strFromU8} from 'fflate';

const LOCAL = 0x04034b50,
  CENTRAL = 0x02014b50,
  END = 0x06054b50,
  END64 = 0x06064b50,
  END64_LOCATOR = 0x07064b50;
/** What a 32-bit field holds when a zip64 field has the number. */
const IN_ZIP64 = 0xffff_ffff;

/** What the directory says of an entry. */
export interface DirectoryEntry {
  readonly name: string;
  readonly compressed: number;
  readonly uncompressed: number;
}

/** An entry as it lies in the archive, still compressed. */
export interface ZipEntry {
  readonly name: string;
  readonly method: number;
  readonly compressed: Uint8Array;
  /** The size it is said to have uncompressed, or 0 where nothing says. */
  readonly declared: number;
}

const viewOf = (data: Uint8Array): DataView =>
  new DataView(data.buffer, data.byteOffset, data.byteLength);

const nameAt = (data: Uint8Array, start: number, length: number, flags: number): string =>
  strFromU8(data.subarray(start, start + length), (flags & 0x800) === 0);

// The 64-bit fields of an entry's extra field, which hold, in order, those of `fields` that say so.
function zip64(view: DataView, start: number, length: number, fields: readonly number[]): number[] {
  const values = [...fields];
  if (!values.includes(IN_ZIP64)) return values;
  const end = Math.min(start + length, view.byteLength);
  for (let at = start; at + 4 <= end;) {
    const id = view.getUint16(at, true),
      size = view.getUint16(at + 2, true);
    if (id === 1) {
      let next = at + 4;
      return values.map((value) => {
        if (value !== IN_ZIP64 || next + 8 > Math.min(at + 4 + size, end)) return value;
        const wide = Number(view.getBigUint64(next, true));
        next += 8;
        return wide;
      });
    }
    at += 4 + size;
  }
  return values;
}

/** The central directory by the offset of each entry's local header, or undefined if there is none to read. */
export function readZipDirectory(
  data: Uint8Array,
): ReadonlyMap<number, DirectoryEntry> | undefined {
  const view = viewOf(data);
  // The record at the end is followed by a comment of up to 64 KiB.
  let end = data.length - 22;
  const first = Math.max(0, end - 0xffff);
  while (end >= first && view.getUint32(end, true) !== END) end--;
  if (end < first) return undefined;
  let count = view.getUint16(end + 10, true),
    at = view.getUint32(end + 16, true);
  if (count === 0xffff || at === IN_ZIP64) {
    if (end < 20 || view.getUint32(end - 20, true) !== END64_LOCATOR) return undefined;
    const record = Number(view.getBigUint64(end - 12, true));
    if (record + 56 > data.length || view.getUint32(record, true) !== END64) return undefined;
    count = Number(view.getBigUint64(record + 32, true));
    at = Number(view.getBigUint64(record + 48, true));
  }
  const entries = new Map<number, DirectoryEntry>();
  for (let index = 0; index < count; index++) {
    if (at + 46 > data.length || view.getUint32(at, true) !== CENTRAL) return undefined;
    const nameLength = view.getUint16(at + 28, true),
      extraLength = view.getUint16(at + 30, true);
    const [uncompressed = 0, compressed = 0, offset = 0] = zip64(
      view,
      at + 46 + nameLength,
      extraLength,
      [view.getUint32(at + 24, true), view.getUint32(at + 20, true), view.getUint32(at + 42, true)],
    );
    const name = nameAt(data, at + 46, nameLength, view.getUint16(at + 8, true));
    entries.set(offset, {name, compressed, uncompressed});
    at += 46 + nameLength + extraLength + view.getUint16(at + 32, true);
  }
  return entries;
}

/**
 * Every entry of the archive, or undefined where that cannot be told: an entry does not say how long it is and
 * the directory does not either, or it is longer than the archive.
 */
export function zipEntries(
  data: Uint8Array,
  directory: ReadonlyMap<number, DirectoryEntry> | undefined,
): readonly ZipEntry[] | undefined {
  const view = viewOf(data);
  const entries: ZipEntry[] = [];
  for (let at = nextHeader(view, 0); at !== undefined; at = nextHeader(view, at)) {
    if (at + 30 > data.length) return undefined;
    const flags = view.getUint16(at + 6, true),
      method = view.getUint16(at + 8, true),
      nameLength = view.getUint16(at + 26, true),
      extraLength = view.getUint16(at + 28, true);
    const listed = directory?.get(at);
    let [uncompressed = 0, compressed = 0] = zip64(view, at + 30 + nameLength, extraLength, [
      view.getUint32(at + 22, true),
      view.getUint32(at + 18, true),
    ]);
    if ((flags & 8) !== 0) {
      if (listed === undefined) return undefined;
      ({uncompressed, compressed} = listed);
    }
    const start = at + 30 + nameLength + extraLength,
      end = start + compressed;
    if (end > data.length) return undefined;
    entries.push({
      name: nameAt(data, at + 30, nameLength, flags),
      method,
      compressed: data.subarray(start, end),
      declared: uncompressed,
    });
    at = end;
  }
  return entries;
}

// The next local header, past whatever an entry is followed by. The directory ends the entries.
function nextHeader(view: DataView, from: number): number | undefined {
  for (let at = from; at + 4 <= view.byteLength; at++) {
    if (view.getUint8(at) !== 0x50) continue;
    const signature = view.getUint32(at, true);
    if (signature === LOCAL) return at;
    if (signature === CENTRAL || signature === END) return undefined;
  }
  return undefined;
}
