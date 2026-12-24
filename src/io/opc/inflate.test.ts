import assert from 'node:assert/strict';
import {test} from 'node:test';

import {strFromU8, strToU8, zipSync} from 'fflate';

import {inflatePackage} from './inflate.ts';

/** A deterministic, near-incompressible byte pattern, large enough to span several input
 *  slices once zipped, so the multi-chunk reassembly path is exercised. */
function noise(length: number): Uint8Array {
  const out = new Uint8Array(length);
  let state = 0x2545f491;
  for (let i = 0; i < length; i += 1) {
    state ^= state << 13;
    state ^= state >>> 17;
    state ^= state << 5;
    out[i] = state & 0xff;
  }
  return out;
}

const GENEROUS_CAP = 64 * 1024 * 1024;

test('a stored (uncompressed) entry passes through unchanged', () => {
  const bytes = noise(4096);
  const archive = zipSync({'raw.bin': bytes}, {level: 0});
  const files = inflatePackage(archive, GENEROUS_CAP);
  assert.deepEqual(files['raw.bin'], bytes);
});

test('a part whose data spans several input slices is reassembled byte-for-byte', () => {
  const bytes = noise(200 * 1024);
  const files = inflatePackage(zipSync({'big.bin': bytes}), GENEROUS_CAP);
  assert.deepEqual(files['big.bin'], bytes);
});

test('the running counter rejects output that exceeds the cap', () => {
  // 1 MiB of zeros compresses to a fraction of a kilobyte but inflates well past a 4 KiB cap.
  const archive = zipSync({'bomb.bin': new Uint8Array(1024 * 1024)});
  assert.throws(() => inflatePackage(archive, 4096), {
    name: 'PackageReadError',
    message: /possible zip bomb/,
  });
});

test('a header that lies small about its uncompressed size is still bounded by real output', () => {
  // The bound must consult *produced* bytes, never the archive's declared size. Forge the
  // local header's uncompressed-size field down to one byte: a declared-size filter would
  // wave this through, but the true 1 MiB of output must still trip the counter.
  const archive = zipSync({'liar.bin': new Uint8Array(1024 * 1024)});
  assert.deepEqual(
    [...archive.subarray(0, 4)],
    [0x50, 0x4b, 0x03, 0x04],
    'local file header at offset 0',
  );
  const view = new DataView(archive.buffer, archive.byteOffset, archive.byteLength);
  view.setUint32(22, 1, true); // uncompressed size → 1

  assert.throws(() => inflatePackage(archive, 64 * 1024), /possible zip bomb/);
});

test('an unsupported compression method is rejected, not silently dropped', () => {
  const archive = zipSync({'weird.bin': strToU8('data')});
  const view = new DataView(archive.buffer, archive.byteOffset, archive.byteLength);
  view.setUint16(8, 99, true); // compression method → an unknown value
  assert.throws(() => inflatePackage(archive, GENEROUS_CAP), /unknown compression/);
});

// ── Hand-assembled archives ─────────────────────────────────────────────────────────────────────────
// `zipSync` takes an object, so it cannot express two entries under one name or a name no OPC package
// may carry. These are written out byte by byte instead: stored (method 0) entries, a central
// directory, and an end-of-central-directory record.

const CRC_TABLE = Uint32Array.from({length: 256}, (_, byte) => {
  let value = byte;
  for (let bit = 0; bit < 8; bit++) value = value & 1 ? 0xedb8_8320 ^ (value >>> 1) : value >>> 1;
  return value >>> 0;
});

function crc32(bytes: Uint8Array): number {
  let value = 0xffff_ffff;
  for (const byte of bytes) value = (CRC_TABLE[(value ^ byte) & 0xff] as number) ^ (value >>> 8);
  return (value ^ 0xffff_ffff) >>> 0;
}

function storedZip(entries: readonly {name: string; data: Uint8Array}[]): Uint8Array {
  const local: number[] = [];
  const central: number[] = [];
  const u16 = (n: number): number[] => [n & 0xff, (n >> 8) & 0xff];
  const u32 = (n: number): number[] => [...u16(n & 0xffff), ...u16((n >>> 16) & 0xffff)];

  for (const {name, data} of entries) {
    const nameBytes = [...strToU8(name)];
    const shared = [
      ...u16(0), // flags
      ...u16(0), // method: stored
      ...u16(0), // modified time
      ...u16(0), // modified date
      ...u32(crc32(data)),
      ...u32(data.length), // compressed size
      ...u32(data.length), // uncompressed size
      ...u16(nameBytes.length),
    ];
    const localHeaderAt = local.length;
    local.push(...u32(0x0403_4b50), ...u16(20), ...shared, ...u16(0), ...nameBytes, ...data);
    central.push(
      ...u32(0x0201_4b50),
      ...u16(20), // version made by
      ...u16(20), // version needed
      ...shared,
      ...u16(0), // extra length
      ...u16(0), // comment length
      ...u16(0), // disk number
      ...u16(0), // internal attributes
      ...u32(0), // external attributes
      ...u32(localHeaderAt),
      ...nameBytes,
    );
  }

  return Uint8Array.from([
    ...local,
    ...central,
    ...u32(0x0605_4b50),
    ...u16(0),
    ...u16(0),
    ...u16(entries.length),
    ...u16(entries.length),
    ...u32(central.length),
    ...u32(local.length),
    ...u16(0), // comment length
  ]);
}

test('two parts under one name are refused rather than one of them being chosen', () => {
  // Walking the central directory takes the first, streaming the local headers takes the last, and a
  // package that carries both is a package that means different things to different readers.
  const archive = storedZip([
    {name: 'xl/worksheets/sheet1.xml', data: strToU8('<first/>')},
    {name: 'xl/worksheets/sheet1.xml', data: strToU8('<second/>')},
  ]);
  assert.throws(() => inflatePackage(archive, GENEROUS_CAP), {
    name: 'PackageReadError',
    message: /duplicate part "xl\/worksheets\/sheet1.xml"/,
  });
});

test('an entry name that cannot be a part name is refused, not normalised', () => {
  for (const name of ['/xl/workbook.xml', 'xl\\workbook.xml', '../outside.xml', 'C:/outside.xml']) {
    assert.throws(
      () => inflatePackage(storedZip([{name, data: strToU8('<x/>')}]), GENEROUS_CAP),
      {name: 'PackageReadError', message: /illegal part name/},
      name,
    );
  }
});

// ── What XML may inflate to ─────────────────────────────────────────────────────────────────────────

const MIB = 1024 * 1024;
const LARGE_CAP = 512 * MIB;
const SHEET = 'xl/worksheets/sheet1.xml';

// Forge the uncompressed size of an archive's one entry, in both of its headers.
function declaring(archive: Uint8Array, size: number): Uint8Array {
  const forged = archive.slice();
  const view = new DataView(forged.buffer);
  view.setUint32(22, size, true);
  const directory = view.getUint32(forged.length - 6, true);
  view.setUint32(directory + 24, size, true);
  return forged;
}

const bomb = zipSync({[SHEET]: strToU8('<c/>'.repeat(40 * MIB))}, {level: 9});

test('a sheet that declares what no workbook inflates to is refused before it is inflated', () => {
  // Its data is gone: only what the directory says can be the reason.
  const hollow = bomb.slice();
  hollow.fill(0xff, 60, 5000);
  assert.throws(() => inflatePackage(hollow, LARGE_CAP), {
    name: 'PackageReadError',
    message: /refusing to inflate: .*sheet1.xml" is \d+ times its size/,
  });
});

test('a sheet that declares less is refused for its elements, long before the cap', () => {
  assert.throws(() => inflatePackage(declaring(bomb, 1000), LARGE_CAP), {
    name: 'PackageReadError',
    message: /refusing to inflate: too many elements/,
  });
});

test('a long text repeated in a part of XML is no bomb, nor is a picture of one colour', () => {
  const text = strToU8(`<c><is><t>${'text '.repeat(200)}</t></is></c>`.repeat(30_000));
  const pixels = new Uint8Array(140 * MIB);
  const files = inflatePackage(zipSync({[SHEET]: text, 'xl/media/a.bmp': pixels}), LARGE_CAP);
  assert.equal(files[SHEET]?.length, text.length);
  assert.equal(files['xl/media/a.bmp']?.length, pixels.length);
});

test('a size declared too small or too large leaves the data as it is', () => {
  const bytes = strToU8(Array.from({length: 40_000}, (_, index) => `<v>${index}</v>`).join(''));
  const archive = zipSync({[SHEET]: bytes});
  for (const size of [0, 1, bytes.length - 1, bytes.length + 1, 0x7fff_ffff])
    assert.deepEqual(inflatePackage(declaring(archive, size), GENEROUS_CAP)[SHEET], bytes);
});

// An archive written as a stream: the sizes are behind the data and in the directory.
function streamed(archive: Uint8Array, signed: boolean): Uint8Array {
  const view = new DataView(archive.buffer, archive.byteOffset);
  const end = archive.length - 22,
    directory = view.getUint32(end + 16, true);
  const descriptor = [...archive.subarray(14, 26)];
  const behind = signed ? [0x50, 0x4b, 0x07, 0x08, ...descriptor] : descriptor;
  const result = Uint8Array.from([
    ...archive.subarray(0, directory),
    ...behind,
    ...archive.subarray(directory),
  ]);
  const forged = new DataView(result.buffer);
  forged.setUint16(6, 8, true);
  result.fill(0, 14, 26);
  forged.setUint16(directory + behind.length + 8, 8, true);
  forged.setUint32(end + behind.length + 16, directory + behind.length, true);
  return result;
}

test('an entry written as a stream ends where the directory says, whatever its bytes spell', () => {
  // Stored, so that the signatures of a descriptor, a directory and a header stand in the data.
  const spelled = strToU8('PK\x07\x08 PK\x01\x02 PK\x03\x04 PK\x07\x08'.repeat(20));
  for (const signed of [true, false])
    for (const level of [0, 6] as const) {
      const archive = streamed(zipSync({'a.bin': spelled}, {level}), signed);
      const files = inflatePackage(archive, GENEROUS_CAP);
      assert.deepEqual(Object.keys(files), ['a.bin']);
      assert.equal(strFromU8(files['a.bin'] ?? new Uint8Array(), true), strFromU8(spelled, true));
    }
});

test('an archive without its directory is still read by the headers of its entries', () => {
  const bytes = noise(50_000);
  for (const archive of [zipSync({'a.bin': bytes}), streamed(zipSync({'a.bin': bytes}), true)]) {
    const view = new DataView(archive.buffer, archive.byteOffset);
    const cut = archive.subarray(0, view.getUint32(archive.length - 6, true));
    const ended = Uint8Array.from([...cut, 0x50, 0x4b, 0x01, 0x02, ...new Uint8Array(8)]);
    assert.deepEqual(inflatePackage(ended, GENEROUS_CAP)['a.bin'], bytes);
  }
});
