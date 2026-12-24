// Bounded, streaming inflation of an OPC (`.xlsx`) zip package.
//
// Decompression is the first place the reader meets hostile input: a "zip bomb" ships a few
// kilobytes that inflate to gigabytes. The zip's own size headers cannot be trusted to
// bound this: they are attacker-controlled. A header that declares a *large* size makes a
// naïve reader preallocate that much (an amplifier: tiny input, huge allocation); a header
// that lies *small* makes a size-preallocating inflater silently truncate real data. So no
// declared size is ever believed in the package's favour. Each part is fed to fflate's
// inflater in slices, and a running counter of real output aborts the moment it crosses the cap.
//
// Because DEFLATE cannot expand input by more than ~1032:1, feeding at most INPUT_SLICE
// compressed bytes before each counter check bounds the worst-case overshoot past the cap
// to one slice's expansion, not the whole (possibly enormous) stream.
//
// The cap alone is a poor bound on work, though. Two megabytes that inflate to five hundred stay
// under it, and cost every reader behind this one its time and memory by the hundred million
// elements. So a part of XML is held to what XML of a workbook can be as well ({@link PartSink}), and
// a declared size is believed *against* the package: one that says it is a bomb is taken at its word
// before anything is inflated.

import {Inflate, Unzip, type UnzipFile, UnzipInflate} from 'fflate';

import {concat} from '../../bytes.ts';
import {quoted} from '../../errors.ts';
import {PackageReadError} from './errors.ts';
import {readZipDirectory, zipEntries} from './zip-directory.ts';

// Compressed input is pushed in slices this size so decompressed output arrives in
// increments the running counter can check. Small enough that the worst-case overshoot
// (slice × DEFLATE's ~1032:1 ceiling ≈ 16 MiB) is negligible against a sane cap; large
// enough that a legitimate multi-hundred-megabyte package still streams in cheaply.
const INPUT_SLICE = 1 << 14;

/** More than DEFLATE can make of a byte, so a declared size beyond it is not one of the entry's data. */
const MAX_EXPANSION = 1032;

// What a part of XML may be. A sheet as large as the format allows was measured at 6 to 11 times its
// compressed size, whether full of numbers, of one number or of blank formatted cells: every cell states an
// address of its own. Texts repeated at length compress further, but are not made of elements.
const XML_PART = /\.(?:xml|rels|vml)$/i;
const MIB = 1024 * 1024;
/** Beyond this size, no XML at all compresses a hundredfold. */
const REPETITIVE = {bytes: 128 * MIB, ratio: 100};
/** Beyond this many elements, none of markup compresses thirtyfold. */
const DENSE = {bytes: 16 * MIB, ratio: 30, elements: 10_000_000, bytesPerElement: 40};

const refusal = (why: string): PackageReadError =>
  new PackageReadError(`refusing to inflate: ${why} (possible zip bomb)`);

const isRepetitive = (produced: number, consumed: number): boolean =>
  produced > REPETITIVE.bytes && produced > consumed * REPETITIVE.ratio;

/** The output all parts of a package have made so far, against its cap. */
class Budget {
  readonly cap: number;
  #total = 0;

  constructor(cap: number) {
    this.cap = cap;
  }

  spend(bytes: number): void {
    this.#total += bytes;
    if (this.#total > this.cap) throw refusal(`uncompressed output exceeds ${this.cap} bytes`);
  }
}

/** Gathers one part's output, and refuses the part once it is no part of a workbook. */
class PartSink {
  readonly #name: string;
  readonly #budget: Budget;
  readonly #isXml: boolean;
  // The output in one piece where the declared size could be true, so that a large part is not held twice.
  #whole: Uint8Array | undefined;
  #chunks: Uint8Array[] = [];
  #size = 0;
  #elements = 0;
  #counted = 0;

  constructor(name: string, budget: Budget, declared = 0) {
    this.#name = name;
    this.#budget = budget;
    this.#isXml = XML_PART.test(name);
    if (declared > 0 && declared <= budget.cap) this.#whole = new Uint8Array(declared);
  }

  /** Take a piece of output, made of `consumed` compressed bytes together with all before it. */
  take(chunk: Uint8Array, consumed: number): void {
    this.#budget.spend(chunk.length);
    if (this.#whole !== undefined && this.#size + chunk.length > this.#whole.length) {
      this.#chunks = [this.#whole.subarray(0, this.#size)];
      this.#whole = undefined;
    }
    if (this.#whole === undefined) this.#chunks.push(chunk);
    else this.#whole.set(chunk, this.#size);
    this.#size += chunk.length;
    if (this.#isXml && this.#size > DENSE.bytes && this.#size > consumed * DENSE.ratio)
      this.#judge(consumed);
  }

  #judge(consumed: number): void {
    if (isRepetitive(this.#size, consumed))
      throw refusal(`${quoted(this.#name)} is ${Math.floor(this.#size / consumed)} times its size`);
    let from = 0;
    for (const chunk of this.#whole ? [this.#whole.subarray(0, this.#size)] : this.#chunks) {
      const end = from + chunk.length;
      if (end > this.#counted) {
        this.#elements += openTags(chunk, Math.max(0, this.#counted - from));
        this.#counted = end;
      }
      from = end;
    }
    if (this.#elements > DENSE.elements && this.#size < this.#elements * DENSE.bytesPerElement)
      throw refusal(`too many elements in ${quoted(this.#name)}`);
  }

  result(): Uint8Array {
    if (this.#whole === undefined) return concat(this.#chunks, this.#size);
    return this.#size === this.#whole.length ? this.#whole : this.#whole.slice(0, this.#size);
  }
}

// The start tags in a piece of UTF-8 text. One cut in two at the end of the piece is counted: this
// estimates, and must not cost what it guards against.
function openTags(text: Uint8Array, from: number): number {
  let count = 0;
  for (let index = from; index < text.length; index++)
    if (text[index] === 0x3c && text[index + 1] !== 0x2f) count++;
  return count;
}

/**
 * Inflate every part of an `.xlsx` zip package, enforcing a hard ceiling on total
 * decompressed output.
 *
 * @param data - The raw zip bytes.
 * @param cap - Maximum total uncompressed output, in bytes, across all parts. Enforced
 *   against bytes actually produced; the archive's declared sizes can only refuse it sooner.
 * @returns A map of part path to inflated bytes.
 * @throws PackageReadError if inflation would exceed `cap`, or a part inflates to what no workbook
 *   holds: a probable zip bomb.
 * @throws Error raised by the zip layer if the archive is malformed or a part uses an unsupported
 *   compression method. Callers reach this through {@link inflateSpreadsheetPackage}, which is where
 *   those are classified; the raw error is deliberately not re-typed here, because its text is the
 *   one thing that must not reach a caller unfiltered.
 */
export function inflatePackage(data: Uint8Array, cap: number): Record<string, Uint8Array> {
  const directory = readZipDirectory(data);
  refuseDeclaredBombs(directory?.values() ?? [], cap);
  const entries = zipEntries(data, directory);
  if (entries === undefined) return inflateScanning(data, cap);

  const files = noFiles();
  const budget = new Budget(cap);
  for (const {name, method, compressed, declared} of entries) {
    admitName(name, files);
    if (method === 0) {
      budget.spend(compressed.length);
      files[name] = compressed.slice();
      continue;
    }
    if (method !== 8) throw new Error(`unknown compression type ${method}`);
    const believable = declared <= compressed.length * MAX_EXPANSION ? declared : 0;
    const sink = new PartSink(name, budget, believable);
    let consumed = 0;
    const inflate = new Inflate((chunk) => {
      sink.take(chunk, consumed);
    });
    do {
      const slice = compressed.subarray(consumed, consumed + INPUT_SLICE);
      consumed += slice.length;
      inflate.push(slice, consumed === compressed.length);
    } while (consumed < compressed.length);
    files[name] = sink.result();
  }
  return files;
}

// Null-prototype, and on both sides of the map. A zip entry name is attacker-chosen: an entry
// called `__proto__` would otherwise re-point this object's prototype at its bytes, and a part
// path resolved out of a relationship target would otherwise find `constructor` already present.
const noFiles = (): Record<string, Uint8Array> => Object.create(null) as Record<string, Uint8Array>;

// Refuse rather than choose. OPC forbids two parts with one name, and consumers disagree about
// which of them a package that carries them anyway means: reading the archive's central directory
// takes the first, streaming its local headers takes the last, and that disagreement is the whole
// of a "same file, two meanings" attack. A name that cannot be a part name at all is refused on
// the same grounds: normalising it away would be this reader deciding what the package said.
function admitName(name: string, files: Readonly<Record<string, Uint8Array>>): void {
  if (!isPartName(name)) throw new PackageReadError(`illegal part name ${quoted(name)} in package`);
  if (name in files) throw new PackageReadError(`duplicate part ${quoted(name)} in package`);
}

// A package that says what it inflates to is one to believe when that is too much. A size its data cannot
// have is a broken header rather than a bomb, and the data decides.
function refuseDeclaredBombs(
  entries: Iterable<{name: string; compressed: number; uncompressed: number}>,
  cap: number,
): void {
  let total = 0;
  for (const {name, compressed, uncompressed} of entries) {
    if (uncompressed > compressed * MAX_EXPANSION) continue;
    total += uncompressed;
    if (total > cap) throw refusal(`uncompressed output exceeds ${cap} bytes`);
    if (XML_PART.test(name) && isRepetitive(uncompressed, compressed))
      throw refusal(`${quoted(name)} is ${Math.floor(uncompressed / compressed)} times its size`);
  }
}

// The way of last resort, for a damaged archive or one written as a stream whose directory is lost: nothing
// says where an entry ends but the signature behind it, which the bytes of an entry can spell as well.
function inflateScanning(data: Uint8Array, cap: number): Record<string, Uint8Array> {
  const files = noFiles();
  const budget = new Budget(cap);
  let failure: Error | undefined;
  let offset = 0;

  const unzip = new Unzip((file: UnzipFile) => {
    const fail = (error: unknown): void => {
      failure ??= error instanceof Error ? error : new Error(String(error));
    };
    try {
      admitName(file.name, files);
    } catch (error) {
      fail(error);
    }
    const sink = new PartSink(file.name, budget);
    const start = offset;
    // `start()` is called either way: leaving an entry unstarted is not a state fflate's reader is
    // asked to be in, and the handler drops every chunk once a failure is set.
    file.ondata = (error, chunk, final): void => {
      if (failure) return;
      if (error) {
        fail(error);
        return;
      }
      try {
        sink.take(chunk, Math.max(offset - start, 1) + INPUT_SLICE);
        if (final) files[file.name] = sink.result();
      } catch (refused) {
        fail(refused);
      }
    };
    // `start()` reports an unsupported compression method through `ondata` above, then
    // throws trying to build the missing decoder. Keep the reported error (its message
    // names the method) and swallow the raw follow-on throw.
    try {
      file.start();
    } catch (error) {
      fail(error);
    }
  });
  unzip.register(UnzipInflate);

  do {
    const end = Math.min(offset + INPUT_SLICE, data.length);
    unzip.push(data.subarray(offset, end), end === data.length);
    offset = end;
  } while (offset < data.length && !failure);

  if (failure) throw failure;
  return files;
}

/**
 * Whether a zip entry name can be an OPC part name at all ([ISO/IEC 29500-2] 9.1.1): a relative
 * sequence of `/`-separated segments, none of which is `..`.
 *
 * A backslash, a leading slash, a drive letter or a `..` segment each name something outside the
 * package, and the package is a map rather than a filesystem, so none of them can be reached from
 * here. They are still rejected: the reader that resolves a relationship target and the zip tool the
 * user reaches for next do not have to agree about what such a name means, and a part this library
 * files under a normalised name is a part it has silently renamed.
 */
function isPartName(name: string): boolean {
  if (name === '' || name.startsWith('/') || name.includes('\\')) return false;
  if (/^[A-Za-z]:/.test(name)) return false;
  return !name.split('/').includes('..');
}
