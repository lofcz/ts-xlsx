import {MAX_COLUMN, MAX_ROW, numberToColumn} from '../../core/address.ts';
import {XmlParseError} from '../../xml/errors.ts';
import {elementRanges, parseXml} from '../../xml/xml-read.ts';
import {localName, markupAt, parseAttributes, tagAt} from '../../xml/xml-scan.ts';
import {openSpreadsheetPackage, readPartRelationships} from '../opc/read-opc.ts';
import type {ReadPackageOptions} from '../opc/read-options.ts';
import {unsupportedWorkbookPart} from '../opc/sniff-format.ts';
import {workbookSheetsPass} from './read-workbook-xml.ts';

/** An immutable worksheet source suitable for structured cloning to another thread.
 * Values and styles remain encoded until the consumer requests a row.
 */
export interface WorksheetSource {
  readonly xml: string;
  /** Worksheet XML with ordinary cells omitted. Formulas and row properties remain. */
  readonly metadataXml: string;
  /** Triples of 1-based row number, start offset, end offset into {@link xml}. */
  readonly rows: Uint32Array;
  /** Triples of 1-based column, start offset and end offset for each cell. */
  readonly cells: Uint32Array;
  /** Cell indexes at the beginning of each indexed row, with one final end index. */
  readonly rowCellStarts: Uint32Array;
  readonly rowCount: number;
  readonly columnCount: number;
  readonly cellCount: number;
}

/** A package opened without building a mutable workbook or decoding cell values. */
export interface XlsxSource {
  readonly files: Readonly<Record<string, Uint8Array>>;
  readonly worksheets: readonly (WorksheetSource & {
    readonly name: string;
    readonly path: string;
  })[];
}

/**
 * The most cells, or pooled strings, a package is indexed for. A cell Excel writes takes 14 bytes or more, so
 * a package within the default bound on its unpacked size holds fewer; a hostile one packs a hundred million
 * empty elements into two megabytes, and the index of those would take the memory before anything is read.
 */
const MAX_INDEXED = 40_000_000;

// Empty elements are refused well before that: a cell or a string with anything in it takes more than these
// bytes, so ten million of them that do not are none of a workbook's.
const SAMPLE = 10_000_000;
const MIN_CELL = 7,
  MIN_STRING = 10;

// Said before the work is done, by how many elements the text so far has held.
function assertPlausible(
  what: string,
  count: number,
  bytes: number,
  minimum: number,
  most: number,
): void {
  if (count > most || (count === SAMPLE && bytes < SAMPLE * minimum))
    throw new XmlParseError(`too many ${what}: ${count} in the first ${bytes} characters`);
}

/** Numbers appended to a typed array that grows by doubling. */
class Offsets {
  #values = new Uint32Array(1024);
  #length = 0;

  get length(): number {
    return this.#length;
  }

  push(value: number): void {
    if (this.#length === this.#values.length) {
      const grown = new Uint32Array(this.#values.length * 2);
      grown.set(this.#values);
      this.#values = grown;
    }
    this.#values[this.#length++] = value;
  }

  push3(a: number, b: number, c: number): void {
    this.push(a);
    this.push(b);
    this.push(c);
  }

  /** The numbers, in an array of exactly their size. */
  result(): Uint32Array {
    return this.#values.slice(0, this.#length);
  }
}

const SPACE = 0x20,
  QUOTE = 0x22,
  SLASH = 0x2f,
  EQUALS = 0x3d,
  GT = 0x3e;
const isSpace = (code: number): boolean =>
  code === SPACE || code === 0x09 || code === 0x0a || code === 0x0d;

// Whether every `<` of a part starts a tag: it has no comment, no CDATA and no instruction in its body.
function hasSimpleMarkup(xml: string): boolean {
  const declarationEnd = /^\s*<\?xml[\t\n\r ]/.test(xml) ? xml.indexOf('?>') + 2 : 0;
  return !xml.includes('<!') && xml.indexOf('<?', declarationEnd) < 0;
}

/** Pairs of start/end offsets for shared string items in document order.
 * Consumers can slice one complete `si` element without decoding the rest of the pool.
 */
export function indexSharedStrings(xml: string): Uint32Array {
  const offsets = new Offsets();
  const add = (start: number, end: number): void => {
    offsets.push(start);
    offsets.push(end);
    assertPlausible('shared strings', offsets.length / 2, end, MIN_STRING, MAX_INDEXED);
  };
  // As with cells: in a pool without comments, CDATA or prefixes, an item ends at the next end tag of its name.
  if (!hasSimpleMarkup(xml) || !/<sst[\s/>]/.test(xml.slice(0, 1000))) {
    for (const item of elementRanges(xml, 'si')) add(item.start, item.end);
    return offsets.result();
  }
  for (let start = xml.indexOf('<si'); start >= 0; start = xml.indexOf('<si', start)) {
    let at = start + 3;
    const next = xml.charCodeAt(at);
    if (next !== GT && next !== SLASH && next !== SPACE && !isSpace(next)) {
      start = at;
      continue;
    }
    if (next !== GT) at = xml.indexOf('>', at);
    if (at < 0) throw new XmlParseError('unterminated <si> element');
    if (xml.charCodeAt(at - 1) !== SLASH) {
      at = xml.indexOf('</si>', at);
      if (at < 0) throw new XmlParseError('unterminated <si> element');
      at += 4;
    }
    add(start, at + 1);
    start = at + 1;
  }
  return offsets.result();
}

/** Open the package once and index worksheet rows for on-demand cell decoding. */
export function readXlsxSource(data: Uint8Array, options: ReadPackageOptions = {}): XlsxSource {
  const opened = openSpreadsheetPackage(data, options.maxUncompressedBytes);
  if (opened.workbookXml === undefined)
    throw unsupportedWorkbookPart(
      opened.pkg.partBytes,
      opened.documentPath,
      'the binary .xlsb format cannot be indexed as XML; read it with readXlsx or readXlsb',
    );
  const pass = workbookSheetsPass();
  parseXml(opened.workbookXml, pass.handlers);
  const rels = readPartRelationships(opened.documentPath, opened.pkg.partText);
  const worksheets: XlsxSource['worksheets'][number][] = [];
  let room = MAX_INDEXED;
  for (const sheet of pass.result()) {
    const rel = rels.byId(sheet.relId);
    if (rel === undefined || rel.external || !rel.type.endsWith('/worksheet')) continue;
    const path = opened.pkg.partKey(rels.pathOf(rel.target));
    const xml = path === undefined ? undefined : opened.pkg.partText(path);
    if (path !== undefined && xml !== undefined) {
      const source = indexCells(xml, room);
      room -= source.cellCount;
      worksheets.push({...source, name: sheet.name, path});
    }
  }
  return {files: opened.files, worksheets};
}

/** Index source locations without parsing strings, numbers or style records. */
export function indexWorksheetSource(xml: string): WorksheetSource {
  return indexCells(xml, MAX_INDEXED);
}

/** {@link indexWorksheetSource} for at most `room` cells, what is left of a workbook's bound. */
export function indexCells(xml: string, room: number): WorksheetSource {
  const rows = new Offsets();
  const cells = new Offsets();
  const rowCellStarts: number[] = [];
  const metadata: string[] = [];
  let dataStart = -1;
  let dataEnd = -1;
  let rowStart = -1;
  let rowName = '';
  let rowOpen = '';
  let keepRow = false;
  let row = 0;
  let column = 0;
  let rowCount = 0;
  let columnCount = 0;
  let cellCount = 0;
  let cellStart = -1;
  let keepCell = false;
  let cellOpenEnd = 0;
  let cellOpen = '';
  let rowCells: string[] = [];
  const completeRow = (end: number): void => {
    rows.push3(row, rowStart, end);
    if (keepRow || rowCells.length > 0) {
      metadata.push(rowOpen);
      for (const cell of rowCells) metadata.push(cell);
      metadata.push(`</${rowName}>`);
    }
    rowStart = -1;
    rowCells = [];
  };
  // Canonical cell bodies cannot contain literal '<' in text. Markup uses
  // the full scanner below; ordinary values can be skipped
  // in one jump without allocating events for every <v>/<is>/<t> descendant.
  const simpleCells = hasSimpleMarkup(xml);
  const formula = xml.includes(':f') ? /<(?:[^\s<>/:]+:)?f(?=[\s/>])/g : /<f(?=[\s/>])/g;
  let formulaAt = simpleCells ? (formula.exec(xml)?.index ?? -1) : -1;
  // The usual cell header needs only its address at indexing time. Styles and
  // values stay in the source, so do not allocate/normalize their attributes.
  // Metadata, alternate quoting/order, entities and other spellings continue
  // through the general scanner. The tag is read by character: a pattern makes
  // an array and a string for every cell of the sheet.
  //
  // Answers where the start tag at `lt` ends, having set `cellColumn`, or -1 if
  // it is not one of the usual form.
  let cellColumn = 0;
  const compactCell = (lt: number): number => {
    let at = lt + 2;
    cellColumn = column + 1;
    if (
      xml.charCodeAt(at) === SPACE &&
      xml.charCodeAt(at + 1) === 0x72 /* r */ &&
      xml.charCodeAt(at + 2) === EQUALS &&
      xml.charCodeAt(at + 3) === QUOTE
    ) {
      at += 4;
      const letters = at;
      cellColumn = 0;
      let code = xml.charCodeAt(at);
      for (; code >= 0x41 && code <= 0x5a; code = xml.charCodeAt(++at))
        cellColumn = cellColumn * 26 + code - 0x40;
      const digits = at;
      while (code >= 0x30 && code <= 0x39) code = xml.charCodeAt(++at);
      if (digits === letters || digits > letters + 3 || at === digits || code !== QUOTE) return -1;
      at++;
    }
    for (;;) {
      const code = xml.charCodeAt(at);
      if (code === GT) return at + 1;
      if (code === SLASH) return xml.charCodeAt(at + 1) === GT ? at + 2 : -1;
      if (code !== SPACE) return -1;
      const name = xml.charCodeAt(at + 1);
      if (name === GT || name === SLASH) {
        at++;
        continue;
      }
      if (
        (name !== 0x73 /* s */ && name !== 0x74) /* t */ ||
        xml.charCodeAt(at + 2) !== EQUALS ||
        xml.charCodeAt(at + 3) !== QUOTE
      )
        return -1;
      at += 4;
      for (let value = xml.charCodeAt(at); value !== QUOTE; value = xml.charCodeAt(++at))
        if (!(value !== 0x26 && value !== 0x3c && value !== GT)) return -1;
      at++;
    }
  };
  const completeCell = (end: number): void => {
    if (cellStart >= 0) cells.push3(column, cellStart, end);
    if (keepCell && cellStart >= 0) rowCells.push(cellOpen + xml.slice(cellOpenEnd, end));
    cellStart = -1;
  };
  for (let offset = 0; offset < xml.length;) {
    const lt = xml.indexOf('<', offset);
    if (lt < 0) break;
    if (simpleCells && rowStart >= 0 && xml.charCodeAt(lt + 1) === 0x63 /* c */) {
      const openEnd = compactCell(lt);
      let end = openEnd;
      let whole = openEnd > 0;
      if (whole && xml.charCodeAt(openEnd - 2) !== SLASH) {
        end = xml.indexOf('</c>', openEnd) + 4;
        if (end < 4) throw new XmlParseError('Unclosed worksheet source cell');
        while (formulaAt >= 0 && formulaAt < openEnd) formulaAt = formula.exec(xml)?.index ?? -1;
        if (formulaAt >= 0 && formulaAt < end) {
          // A formula stays in the metadata, for which a cell has to state its address.
          if (xml.charCodeAt(lt + 3) === 0x72 /* r */) rowCells.push(xml.slice(lt, end));
          else whole = false;
        }
      }
      if (whole) {
        if (cellColumn > MAX_COLUMN) throw new XmlParseError('Invalid worksheet source column');
        column = cellColumn;
        if (column > columnCount) columnCount = column;
        assertPlausible('cells', ++cellCount, lt, MIN_CELL, room);
        cells.push3(column, lt, end);
        offset = end;
        continue;
      }
    }
    const markup = markupAt(xml, lt);
    if (markup !== undefined) {
      offset = markup.next;
      continue;
    }
    const tag = tagAt(xml, lt);
    offset = tag.next;
    const local = localName(tag.name);
    if (local === 'sheetData') {
      if (tag.close) {
        dataEnd = lt;
        break;
      }
      if (tag.selfClosing) break;
      dataStart = offset;
      continue;
    }
    if (dataStart < 0) continue;
    if (local === 'row') {
      if (tag.close) {
        if (rowStart < 0) throw new XmlParseError('Worksheet row closes without an opening tag');
        completeRow(offset);
      } else {
        if (rowStart >= 0) throw new XmlParseError('Worksheet rows must not nest');
        const attrs = parseAttributes(tag.attrSource);
        const next = attrs.r === undefined ? row + 1 : Number(attrs.r);
        if (!Number.isInteger(next) || next < 1 || next > MAX_ROW || next <= row) {
          throw new XmlParseError('Worksheet source rows must have increasing valid row numbers');
        }
        row = next;
        rowCellStarts.push(cells.length / 3);
        rowCount = Math.max(rowCount, row);
        column = 0;
        rowStart = lt;
        rowName = tag.name;
        rowOpen =
          attrs.r === undefined
            ? `<${tag.name} r="${row}"${tag.attrSource}${tag.selfClosing ? '/>' : '>'}`
            : xml.slice(lt, offset);
        keepRow = Object.keys(attrs).some((key) => key !== 'r' && key !== 'spans');
        if (tag.selfClosing) {
          rows.push3(row, lt, offset);
          if (keepRow) metadata.push(rowOpen);
          rowStart = -1;
        }
      }
    } else if (rowStart >= 0 && local === 'c') {
      if (tag.close) {
        completeCell(offset);
      } else {
        const attrs = parseAttributes(tag.attrSource);
        const ref = attrs.r;
        if (ref === undefined) column += 1;
        else {
          column = 0;
          const upper = ref.toUpperCase();
          for (let i = 0; i < upper.length; i++) {
            const ch = upper.charCodeAt(i);
            if (ch < 65 || ch > 90) break;
            column = column * 26 + ch - 64;
          }
        }
        if (column < 1 || column > MAX_COLUMN)
          throw new XmlParseError('Invalid worksheet source column');
        columnCount = Math.max(columnCount, column);
        assertPlausible('cells', ++cellCount, lt, MIN_CELL, room);
        cellStart = tag.selfClosing ? -1 : lt;
        if (tag.selfClosing) cells.push3(column, lt, offset);
        cellOpenEnd = offset;
        cellOpen =
          ref === undefined
            ? `<${tag.name} r="${numberToColumn(column)}${row}"${tag.attrSource}${tag.selfClosing ? '/>' : '>'}`
            : xml.slice(lt, offset);
        // Cell metadata links images and rich values; consumers need those at open time.
        keepCell = attrs.vm !== undefined || attrs.cm !== undefined;
        if (tag.selfClosing && keepCell) rowCells.push(cellOpen);
        if (!tag.selfClosing && simpleCells) {
          const close = `</${tag.name}>`;
          const end = xml.indexOf(close, offset);
          if (end < 0) throw new XmlParseError('Unclosed worksheet source cell');
          while (formulaAt >= 0 && formulaAt < offset) formulaAt = formula.exec(xml)?.index ?? -1;
          if (formulaAt >= 0 && formulaAt < end) keepCell = true;
          offset = end + close.length;
          completeCell(offset);
        }
      }
    } else if (cellStart >= 0 && local === 'f' && !tag.close) keepCell = true;
  }
  if (rowStart >= 0 || (dataStart >= 0 && dataEnd < 0)) {
    throw new XmlParseError('Unclosed worksheet source sheetData');
  }
  return {
    xml,
    metadataXml:
      dataStart < 0 ? xml : xml.slice(0, dataStart) + metadata.join('') + xml.slice(dataEnd),
    rows: rows.result(),
    cells: cells.result(),
    rowCellStarts: Uint32Array.from([...rowCellStarts, cells.length / 3]),
    rowCount,
    columnCount,
    cellCount,
  };
}

/** Read one raw row, using its 1-based worksheet number; absent rows return undefined. */
export function worksheetSourceRow(source: WorksheetSource, row: number): string | undefined {
  const index = sourceRowIndex(source, row);
  return index < 0
    ? undefined
    : source.xml.slice(source.rows[index * 3 + 1], source.rows[index * 3 + 2]);
}

function sourceRowIndex(source: WorksheetSource, row: number): number {
  let low = 0;
  let high = source.rows.length / 3 - 1;
  while (low <= high) {
    const mid = (low + high) >>> 1;
    const number = source.rows[mid * 3];
    if (number === row) return mid;
    if (number !== undefined && number < row) low = mid + 1;
    else high = mid - 1;
  }
  return -1;
}

/** Read a raw cell by 1-based row and column without decoding its neighbours. */
export function worksheetSourceCell(
  source: WorksheetSource,
  row: number,
  column: number,
): string | undefined {
  const index = sourceRowIndex(source, row);
  if (index < 0) return undefined;
  const start = source.rowCellStarts[index] ?? 0;
  const end = source.rowCellStarts[index + 1] ?? start;
  for (let i = end - 1; i >= start; i--) {
    if (source.cells[i * 3] === column)
      return source.xml.slice(source.cells[i * 3 + 1], source.cells[i * 3 + 2]);
  }
  return undefined;
}
