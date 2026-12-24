// A single cell: a typed value at a fixed 1-based `(row, col)` position.
//
// Position is immutable and numeric: the corpus locks `col`/`row` as 1-based
// *numbers* (legacy shipped a type declaration calling them strings, which broke
// strict consumers). The value is the only mutable state here; assigning it routes
// through the value model so the cell's `type` is always consistent with what it holds.

import {assertColumnInBounds, assertRowInBounds, encodeAddress} from './address.ts';
import {COLUMN_FORMAT, NAMED_STYLE_ID, NUMFMT_SOURCE, PLAIN_FACETS} from './internal.ts';
import {
  type Alignment,
  assignContentFacets,
  assignStyleFacets,
  type Border,
  CELL_CONTENT_FACETS,
  type CellStyle,
  type Fill,
  type Font,
  type NumFmtSource,
  type PlainFacet,
  type Protection,
} from './style.ts';
import {
  type CellValue,
  cellValueToText,
  coerceCellValue,
  detectValueType,
  type RichTextRun,
  type ValueType,
} from './value.ts';
import type {CellModel} from './worksheet.ts';

/**
 * A single cell owns its value and every style facet outright. Each facet below (fill, number format,
 * font, border, alignment, protection, quote-prefix, and note) is held in the cell's own field and
 * *replaced* (never mutated in place) by its setter, so a facet set on one cell never aliases or bleeds
 * onto its row, column, or sheet siblings. Each facet's own doc covers only what is specific to it.
 */
export class Cell {
  /** 1-based row index. */
  readonly row: number;
  /** 1-based column index. */
  readonly col: number;

  #value: CellValue = null;
  #fill: Fill | undefined;
  #numFmt: string | undefined;
  #font: Font | undefined;
  #border: Border | undefined;
  #alignment: Alignment | undefined;
  #protection: Protection | undefined;
  #quotePrefix: boolean | undefined;
  #namedStyleId: number | undefined;
  #columnFormat: Readonly<CellStyle> | undefined;
  #plainFacets: readonly PlainFacet[] | undefined;
  #numFmtSource: NumFmtSource | undefined;
  #note: string | undefined;

  /** @throws RangeError unless both axes are integers within Excel's grid. */
  constructor(row: number, col: number) {
    assertRowInBounds(row);
    assertColumnInBounds(col);
    this.row = row;
    this.col = col;
  }

  /** Canonical A1 address of this cell (`"B3"`). */
  get address(): string {
    return encodeAddress(this.col, this.row);
  }

  /** The cell's value; `null` when empty. Assigning `undefined` clears it. */
  get value(): CellValue {
    return this.#value;
  }

  set value(value: CellValue | undefined) {
    this.#value = coerceCellValue(value);
  }

  /** The observable {@link ValueType} of the current value. */
  get type(): ValueType {
    return detectValueType(this.#value);
  }

  /**
   * The cell's value as plain text ({@link cellValueToText}), `""` when it is empty, so a reader
   * that only wants strings never has to narrow the value union itself.
   *
   * Read-only, because text is a *rendering* of the value and not a second place to store one:
   * writing `"3"` here could only mean the string `"3"`, which is exactly `value = '3'` and reads
   * nothing like it. The number format is not applied either: the style is not the cell's value,
   * so a currency cell's text carries no currency sign.
   */
  get text(): string {
    return cellValueToText(this.#value);
  }

  /**
   * Assign rich text whose runs **inherit this cell's font**, so a run needs to state only what it
   * changes: `setRichText([{text: 'Note:', font: {bold: true}}, {text: ' the rest'}])` keeps the
   * cell's typeface, size and colour throughout and bolds the first run.
   *
   * This exists because a run's format element does **not** inherit anything. A `<rPr>` is a
   * *complete* character format, and any facet it omits falls back to the workbook default font
   * ({@link Workbook.defaultFont}), not to the cell's. Verified against Excel: a cell set to
   * Courier New 16 whose first run carries only `<b/>` renders that run in the workbook default face
   * at the default size, bold, while the rest of the cell renders Courier New 16. So a run authored
   * as `{bold: true}` beside a styled cell silently loses the face, which is the format's rule rather
   * than a bug, and the reason this is a helper rather than a change to how runs are written.
   *
   * Composition is per facet: a facet the run names wins, one it omits comes from the cell. Assigning
   * `value` directly stays the bare path, for a caller who wants a run that deliberately falls back
   * to the workbook default.
   *
   * A cell that names no font of its own needs no composition: an omitted facet already falls back
   * to the workbook default, which is exactly what such a cell renders in, so the runs pass through
   * unchanged.
   */
  setRichText(runs: readonly RichTextRun[]): void {
    const base = this.#font;
    this.#value =
      base === undefined
        ? {richText: [...runs]}
        : {richText: runs.map((run) => ({...run, font: {...base, ...run.font}}))};
  }

  /**
   * The cell's full style (fill, number format, font, border, alignment, and protection) as one
   * {@link CellStyle}, for restyling a cell wholesale without importing {@link applyCellStyle}
   * separately (mirrors {@link Worksheet.model}'s getter/setter pair for the whole sheet). The
   * getter carries only the facets this cell has set (the same shape {@link cellToModel} emits);
   * the setter lays each facet `style` carries onto this cell and, like every per-facet setter, it
   * replaces that facet outright but leaves a facet `style` omits untouched, so `cell.style = {...}`
   * composes with prior per-facet sets rather than clearing them wholesale.
   */
  get style(): CellStyle {
    const style: CellStyle = {};
    assignStyleFacets(style, this);
    return style;
  }

  set style(style: Readonly<CellStyle>) {
    applyCellStyle(this, style);
  }

  /** The cell's background fill, or `undefined` when it has none. */
  get fill(): Fill | undefined {
    return this.#fill;
  }

  set fill(fill: Fill | undefined) {
    this.#fill = fill;
  }

  /**
   * The cell's number-format code (`"0.00%"`, a custom accounting format, …), or
   * `undefined` for the General format. Stored verbatim: the invariant form Excel
   * persists (`.` decimal, `,` grouping, `/` date separator) is neither localized
   * nor rewritten, so the code round-trips character-for-character. A cell that also carries
   * a column-level format keeps both, so overriding one facet never drops the other.
   */
  get numFmt(): string | undefined {
    return this.#numFmt;
  }

  set numFmt(numFmt: string | undefined) {
    this.#numFmt = numFmt;
  }

  /**
   * The cell's font (bold/italic/underline, size, colour, typeface) as a partial set
   * of the facets that differ from the default (only the facets actually set are carried,
   * exactly as OOXML stores them). `undefined` means the cell uses the workbook default font.
   */
  get font(): Font | undefined {
    return this.#font;
  }

  set font(font: Font | undefined) {
    this.#font = font;
  }

  /**
   * The cell's border (the line style and colour of each side), or `undefined` when the
   * cell has none. An absent edge within a border means that side is unbordered, so reading
   * a cell never fabricates a border it does not have.
   */
  get border(): Border | undefined {
    return this.#border;
  }

  set border(border: Border | undefined) {
    this.#border = border;
  }

  /**
   * The cell's alignment (how its content sits within the cell, plus the wrap/shrink flags),
   * or `undefined` when it uses the defaults. The boolean flags are off unless explicitly set,
   * so a cell that never enabled wrapping never reads back wrapped.
   */
  get alignment(): Alignment | undefined {
    return this.#alignment;
  }

  set alignment(alignment: Alignment | undefined) {
    this.#alignment = alignment;
  }

  /**
   * The cell's protection (its locked/hidden flags, enforced only once the sheet is protected),
   * or `undefined` when the cell carries neither. `locked` defaults to on in OOXML, so a cell
   * that never touched protection is implicitly locked and reads back as `undefined`, not as
   * `{locked: true}`; the flag only becomes explicit when a cell is unlocked.
   */
  get protection(): Protection | undefined {
    return this.#protection;
  }

  set protection(protection: Protection | undefined) {
    this.#protection = protection;
  }

  /**
   * The quote-prefix flag: when set, a spreadsheet stores the cell's content as literal text even
   * when it looks like a formula or number, and shows a leading apostrophe in the formula bar without
   * that apostrophe being part of the stored value. `undefined` (or `false`) when unset. It is a
   * cell-format flag, an attribute on the cell's `xf` record, so it composes independently of the
   * value.
   */
  get quotePrefix(): boolean | undefined {
    return this.#quotePrefix;
  }

  set quotePrefix(quotePrefix: boolean | undefined) {
    this.#quotePrefix = quotePrefix;
  }

  /**
   * The index of the named cell style this cell links to (its OOXML `xfId`), or `undefined` when the
   * cell references no named style beyond the default. The cell inherits any facet its own direct
   * format leaves unset from that named style; the reader resolves the effective look onto the cell's
   * own facets, and this link is preserved so a round-trip keeps the cell tied to its named style
   * rather than flattening it away.
   *
   * Codec-only: an index is meaningful only against the workbook's `namedStyles` table as the reader
   * built it, and a value naming no entry leaves the cell pointing at nothing. Authors set the facets
   * they want directly.
   */
  get [NAMED_STYLE_ID](): number | undefined {
    return this.#namedStyleId;
  }

  set [NAMED_STYLE_ID](namedStyleId: number | undefined) {
    this.#namedStyleId = namedStyleId;
  }

  /** The format of its column that this cell was read as doing without. See {@link COLUMN_FORMAT}. */
  get [COLUMN_FORMAT](): Readonly<CellStyle> | undefined {
    return this.#columnFormat;
  }

  set [COLUMN_FORMAT](format: Readonly<CellStyle> | undefined) {
    this.#columnFormat = format;
  }

  /** What of its named style this cell sets back to none. See {@link PLAIN_FACETS}. */
  get [PLAIN_FACETS](): readonly PlainFacet[] | undefined {
    return this.#plainFacets;
  }

  set [PLAIN_FACETS](facets: readonly PlainFacet[] | undefined) {
    this.#plainFacets = facets;
  }

  /** How the file this cell was read from spelled its number format. See {@link NUMFMT_SOURCE}. */
  get [NUMFMT_SOURCE](): NumFmtSource | undefined {
    return this.#numFmtSource;
  }

  set [NUMFMT_SOURCE](source: NumFmtSource | undefined) {
    this.#numFmtSource = source;
  }

  /**
   * The cell's note (comment) as plain text, or `undefined` when it carries none. A note is
   * metadata anchored to the cell, independent of its value: a cell can hold a note while empty,
   * and clearing the value leaves the note intact. A structural edit that shifts the cell carries the
   * note along to its new position.
   */
  get note(): string | undefined {
    return this.#note;
  }

  set note(note: string | undefined) {
    this.#note = note;
  }
}

/**
 * Whether a cell carries formatting of its own: any {@link CellContent} facet, which is the six shared
 * style facets plus the quote-prefix flag and the link to a named style. Driven by
 * {@link CELL_CONTENT_FACETS}, so a facet added to the tuple reaches every "is this cell blank"
 * decision without anyone remembering to widen a literal.
 *
 * Row- and column-inherited formatting is not the cell's own and does not count. Neither does a
 * note: it lives in the comments part, not the cell's `<c>` element, so a writer deciding whether an
 * empty cell needs serialising asks exactly this. A caller asking whether the cell is *used* wants
 * {@link cellCarriesContent}, which is this plus the value and the note.
 */
export function cellHasOwnStyle(cell: Cell): boolean {
  return CELL_CONTENT_FACETS.some((facet) => cell[facet] !== undefined);
}

/**
 * Whether a cell carries anything at all: a value, formatting of its own, or a note. This is the
 * used-range test, the "carrying anything (data or its own formatting)" that `rowCount` and
 * `columnCount` promise, and it is deliberately wider than "holds a value": someone who pre-formats
 * an empty band has
 * laid claim to those cells, and an append that treats them as free ground writes over the layout
 * they just built; someone who notes an empty cell has put content in it by the note's own
 * definition.
 *
 * A cell merely materialised by `getCell` and then left alone carries nothing, which is what keeps
 * reading a far address from growing the sheet.
 */
export function cellCarriesContent(cell: Cell): boolean {
  return cell.value !== null || cell.note !== undefined || cellHasOwnStyle(cell);
}

// Lay each present style facet of `style` onto `cell`, leaving facets it omits untouched. A {@link Cell}
// exposes every facet as a setter of its declared type, so it *is* a mutable {@link CellStyle} target and
// the shared {@link assignStyleFacets} loop drives it: the facet list lives only on {@link CellStyle}, and
// no apply path can forget a facet without a compile error there. Facet objects are assigned by reference,
// safe under the copy-on-write style model (setters replace, never mutate in place). This is the named
// entry point for the many paths that style a cell (a table column's format, a resolved read xf, a model
// assignment), so their call sites read as intent, not as a raw record copy.
export function applyCellStyle(cell: Cell, style: Readonly<CellStyle>): void {
  assignStyleFacets(cell, style);
}

// Copy a cell's value and every style facet onto a target cell. The source is a {@link CellModel},
// which a live {@link Cell} structurally satisfies, so this one function serves both directions that
// load content into a cell: a structural edit shifting a cell to fresh coordinates (`Cell` fixes its
// `(row, col)` at construction, so the shifted cell is a new cell carrying the original's content) and
// assigning a {@link WorksheetModel} onto a sheet. Position is never copied: the target keeps its own
// `(row, col)`. The formatting goes through {@link assignContentFacets} (targets are always fresh
// cells, so its skip-if-absent is equivalent to a full copy here). Paired with {@link cellToModel}
// (the read direction); a facet one emits and the other omits would silently drop on a model
// round-trip, the historical merge-loss failure the CellContent tuple now guards by type.
export function copyCellContent(source: CellModel, target: Cell): void {
  target.value = source.value;
  assignContentFacets(target, source);
  target.note = source.note;
}

// Snapshot a cell's position and content as a {@link CellModel}: the read direction paired with
// {@link copyCellContent}'s write. The formatting flows through the same {@link assignContentFacets}
// loop as every other copy (a {@link Cell} is structurally a {@link CellContent} source), so this
// direction emits exactly the facets the apply direction consumes: a `dst.model = src.model` round-trip
// carries every one, and a facet added to {@link CellContent} propagates here without a hand edit.
// Facets the cell does not carry are left off the model rather than pinned to `undefined`; no consumer
// distinguishes the two.
export function cellToModel(cell: Cell): CellModel {
  const model: CellModel = {
    row: cell.row,
    col: cell.col,
    value: cell.value,
    note: cell.note,
  };
  assignContentFacets(model, cell);
  return model;
}
