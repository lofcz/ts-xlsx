// The resolved cell-format table both codecs read into: what an xf *is* once its id-indirection is
// flattened, which of the two number-format tables an id resolves against, and what applying an xf to
// a cell means.
//
// None of that is a property of how the style table is spelled, since `xl/styles.xml` and
// `xl/styles.bin` state the same model, so it is stated once here, above both codecs. The
// XML parsing lives in `../xlsx/read-styles.ts`, the record parsing in `../xlsb/read-styles.ts`, and
// each hands back the same {@link StyleTable}.

import {applyCellStyle, type Cell} from '../../core/cell.ts';
import {COLUMN_FORMAT, NAMED_STYLE_ID, NUMFMT_SOURCE, PLAIN_FACETS} from '../../core/internal.ts';
import {
  type Border,
  type CellStyle,
  type Fill,
  type Font,
  type NumFmtSource,
  type PlainFacet,
  type Protection,
  assignStyleFacets,
  CELL_STYLE_FACETS,
} from '../../core/style.ts';
import type {NamedCellStyle, TableStyleTable} from '../../core/workbook-styles.ts';

/**
 * What an xf resolves to: the {@link CellStyle} facet tuple, plus the two flags an xf carries that
 * are not facets. Absent facets stay undefined, matching the contract that an unset facet is simply
 * not present on the reconstructed cell.
 *
 * It *derives* the facets rather than listing them, so a seventh facet added to `CellStyle` reaches
 * every codec the moment it joins. Re-declaring them here, the shape this replaced, meant a new
 * facet silently stopped at the model and never appeared in a file we read back.
 *
 * Read-only throughout: an xf is a resolved snapshot, assembled once and then only consulted. Both
 * readers already build theirs through an explicitly-mutable draft
 * (`{-readonly [K in keyof XfStyle]?: …}`), so the constraint costs nothing and stops a consumer
 * editing a table entry that other cells share.
 */
export interface XfStyle extends Readonly<CellStyle> {
  readonly quotePrefix?: boolean;
  /** The `xfId` link into the named-style layer (`cellStyleXfs`); absent for the Normal default (0). */
  readonly xfId?: number;
  [NUMFMT_SOURCE]?: NumFmtSource | undefined;
  /** The facets the format sets back to none where its named style has one. */
  readonly plain?: readonly PlainFacet[];
}

/**
 * A `cellXfs` entry before its named style is merged in. A facet it leaves out and one it sets to none
 * both have no value here, so `plain` names the second kind: a cell set back to General in a percent style
 * is not a percentage.
 */
export interface DirectXf extends Omit<XfStyle, 'plain'> {
  readonly plain?: readonly ('numFmt' | PlainFacet)[];
}

/** The parsed style table: the cell formats a cell/row/column `s` indexes, plus the named cell-style
 * layer a cell's `xfId` links into. Each cellXfs entry is already merged with its named style, so a
 * cell reading its `s` sees the effective facets; the `xfId` link is carried through for re-write. */
export interface StyleTable {
  readonly cellXfs: ReadonlyArray<XfStyle>;
  readonly namedStyles: ReadonlyArray<NamedCellStyle>;
  /**
   * Font id 0: the workbook's declared default font, the face every cell naming no font renders in.
   * Kept separately from the fonts it was flattened onto because it is workbook-level state, not a
   * cell format: a re-write must emit *this* face as font 0 rather than an assumed Calibri, or every
   * empty cell changes face and every character-unit column width changes meaning. Absent when the
   * file declares no font table.
   */
  readonly defaultFont?: Font;

  /**
   * The stylesheet's preserved sub-tables, captured verbatim in the same scan that read the xfs: the
   * differential styles a conditional format's `dxfId` indexes, a custom indexed palette, the
   * author's recent-colour swatches, and the custom table-style definitions.
   *
   * They ride here rather than being extracted separately because they come out of the same part,
   * and the reader that wanted them four more times over that part is what this replaced. Each is
   * raw source text: re-parsing and re-serialising is exactly what would cost a foreign `<dxf>` its
   * number format on a round trip.
   */
  readonly preserved: PreservedStyleTables;
}

/** The stylesheet content the model does not interpret and re-emits byte for byte. */
export interface PreservedStyleTables {
  readonly dxfs: readonly string[];
  readonly indexedColors: readonly string[];
  readonly mruColors: readonly string[];
  readonly tableStyles: TableStyleTable;
  /** The part's `<extLst>` entries: slicer and timeline styles, each with its own formats inside. */
  readonly extensions: readonly string[];
}

/** The preserved sub-tables of a stylesheet that carries none: a package with no `styles.xml`, and
 * the BIFF12 stylesheet, whose binary records hold no verbatim XML there would be anything to keep. */
export const NO_PRESERVED_STYLE_TABLES: PreservedStyleTables = {
  dxfs: [],
  indexedColors: [],
  mruColors: [],
  tableStyles: {styles: []},
  extensions: [],
};

/** The xf layer of a stylesheet: what {@link resolveStyleTable} assembles out of the format tables,
 * before the verbatim sub-tables that ride alongside it in a {@link StyleTable}. */
export type ResolvedXfTables = Omit<StyleTable, 'preserved'>;

// ECMA-376 reserves numFmt ids below 164 for formats every consumer knows implicitly, so a
// foreign file may name one with no <numFmt> entry. This maps the standard ids to their
// codes; id 0 (General) and any unknown id resolve to no format. The writer names a format of
// the table by its id too: Excel shows ids 14, 22, 27 to 36 and 50 to 58 by the reader's regional settings,
// which a custom entry spelling out the same code would take away.
const BUILTIN_NUMFMTS: ReadonlyMap<number, string> = new Map([
  [1, '0'],
  [2, '0.00'],
  [3, '#,##0'],
  [4, '#,##0.00'],
  [9, '0%'],
  [10, '0.00%'],
  [11, '0.00E+00'],
  [12, '# ?/?'],
  [13, '# ??/??'],
  [14, 'mm-dd-yy'],
  [15, 'd-mmm-yy'],
  [16, 'd-mmm'],
  [17, 'mmm-yy'],
  [18, 'h:mm AM/PM'],
  [19, 'h:mm:ss AM/PM'],
  [20, 'h:mm'],
  [21, 'h:mm:ss'],
  [22, 'm/d/yy h:mm'],
  [37, '#,##0 ;(#,##0)'],
  [38, '#,##0 ;[Red](#,##0)'],
  [39, '#,##0.00;(#,##0.00)'],
  [40, '#,##0.00;[Red](#,##0.00)'],
  [45, 'mm:ss'],
  [46, '[h]:mm:ss'],
  [47, 'mmss.0'],
  [48, '##0.0E+0'],
  [49, '@'],
  // Ids 27..36 and 50..58 are reserved for locale-specific built-in East Asian date/time formats;
  // a file authored in a CJK locale styles date cells with them and, being built-ins, emits no
  // <numFmt>. The exact code is locale-defined (these are the representative Excel forms) but what
  // matters for reading is that each resolves to a non-empty date/time code so the serial reads as a
  // date rather than a bare number.
  [27, '[$-404]e/m/d'],
  [28, '[$-404]e"年"m"月"d"日"'],
  [29, '[$-404]e"年"m"月"d"日"'],
  [30, '[$-404]m/d/yy'],
  [31, '[$-404]yyyy"年"m"月"d"日"'],
  [32, '[$-404]h"時"mm"分"'],
  [33, '[$-404]h"時"mm"分"ss"秒"'],
  [34, '上午/下午h"時"mm"分"'],
  [35, '上午/下午h"時"mm"分"ss"秒"'],
  [36, '[$-404]e/m/d'],
  [50, '[$-404]e/m/d'],
  [51, '[$-404]e"年"m"月"d"日"'],
  [52, '[$-404]yyyy"年"m"月"'],
  [53, '[$-404]m"月"d"日"'],
  [54, '[$-404]e"年"m"月"d"日"'],
  [55, '上午/下午h"時"mm"分"'],
  [56, '上午/下午h"時"mm"分"ss"秒"'],
  [57, '[$-404]yyyy"年"m"月"'],
  [58, '[$-404]m"月"d"日"'],
]);

/**
 * The format code a number-format id denotes: the file's own `<numFmt>`/`BrtFmt` declaration if it
 * has one, else the built-in Excel defines for that id. Id 0 is General, the absence of a format,
 * and resolves to nothing so an ordinary cell carries no `numFmt`.
 */
export function numFmtCodeFor(id: number, custom: ReadonlyMap<number, string>): string | undefined {
  if (id === 0) return undefined;
  return custom.get(id) ?? BUILTIN_NUMFMTS.get(id);
}

// The id each built-in code is written with. Several of the locale's ids share a code; the first stands for
// a code nobody read from a file.
const BUILTIN_NUMFMT_IDS = new Map([...BUILTIN_NUMFMTS].reverse().map(([id, code]) => [code, id]));

/** The built-in id of a format code, or undefined for a code that needs an entry of its own. */
export function builtinNumFmtId(code: string): number | undefined {
  return BUILTIN_NUMFMT_IDS.get(code);
}

/**
 * How a file spelled the number format an id denotes, where its code alone would be written otherwise: a
 * custom entry with the code of a built-in format, or one of several built-in ids sharing a code.
 */
export function numFmtSourceFor(
  id: number,
  custom: ReadonlyMap<number, string>,
): NumFmtSource | undefined {
  const code = numFmtCodeFor(id, custom);
  if (code === undefined) return undefined;
  const own = code === BUILTIN_NUMFMTS.get(id) ? id : undefined;
  return own === builtinNumFmtId(code) ? undefined : {code, id: own};
}

/**
 * Apply a resolved xf's non-value facets to a cell: the six {@link CellStyle} facets through the
 * shared {@link applyCellStyle}, plus the two links that live on the xf itself rather than in the
 * facet tuple (`quotePrefix`, and the `xfId` pointer into the named-style layer).
 *
 * Shared by every path that commits a cell: the XML reader's ordinary and shared-formula-clone paths,
 * and the BIFF12 reader, so a styled cell keeps its look regardless of which serialisation it came
 * from, and the two cannot drift on what "applying a style" means.
 */
export function applyXfToCell(cell: Cell, style: XfStyle | undefined, column?: XfStyle): void {
  if (column !== undefined && column !== style && lacksFacetOf(style, column))
    cell[COLUMN_FORMAT] = column;
  if (style === undefined) return;
  applyCellStyle(cell, style);
  if (style.quotePrefix !== undefined) cell.quotePrefix = style.quotePrefix;
  if (style.xfId !== undefined) cell[NAMED_STYLE_ID] = style.xfId;
  if (style.plain !== undefined) cell[PLAIN_FACETS] = style.plain;
}

/** Whether `column` has a facet that `style`, a format stated whole, does without. */
export function lacksFacetOf(
  style: Readonly<CellStyle> | undefined,
  column: Readonly<CellStyle>,
): boolean {
  return CELL_STYLE_FACETS.some(
    (facet) => column[facet] !== undefined && style?.[facet] === undefined,
  );
}

/**
 * A cell's protection facets from the two flags either serialisation states, keeping only what
 * carries information.
 *
 * `locked` defaults to TRUE in OOXML, so an explicitly *unlocked* cell is the state worth recording
 * and a locked one merely restates the default; `hidden` defaults to false, so only a set flag does.
 * An xf that states neither yields no protection at all rather than an empty object, which is what
 * keeps the two readings of one workbook identical.
 *
 * Here rather than once per codec because that is exactly what it was: `parseProtection` in the XML
 * reader and `readProtection` in the binary one, two spellings of two default rules, agreeing by
 * review. The inputs differ (an attribute is tri-state, a bit is not) and the rule does not, so the
 * codecs keep the parsing and share the rule.
 *
 * @param locked - the `locked` attribute's tri-state reading, or the bit's boolean; `undefined` where
 *   the file states nothing.
 */
export function protectionFrom(flags: {
  readonly locked?: boolean | undefined;
  readonly hidden?: boolean | undefined;
}): Protection | undefined {
  const out: {-readonly [K in keyof Protection]?: Protection[K]} = {};
  if (flags.locked === false) out.locked = false;
  if (flags.hidden === true) out.hidden = true;
  return Object.keys(out).length > 0 ? out : undefined;
}

/**
 * A `<cellStyle>` / `BrtStyle` label: the name and builtinId that title one `cellStyleXfs` entry,
 * keyed to that entry's index.
 */
export interface StyleLabel {
  readonly xfId: number;
  readonly name?: string;
  readonly builtinId?: number;
}

/** The sub-tables an xf resolves its facet ids against, in whichever spelling the codec parsed them. */
export interface XfDeps {
  readonly fonts: ReadonlyArray<Font | undefined>;
  readonly fills: ReadonlyArray<Fill | undefined>;
  readonly borders: ReadonlyArray<Border | undefined>;
  readonly numFmtCodes: ReadonlyMap<number, string>;
}

// What a named style itself sets to none says nothing of the cells linked to it.
function omitPlain({plain: _plain, ...facets}: DirectXf): XfStyle {
  return facets;
}

/**
 * Turn the four tables a style-sheet parse yields into the {@link StyleTable} both codecs hand back:
 * layer each direct xf over the named style it links to, title the named layer with its labels, and
 * carry font 0 out as the workbook default.
 *
 * A facet the direct xf sets wins; one it leaves unset falls through to the named base; and the
 * `xfId` link is carried through so a re-write keeps it. None of that depends on whether the tables
 * were parsed out of `xl/styles.xml` or `xl/styles.bin`, which is the point of stating it once: the
 * two readers used to hold a copy each, cross-referenced by a comment saying they agreed.
 */
export function resolveStyleTable(tables: {
  readonly directXfs: ReadonlyArray<DirectXf>;
  readonly namedXfs: ReadonlyArray<DirectXf>;
  readonly labels: ReadonlyArray<StyleLabel>;
  readonly fonts: ReadonlyArray<Font | undefined>;
}): ResolvedXfTables {
  const {directXfs, namedXfs, labels, fonts} = tables;

  // A draft xf only holds keys for facets it actually set, so the spread merge takes the named base
  // and lets the direct entry override exactly what it names.
  const cellXfs: XfStyle[] = directXfs.map(({plain, ...xf}) => {
    const named = xf.xfId === undefined ? undefined : namedXfs[xf.xfId];
    if (named === undefined) return xf;
    const base: {-readonly [K in keyof XfStyle]?: XfStyle[K]} = omitPlain(named);
    if (xf.numFmt !== undefined) delete base[NUMFMT_SOURCE];
    const kept: PlainFacet[] = [];
    for (const facet of plain ?? []) {
      if (facet !== 'numFmt' && base[facet] !== undefined) kept.push(facet);
      delete base[facet];
    }
    return {...base, ...xf, ...(kept.length === 0 ? {} : {plain: kept})};
  });

  // A label's xfId is its cellStyleXfs index, so keying the labels by it puts that fact in the code
  // rather than in a comment above a linear scan. First label wins, which is what scanning resolved
  // to as well: a foreign file may name the same xfId twice, and neither reading is more right.
  const labelsByXfId = new Map<number, StyleLabel>();
  for (const label of labels) {
    if (!labelsByXfId.has(label.xfId)) labelsByXfId.set(label.xfId, label);
  }

  const namedStyles: NamedCellStyle[] = namedXfs.map((xf, index) => {
    const label = labelsByXfId.get(index);
    const style: {-readonly [K in keyof NamedCellStyle]?: NamedCellStyle[K]} = {};
    assignStyleFacets(style, xf);
    if (label?.name !== undefined) style.name = label.name;
    if (label?.builtinId !== undefined) style.builtinId = label.builtinId;
    return style;
  });

  // Font 0 is the workbook's declared default, so it is carried out whole as well as flattened onto
  // the xfs that name it. See {@link StyleTable.defaultFont}.
  const defaultFont = fonts[0];
  return defaultFont === undefined ? {cellXfs, namedStyles} : {cellXfs, namedStyles, defaultFont};
}
