// The worksheet and workbook markup an edit merge carries from the source package to the merged one.
//
// The model holds what an author can set, and the writer spells that out afresh: a sheet's default row
// height, the zoom of its view, the second pane's selection, a printer resolution or a column's
// "best fit" flag have no place in it. A plain read and write may lose them; a merge may not, because the
// editor never touched them. So a merge reads its three packages with their markup beside the model
// ({@link PackageMarkup}), decides element by element what the editor changed, and hands the writer the
// elements to put in place of its own ({@link SheetMarkupEdit}).

import {modelEqual} from '../../core/model-patch.ts';
import type {PreservedPart} from '../../core/preserved.ts';
import type {Worksheet} from '../../core/worksheet.ts';
import {numFinite, numInteger} from '../../xml/xml-attrs.ts';
import {mergeXml} from '../../xml/xml-merge.ts';
import {tagRanges} from '../../xml/xml-read.ts';
import {boolStrict, localName, parseAttributes} from '../../xml/xml-scan.ts';
import {xmlChild, xmlChildren, xmlSerialize, xmlTree, type XmlNode} from '../../xml/xml-tree.ts';
import {textAttr} from '../../xml/xml.ts';
import {RELATIONSHIPS_NS} from '../opc/namespaces.ts';
import type {XfStyle} from '../style/xf-style.ts';
import type {SharedString} from './cell-value.ts';
import {CF_EXT_URI, DATA_VALIDATION_EXT_URI, SPREADSHEETML_NS} from './namespaces.ts';
import {SHEET_CHILD_ORDER} from './preserved-xml.ts';
import {sharedStringXml} from './shared-strings.ts';
import {SPARKLINE_URI} from './sparklines.ts';
import {transitionalPart} from './strict-parts.ts';

/** What a `<row>` states beyond the row's model: a format of its own, and a height Excel worked out. */
export interface RowMarkup {
  readonly height?: string | undefined;
  readonly customHeight?: string | undefined;
  readonly thickTop?: string | undefined;
  readonly thickBot?: string | undefined;
  /** The row's own format, which its blank cells show, resolved so a write can intern it afresh. */
  readonly style?: XfStyle | undefined;
}

/** A table part whole, with the parts it reaches: a query table and its connection's definition. */
export interface TableMarkup {
  readonly xml: string;
  readonly id: number;
  readonly relationships: readonly {
    readonly id: string;
    readonly type: string;
    readonly entryPath: string;
    readonly parts: readonly PreservedPart[];
  }[];
}

/** The elements of one sheet part, each under its local name; an owned extension under its GUID. */
export interface SheetMarkup {
  readonly elements: ReadonlyMap<string, readonly XmlNode[]>;
  /** The prefixes the sheet's root declares, with what each is bound to. */
  readonly namespaces: ReadonlyMap<string, string>;
  readonly rows: ReadonlyMap<number, RowMarkup>;
  /** The sheet's table parts, by the table's name in lower case. */
  readonly tables: ReadonlyMap<string, TableMarkup>;
  /** The sheet's comments part, for a merge that leaves its notes alone. */
  readonly comments?: string | undefined;
}

/** What a read keeps of a package beside its model, filled by the reader when it is given one. */
export interface PackageMarkup {
  readonly sheets: Map<Worksheet, SheetMarkup>;
  readonly sheetIds: Map<Worksheet, number>;
  bookViews?: XmlNode | undefined;
  /** The pooled strings with readings, by what the writer renders their text to. */
  strings?: ReadonlyMap<string, string> | undefined;
  /**
   * Keep every drawing whole rather than reading its pictures into the model, which holds a picture's
   * place, crop and link but not its border or effects.
   */
  readonly keepDrawings: boolean;
}

export function packageMarkup(keepDrawings = false): PackageMarkup {
  return {sheets: new Map(), sheetIds: new Map(), keepDrawings};
}

/** What the writer puts in place of the elements it generates for one sheet. */
export interface SheetMarkupEdit {
  /** Elements by local name or extension GUID; an empty list removes the generated ones. */
  readonly elements: ReadonlyMap<string, readonly XmlNode[]>;
  /** The source's column spans, for the two flags the model does not hold. */
  readonly columns?: XmlNode | undefined;
  /** The text each link shows, by the cells it covers. */
  readonly linkDisplays: ReadonlyMap<string, string>;
  readonly rows: ReadonlyMap<number, RowMarkup>;
  /** The source's table parts to write as they are, by the table's name in lower case. */
  readonly tables: ReadonlyMap<string, TableMarkup>;
  /** The source's comments part, when the notes and conversations it holds were left alone. */
  readonly comments?: string | undefined;
}

/** The merged markup of a whole package, as the writer takes it. */
export interface PackageMarkupEdit {
  readonly sheets: ReadonlyMap<Worksheet, SheetMarkupEdit>;
  readonly sheetIds: ReadonlyMap<Worksheet, number>;
  readonly bookViews?: XmlNode | undefined;
  readonly strings?: ReadonlyMap<string, string> | undefined;
}

// The elements a sheet holds at most once and the writer spells from the model, with their children in
// schema order. A view is not here: its panes and selections are merged by what they name.
const SINGLETONS: ReadonlyMap<string, readonly string[]> = new Map([
  ['sheetPr', ['tabColor', 'outlinePr', 'pageSetUpPr']],
  ['sheetFormatPr', []],
  ['sheetProtection', []],
  ['printOptions', []],
  ['pageMargins', []],
  ['pageSetup', []],
  [
    'headerFooter',
    ['oddHeader', 'oddFooter', 'evenHeader', 'evenFooter', 'firstHeader', 'firstFooter'],
  ],
]);

const transitional = (xml: string): string =>
  new TextDecoder().decode(transitionalPart(new TextEncoder().encode(xml), 'application/xml'));

const extensionKey = (uri: string): string => uri.toUpperCase();
const SPARKLINES = extensionKey(SPARKLINE_URI);

// Lists the model rebuilds whole. A list whose two halves cite each other, a conditional format and its
// x14 extension, is kept or rebuilt as one.
const LISTS: readonly (readonly string[])[] = [
  ['conditionalFormatting', extensionKey(CF_EXT_URI)],
  ['dataValidations', extensionKey(DATA_VALIDATION_EXT_URI)],
  [SPARKLINES],
];

const CAPTURED: ReadonlySet<string> = new Set([
  ...SINGLETONS.keys(),
  ...LISTS.flat(),
  'sheetViews',
  'cols',
  'autoFilter',
  'hyperlinks',
  'extLst',
]);

// Beside the singletons, what holds no index into the workbook's own tables.
const CARRIED = ['sheetViews', 'cols', 'hyperlinks', SPARKLINES];

const VIEW_CHILDREN = ['pane', 'selection', 'pivotSelection', 'extLst'];

interface ChildRange {
  readonly name: string;
  readonly start: number;
  readonly end: number;
}

// The direct children of a part's root, in one scan: a sheet part is the largest in a package, and a
// lookup per element would walk its whole grid each time.
function childRanges(
  xml: string,
  onRow?: (attrs: Readonly<Record<string, string>>) => void,
): {
  readonly root: string;
  readonly attrs: Readonly<Record<string, string>>;
  readonly contentEnd: number;
  readonly children: readonly ChildRange[];
} {
  const children: ChildRange[] = [];
  let depth = 0,
    start = 0,
    contentEnd = xml.length,
    root = '',
    attrs: Readonly<Record<string, string>> = {};
  for (const tag of tagRanges(xml)) {
    if (tag.close) depth--;
    if (depth === 0) {
      if (tag.close) contentEnd = tag.start;
      else {
        root = localName(tag.name);
        attrs = tag.attrs;
      }
    } else if (depth === 1) {
      if (!tag.close) start = tag.start;
      if (tag.close || tag.selfClosing)
        children.push({name: localName(tag.name), start, end: tag.end});
    }
    if (depth === 2 && !tag.close && onRow !== undefined && localName(tag.name) === 'row')
      onRow(tag.attrs);
    if (!tag.close && !tag.selfClosing) depth++;
  }
  return {root, attrs, contentEnd, children};
}

const namespacesOf = (attrs: Readonly<Record<string, string>>): Map<string, string> =>
  new Map(
    Object.entries(attrs).flatMap(([key, value]): [string, string][] =>
      key.startsWith('xmlns:') ? [[key.slice('xmlns:'.length), value]] : [],
    ),
  );

/** Spelled as the writer spells it: the main namespace unprefixed, a relationship id left to it. */
function normalized(node: XmlNode, namespaces: ReadonlyMap<string, string>): XmlNode {
  const colon = node.name.indexOf(':');
  const prefix = colon < 0 ? undefined : node.name.slice(0, colon);
  const attrs: Record<string, string> = {};
  for (const [key, value] of Object.entries(node.attrs)) {
    const at = key.indexOf(':');
    const bound = at < 0 ? undefined : namespaces.get(key.slice(0, at));
    if (key === 'xmlns') continue;
    if (bound !== RELATIONSHIPS_NS) attrs[key] = value;
    // The one id in here the writer does not supply: which of the sheet's pivot tables is selected.
    else if (localName(node.name) === 'pivotSelection') attrs['r:id'] = value;
  }
  return {
    name:
      prefix !== undefined && namespaces.get(prefix) === SPREADSHEETML_NS
        ? node.name.slice(colon + 1)
        : node.name,
    attrs,
    children: node.children.map((child) =>
      typeof child === 'string' ? child : normalized(child, namespaces),
    ),
  };
}

function prefixesIn(node: XmlNode, into: Set<string>): Set<string> {
  for (const name of [node.name, ...Object.keys(node.attrs)]) {
    const colon = name.indexOf(':');
    if (colon > 0) into.add(name.slice(0, colon));
  }
  for (const child of xmlChildren(node)) prefixesIn(child, into);
  return into;
}

// An extension's prefixes are usually declared on the part's root, so it takes them along.
function selfContained(node: XmlNode, namespaces: ReadonlyMap<string, string>): XmlNode {
  const attrs = {...node.attrs};
  for (const prefix of prefixesIn(node, new Set())) {
    const uri = namespaces.get(prefix);
    if (uri !== undefined && attrs[`xmlns:${prefix}`] === undefined) attrs[`xmlns:${prefix}`] = uri;
  }
  return {...node, attrs};
}

/**
 * The entries of the string pool that hold more than their text: the readings Excel keeps beside Japanese
 * text, and how it shows them. The model has the text alone.
 */
export function capturePhonetics(
  source: string,
  strings: readonly SharedString[],
): ReadonlyMap<string, string> {
  const phonetics = new Map<string, string>();
  if (!/<(?:[\w.-]+:)?(?:rPh|phoneticPr)\b/.test(source)) return phonetics;
  const xml = transitional(source);
  const {attrs, children} = childRanges(xml);
  const namespaces = namespacesOf(attrs);
  children
    .filter(({name}) => name === 'si')
    .forEach(({start, end}, index) => {
      const text = xml.slice(start, end),
        value = strings[index];
      if (value === undefined || !/<(?:[\w.-]+:)?(?:rPh|phoneticPr)\b/.test(text)) return;
      const entry = normalized(xmlTree(text), namespaces);
      // The font of the readings is named by its place in the source's font table. The written one keeps
      // only the default font in its place.
      for (const properties of xmlChildren(entry, 'phoneticPr')) properties.attrs.fontId = '0';
      const key = sharedStringXml(value);
      // One text may be pooled twice, with readings and without: the readings are what would be lost.
      const known = phonetics.get(key);
      if (known === undefined || !known.includes('<rPh'))
        phonetics.set(
          key,
          xmlChildren(entry)
            .map((child) => xmlSerialize(child))
            .join(''),
        );
    });
  return phonetics;
}

/** The markup of one sheet part, with the comments part that belongs to it. */
export function captureSheetMarkup(
  source: string,
  xfStyles: readonly XfStyle[],
  parts: {
    readonly comments: string | undefined;
    readonly tables: ReadonlyMap<string, TableMarkup>;
  },
): SheetMarkup {
  const xml = transitional(source);
  const rows = new Map<number, RowMarkup>();
  const {attrs, children} = childRanges(xml, (row) => {
    const number = numInteger(row.r, 1);
    if (number === undefined) return;
    const style = boolStrict(row.customFormat) ? xfStyles[numInteger(row.s, 0) ?? -1] : undefined;
    const automatic = row.ht !== undefined && !boolStrict(row.customHeight);
    if (style === undefined && !automatic && !row.thickTop && !row.thickBot) return;
    rows.set(number, {
      height: row.ht,
      customHeight: row.customHeight,
      thickTop: row.thickTop,
      thickBot: row.thickBot,
      style,
    });
  });
  const namespaces = namespacesOf(attrs);
  const elements = new Map<string, XmlNode[]>();
  const add = (key: string, node: XmlNode): void => {
    const known = elements.get(key);
    if (known === undefined) elements.set(key, [node]);
    else known.push(node);
  };
  for (const {name, start, end} of children) {
    if (!CAPTURED.has(name)) continue;
    const node = normalized(xmlTree(xml.slice(start, end)), namespaces);
    if (name !== 'extLst') add(name, node);
    else
      for (const ext of xmlChildren(node, 'ext')) {
        const key = extensionKey(ext.attrs.uri ?? '');
        if (CAPTURED.has(key)) add(key, selfContained(ext, namespaces));
      }
  }
  return {
    elements,
    namespaces,
    rows,
    tables: parts.tables,
    comments: parts.comments === undefined ? undefined : transitional(parts.comments),
  };
}

const spelled = (nodes: readonly XmlNode[] | undefined): string =>
  (nodes ?? []).map(xmlSerialize).join('');

const isEmpty = (node: XmlNode): boolean =>
  node.children.length === 0 && Object.keys(node.attrs).length === 0;

function ordered(node: XmlNode, order: readonly string[]): XmlNode {
  if (order.length === 0) return node;
  const rank = (child: XmlNode | string): number => {
    const at = typeof child === 'string' ? -1 : order.indexOf(localName(child.name));
    return at === -1 ? order.length : at;
  };
  return {...node, children: [...node.children].sort((a, b) => rank(a) - rank(b))};
}

// An attribute from another vocabulary, the editor's own revision marks among them, is worth taking only
// into a part that declares its prefix, where the root also says whether a consumer may ignore it.
function admissible(node: XmlNode, source: SheetMarkup): XmlNode {
  return {
    ...node,
    attrs: Object.fromEntries(
      Object.entries(node.attrs).filter(([key]) => {
        const colon = key.indexOf(':');
        return colon < 0 || source.namespaces.has(key.slice(0, colon));
      }),
    ),
    children: node.children.map((child) =>
      typeof child === 'string' ? child : admissible(child, source),
    ),
  };
}

function mergeSingleton(
  name: string,
  order: readonly string[],
  source: SheetMarkup,
  before: XmlNode | undefined,
  after: XmlNode | undefined,
): XmlNode | undefined {
  const own = source.elements.get(name)?.[0];
  if (spelled(before && [before]) === spelled(after && [after])) return own;
  // Protection is one decision with its password: an editor that puts it on or takes it off does not
  // take over the rest of what the source had stated.
  if (name === 'sheetProtection' && (before === undefined || after === undefined)) return after;
  const none: XmlNode = {name, attrs: {}, children: []};
  return ordered(
    mergeXml(own ?? none, admissible(before ?? none, source), admissible(after ?? none, source)),
    order,
  );
}

function mergeAttrs(
  own: Readonly<Record<string, string>>,
  before: Readonly<Record<string, string>>,
  after: Readonly<Record<string, string>>,
): Record<string, string> {
  const result = {...own};
  for (const key of new Set([...Object.keys(before), ...Object.keys(after)])) {
    const value = after[key];
    if (before[key] === value) continue;
    if (value === undefined) delete result[key];
    else result[key] = value;
  }
  return result;
}

// The view an editor shows is the sheet's first; a second window's is the source's alone. A pane and the
// selections in it are one state, so a freeze that moved brings the editor's own, and otherwise each
// selection is matched by the pane it is in: an editor rarely writes all the source holds.
function mergeViews(
  source: SheetMarkup,
  before: XmlNode | undefined,
  after: XmlNode | undefined,
): XmlNode | undefined {
  const own = source.elements.get('sheetViews')?.[0];
  if (spelled(before && [before]) === spelled(after && [after])) return own;
  const next = xmlChild(after, 'sheetView');
  if (after === undefined || next === undefined) return undefined;
  const first = xmlChild(own, 'sheetView');
  if (own === undefined || first === undefined) return admissible(after, source);
  const previous = xmlChild(before, 'sheetView') ?? {name: 'sheetView', attrs: {}, children: []};
  const b = admissible(previous, source),
    a = admissible(next, source);
  const attrs = mergeAttrs(first.attrs, b.attrs, a.attrs);
  let children: XmlNode['children'];
  if (spelled(xmlChildren(b, 'pane')) !== spelled(xmlChildren(a, 'pane'))) {
    children = [
      ...xmlChildren(a, 'pane'),
      ...xmlChildren(a, 'selection'),
      ...xmlChildren(first).filter(
        (child) => !['pane', 'selection'].includes(localName(child.name)),
      ),
    ];
  } else {
    const byPane = (view: XmlNode) =>
      new Map(xmlChildren(view, 'selection').map((node) => [node.attrs.pane ?? 'topLeft', node]));
    const selections = byPane(first),
      old = byPane(b),
      current = byPane(a);
    for (const pane of new Set([...old.keys(), ...current.keys()])) {
      const was = old.get(pane),
        selection = current.get(pane);
      if (spelled(was && [was]) === spelled(selection && [selection])) continue;
      if (selection === undefined) selections.delete(pane);
      else selections.set(pane, selection);
    }
    children = [
      ...xmlChildren(first).filter((child) => localName(child.name) !== 'selection'),
      ...selections.values(),
    ];
  }
  const merged = ordered({...first, attrs, children}, VIEW_CHILDREN);
  return {
    ...own,
    children: own.children.map((child) => (child === first ? merged : child)),
  };
}

function displaysOf(markup: SheetMarkup | undefined): Map<string, string> {
  return new Map(
    (markup?.elements.get('hyperlinks') ?? []).flatMap((list) =>
      xmlChildren(list, 'hyperlink').flatMap((link): [string, string][] =>
        link.attrs.ref === undefined || link.attrs.display === undefined
          ? []
          : [[link.attrs.ref, link.attrs.display]],
      ),
    ),
  );
}

/** What the merge of the two models says of the markup that is not an element of its own. */
export interface KeptMarkup {
  /** The notes and conversations are the source's. */
  readonly comments: boolean;
  /** Whether a row is where the source has it, with the same cells in it. */
  readonly row: (number: number) => 'same' | 'edited' | 'moved';
  /** Whether the table of this name, in lower case, is the source's. */
  readonly table: (name: string) => boolean;
}

// A row that moved takes nothing along: the source's markup is about the row that was there. One whose cells
// changed keeps its format, and a height worked out for the old content is no longer the right one.
function mergeRows(
  source: SheetMarkup,
  before: SheetMarkup | undefined,
  after: SheetMarkup | undefined,
  state: KeptMarkup['row'],
): Map<number, RowMarkup> {
  const rows = new Map<number, RowMarkup>();
  for (const number of new Set([...source.rows.keys(), ...(after?.rows.keys() ?? [])])) {
    const kept = state(number);
    if (kept === 'moved') continue;
    const {style: own, ...heights} = source.rows.get(number) ?? {};
    const was = before?.rows.get(number)?.style,
      is = after?.rows.get(number)?.style;
    const style = modelEqual(was, is) ? own : is;
    const row = {...(kept === 'same' ? heights : {}), style};
    if (Object.values(row).some((value) => value !== undefined)) rows.set(number, row);
  }
  return rows;
}

/**
 * Decide, element by element, what of a sheet's source markup the merged sheet carries. An element the
 * editor left as its baseline had it is the source's own. One it changed takes the change onto the
 * source's, or, for a list the model rebuilds, is left to the writer.
 */
export function mergeSheetMarkup(
  source: SheetMarkup,
  before: SheetMarkup | undefined,
  after: SheetMarkup | undefined,
  kept: KeptMarkup,
): SheetMarkupEdit {
  const elements = new Map<string, readonly XmlNode[]>();
  const pair = (name: string) =>
    [before?.elements.get(name)?.[0], after?.elements.get(name)?.[0]] as const;
  const unchanged = (name: string): boolean =>
    spelled(before?.elements.get(name)) === spelled(after?.elements.get(name));

  for (const [name, order] of SINGLETONS) {
    const [previous, next] = pair(name);
    const merged = mergeSingleton(name, order, source, previous, next);
    if (merged !== undefined && !isEmpty(merged)) elements.set(name, [merged]);
  }
  const views = mergeViews(source, ...pair('sheetViews'));
  if (views !== undefined) elements.set('sheetViews', [views]);

  for (const group of LISTS) {
    if (!group.every(unchanged) || !group.some((name) => source.elements.has(name))) continue;
    for (const name of group) elements.set(name, source.elements.get(name) ?? []);
  }
  const filter = source.elements.get('autoFilter')?.[0];
  const [oldFilter, newFilter] = pair('autoFilter');
  if (filter !== undefined) {
    if (unchanged('autoFilter')) elements.set('autoFilter', [filter]);
    else if (
      oldFilter !== undefined &&
      newFilter !== undefined &&
      spelled(xmlChildren(oldFilter)) === spelled(xmlChildren(newFilter))
    )
      // Only the range moved. The criteria stay the source's, colour and dynamic filters included.
      elements.set('autoFilter', [
        {...filter, attrs: mergeAttrs(filter.attrs, oldFilter.attrs, newFilter.attrs)},
      ]);
  }

  const linkDisplays = displaysOf(source),
    oldDisplays = displaysOf(before),
    newDisplays = displaysOf(after);
  for (const ref of new Set([...oldDisplays.keys(), ...newDisplays.keys()])) {
    const display = newDisplays.get(ref);
    if (oldDisplays.get(ref) === display) continue;
    if (display === undefined) linkDisplays.delete(ref);
    else linkDisplays.set(ref, display);
  }
  return {
    elements,
    columns: source.elements.get('cols')?.[0],
    linkDisplays,
    rows: mergeRows(source, before, after, kept.row),
    tables: new Map([...source.tables].filter(([name]) => kept.table(name))),
    comments: kept.comments ? source.comments : undefined,
  };
}

/** The markup of a sheet the source does not have: the editor's own, short of the lists that cite its styles. */
export function newSheetMarkup(sheet: SheetMarkup): SheetMarkupEdit {
  return mergeSheetMarkup(
    {
      ...sheet,
      elements: new Map(
        [...sheet.elements].filter(([name]) => SINGLETONS.has(name) || CARRIED.includes(name)),
      ),
    },
    undefined,
    undefined,
    {comments: true, row: () => 'same', table: () => false},
  );
}

/**
 * The window an editor shows is the workbook's first, and which tab is active is the model's to say. A
 * second window keeps its own state, short of a tab the merged workbook no longer has.
 */
export function mergeBookViews(
  own: XmlNode | undefined,
  before: XmlNode | undefined,
  after: XmlNode | undefined,
): XmlNode | undefined {
  const first = xmlChild(own, 'workbookView');
  if (own === undefined || first === undefined) return undefined;
  const plain = (node: XmlNode | undefined): Record<string, string> =>
    Object.fromEntries(
      Object.entries(xmlChild(node, 'workbookView')?.attrs ?? {}).filter(
        ([key]) => !key.includes(':'),
      ),
    );
  const merged = {...first, attrs: mergeAttrs(first.attrs, plain(before), plain(after))};
  return {...own, children: own.children.map((child) => (child === first ? merged : child))};
}

/** The workbook's windows as its part spells them, or undefined when it declares none. */
export function captureBookViews(xml: string): XmlNode | undefined {
  const {attrs, children} = childRanges(xml);
  const range = children.find((child) => child.name === 'bookViews');
  return range === undefined
    ? undefined
    : normalized(xmlTree(xml.slice(range.start, range.end)), namespacesOf(attrs));
}

/** Put the merged windows into workbook markup, with the active tab the writer resolved. */
export function applyBookViews(xml: string, bookViews: XmlNode, sheetCount: number): string {
  const {children} = childRanges(xml);
  const range = children.find((child) => child.name === 'bookViews');
  if (range === undefined) return xml;
  const active = xmlChild(xmlTree(xml.slice(range.start, range.end)), 'workbookView')?.attrs
    .activeTab;
  const views = xmlChildren(bookViews, 'workbookView').map((view, index) => {
    const attrs = {...view.attrs};
    if (index === 0) {
      delete attrs.activeTab;
      if (active !== undefined) attrs.activeTab = active;
    }
    for (const key of ['activeTab', 'firstSheet'])
      if ((numInteger(attrs[key], 0) ?? 0) >= sheetCount) delete attrs[key];
    return {...view, attrs};
  });
  return (
    xml.slice(0, range.start) +
    xmlSerialize({name: 'bookViews', attrs: {}, children: views}) +
    xml.slice(range.end)
  );
}

const columnBody = (attrs: Readonly<Record<string, string>>): string =>
  Object.entries({...attrs, min: '', max: ''})
    .map(([key, value]) => textAttr(key, value))
    .sort((a, b) => (a < b ? -1 : 1))
    .join('');

interface ColumnSpan {
  readonly min: number;
  readonly max: number;
  readonly attrs: Readonly<Record<string, string>>;
}

const isAutomatic = (attrs: Readonly<Record<string, string>>): boolean =>
  attrs.customWidth !== undefined && !boolStrict(attrs.customWidth);

// The generated columns with a bare one in each gap where the source has a width of Excel's own making.
function withAutomaticColumns(
  generated: readonly XmlNode[],
  spans: readonly ColumnSpan[],
): XmlNode[] {
  const taken = generated.map((node) => ({
    min: Number(node.attrs.min),
    max: Number(node.attrs.max),
    node,
  }));
  const columns = [...taken];
  for (const span of spans) {
    if (span.attrs.width === undefined || !isAutomatic(span.attrs)) continue;
    let from = span.min;
    for (const {min, max} of [...taken, {min: span.max + 1, max: Infinity}]) {
      if (max < from) continue;
      const to = Math.min(span.max, min - 1);
      if (to >= from)
        columns.push({
          min: from,
          max: to,
          node: {name: 'col', attrs: {min: String(from), max: String(to)}, children: []},
        });
      from = max + 1;
      if (from > span.max) break;
    }
  }
  return columns.sort((a, b) => a.min - b.min).map((column) => column.node);
}

// The model holds a column's width and not whether anyone set it, so the writer calls every width
// custom. A column still as wide as the source has it keeps the source's two flags.
//
// A width the source marks as not custom is one the model leaves out, so it is put back whole.
function restoreColumns(generated: XmlNode, source: XmlNode): XmlNode {
  const spans = xmlChildren(source, 'col')
    .flatMap((node) => {
      const min = numInteger(node.attrs.min, 1),
        max = numInteger(node.attrs.max, 1);
      return min === undefined || max === undefined ? [] : [{min, max, attrs: node.attrs}];
    })
    .sort((a, b) => a.min - b.min);
  // Both lists ascend, so one position in the source's is enough for the whole walk.
  let position = 0;
  const columns: XmlNode[] = [];
  for (const node of withAutomaticColumns(xmlChildren(generated, 'col'), spans)) {
    const last = Number(node.attrs.max);
    let min = Number(node.attrs.min);
    while (min <= last) {
      while ((spans[position]?.max ?? Infinity) < min) position++;
      const nearest = spans[position];
      const span = nearest !== undefined && nearest.min <= min ? nearest : undefined;
      const max = Math.min(last, span?.max ?? (nearest === undefined ? last : nearest.min - 1));
      const attrs: Record<string, string> = {...node.attrs, min: String(min), max: String(max)};
      if (attrs.width === undefined && span?.attrs.width !== undefined && isAutomatic(span.attrs))
        attrs.width = span.attrs.width;
      if (span !== undefined && numFinite(span.attrs.width) === numFinite(attrs.width)) {
        for (const flag of ['bestFit', 'customWidth']) {
          const value = span.attrs[flag];
          if (value === undefined) delete attrs[flag];
          else attrs[flag] = value;
        }
      }
      const previous = columns.at(-1);
      if (
        previous !== undefined &&
        Number(previous.attrs.max) === min - 1 &&
        columnBody(previous.attrs) === columnBody(attrs)
      )
        previous.attrs.max = String(max);
      else columns.push({name: 'col', attrs, children: []});
      min = max + 1;
    }
  }
  return {...generated, children: columns};
}

// What the writer alone knows of an element the source otherwise spells: a relationship's new id, the
// depth of the outline as it now is, and which one tab the workbook opens on.
function completed(
  name: string,
  node: XmlNode,
  generated: XmlNode | undefined,
  relationshipIds: ReadonlyMap<string, string>,
): XmlNode {
  if (name === 'pageSetup') {
    const id = generated?.attrs['r:id'];
    return id === undefined ? node : {...node, attrs: {...node.attrs, 'r:id': id}};
  }
  if (name === 'sheetFormatPr') {
    const attrs = {...node.attrs};
    for (const key of ['outlineLevelCol', 'outlineLevelRow']) {
      const depth = numInteger(generated?.attrs[key], 0) ?? 0;
      if (depth > (numInteger(attrs[key], 0) ?? 0)) attrs[key] = String(depth);
    }
    return {...node, attrs};
  }
  if (name === 'sheetViews') {
    // A selection in a pivot table the sheet no longer has goes with the table.
    const renumbered = (item: XmlNode | string): (XmlNode | string)[] => {
      const source = typeof item === 'string' ? undefined : item.attrs['r:id'];
      if (typeof item === 'string' || source === undefined) return [item];
      const id = relationshipIds.get(source);
      return id === undefined ? [] : [{...item, attrs: {...item.attrs, 'r:id': id}}];
    };
    const selected = xmlChild(generated, 'sheetView')?.attrs.tabSelected;
    let first = true;
    return {
      ...node,
      children: node.children.map((child) => {
        if (typeof child === 'string' || localName(child.name) !== 'sheetView') return child;
        const children = child.children.flatMap(renumbered);
        if (!first) return {...child, children};
        first = false;
        const {tabSelected: _source, ...attrs} = child.attrs;
        return {
          ...child,
          children,
          attrs: selected === undefined ? attrs : {tabSelected: selected, ...attrs},
        };
      }),
    };
  }
  return node;
}

function rowAttributes(
  written: string,
  row: RowMarkup,
  styleId: (style: XfStyle) => number,
): string {
  const attrs: Record<string, string | undefined> = {...parseAttributes(written)};
  // The model takes a height with nothing said of it for one that was set. It is the same height either way.
  const same = attrs.ht === undefined || numFinite(attrs.ht) === numFinite(row.height);
  if (row.height !== undefined && !boolStrict(row.customHeight) && same) {
    attrs.ht = row.height;
    attrs.customHeight = row.customHeight;
  }
  if (row.style !== undefined && attrs.s === undefined) {
    // The default format counts as well: on a row it overrides what the columns set.
    attrs.s = String(styleId(row.style));
    attrs.customFormat = '1';
  }
  attrs.thickTop ??= row.thickTop;
  attrs.thickBot ??= row.thickBot;
  return Object.entries(attrs)
    .map(([key, value]) => textAttr(key, value))
    .join('');
}

// Rows are text to the writer too, so they are completed in one pass over it. A row with a format and no
// cells is one the model has no reason to write, and takes its place among the others here.
function restoreRows(
  body: string,
  rows: ReadonlyMap<number, RowMarkup>,
  styleId: (style: XfStyle) => number,
): string {
  const pending = [...rows].sort(([a], [b]) => a - b);
  let position = 0,
    result = '',
    from = 0;
  const blankRowsBefore = (number: number): string => {
    let blank = '';
    for (let next = pending[position]; next !== undefined && next[0] < number;) {
      const attrs = rowAttributes(` r="${next[0]}"`, next[1], styleId);
      if (attrs !== ` r="${next[0]}"`) blank += `<row${attrs}/>`;
      next = pending[++position];
    }
    return blank;
  };
  for (const tag of body.matchAll(/<row( r="(\d+)"[^>]*?)(\/?>)/g)) {
    const number = Number(tag[2]);
    result += body.slice(from, tag.index) + blankRowsBefore(number);
    const row = rows.get(number);
    if (row !== undefined) position++;
    result += `<row${row === undefined ? tag[1] : rowAttributes(tag[1] ?? '', row, styleId)}${tag[3]}`;
    from = tag.index + tag[0].length;
  }
  return result + body.slice(from) + blankRowsBefore(Infinity);
}

/**
 * Put the merged elements in place of the ones the writer generated for the sheet. `styleId` interns a
 * format into the stylesheet being written, and `relationshipIds` says what the source's ids became.
 */
export function applySheetMarkup(
  xml: string,
  edit: SheetMarkupEdit,
  styleId: (style: XfStyle) => number,
  relationshipIds: ReadonlyMap<string, string>,
): string {
  const {children, contentEnd} = childRanges(xml);
  const at = (name: string) => children.filter((child) => child.name === name);
  const nodeAt = (name: string): XmlNode | undefined => {
    const range = at(name)[0];
    return range === undefined ? undefined : xmlTree(xml.slice(range.start, range.end));
  };
  const replacements = new Map<string, readonly XmlNode[]>();
  const extensions = new Map<string, readonly XmlNode[]>();
  for (const [name, nodes] of edit.elements) {
    if (SHEET_CHILD_ORDER.includes(name))
      replacements.set(
        name,
        nodes.map((node) => completed(name, node, nodeAt(name), relationshipIds)),
      );
    else extensions.set(name, nodes);
  }
  if (extensions.size > 0) {
    const list = nodeAt('extLst') ?? {name: 'extLst', attrs: {}, children: []};
    const kept = xmlChildren(list).filter(
      (ext) => !extensions.has(extensionKey(ext.attrs.uri ?? '')),
    );
    const exts = [...kept, ...[...extensions.values()].flat()];
    replacements.set('extLst', exts.length === 0 ? [] : [{...list, children: exts}]);
  }
  if (edit.columns !== undefined) {
    const columns = restoreColumns(
      nodeAt('cols') ?? {name: 'cols', attrs: {}, children: []},
      edit.columns,
    );
    if (columns.children.length > 0) replacements.set('cols', [columns]);
  }
  const links = nodeAt('hyperlinks');
  if (links !== undefined && edit.linkDisplays.size > 0) {
    for (const link of xmlChildren(links, 'hyperlink')) {
      const display = edit.linkDisplays.get(link.attrs.ref ?? '');
      if (display !== undefined) link.attrs.display = display;
    }
    replacements.set('hyperlinks', [links]);
  }

  const splices: {start: number; end: number; order: number; text: string}[] = [];
  for (const [name, nodes] of replacements) {
    const order = SHEET_CHILD_ORDER.indexOf(name),
      text = spelled(nodes);
    const ranges = at(name);
    for (const [index, range] of ranges.entries())
      splices.push({start: range.start, end: range.end, order, text: index === 0 ? text : ''});
    if (ranges.length > 0) continue;
    const next = children.find((child) => SHEET_CHILD_ORDER.indexOf(child.name) > order);
    const start = next?.start ?? contentEnd;
    splices.push({start, end: start, order, text});
  }
  const grid = at('sheetData')[0];
  if (grid !== undefined && edit.rows.size > 0) {
    const text = xml.slice(grid.start, grid.end);
    const open = '<sheetData>',
      close = '</sheetData>';
    const body = text.startsWith(open) ? text.slice(open.length, -close.length) : '';
    const rows = restoreRows(body, edit.rows, styleId);
    splices.push({
      start: grid.start,
      end: grid.end,
      order: SHEET_CHILD_ORDER.indexOf('sheetData'),
      text: rows === '' ? '<sheetData/>' : open + rows + close,
    });
  }
  splices.sort((a, b) => a.start - b.start || a.order - b.order);
  let result = '',
    from = 0;
  for (const splice of splices) {
    result += xml.slice(from, splice.start) + splice.text;
    from = splice.end;
  }
  return result + xml.slice(from);
}
