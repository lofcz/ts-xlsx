import type {WorksheetChart} from '../../core/chart.ts';
import {COLUMN_FORMAT, INTERNAL, NAMED_STYLE_ID, PLAIN_FACETS} from '../../core/internal.ts';
import {modelEqual, patchKeyed, patchModel} from '../../core/model-patch.ts';
import {pickStyleFacets} from '../../core/style.ts';
import {type CellValue, isFormulaValue, isSharedFormulaValue} from '../../core/value.ts';
import type {Workbook} from '../../core/workbook.ts';
import type {Worksheet} from '../../core/worksheet.ts';
import {AuthoringError} from '../../errors.ts';
import {mergeXml} from '../../xml/xml-merge.ts';
import {xmlChildren, xmlSerialize, xmlTree} from '../../xml/xml-tree.ts';
import {lacksFacetOf} from '../style/xf-style.ts';
import {mergeDrawingPictures} from './merge-pictures.ts';
import {hasGridContent} from './package-plan.ts';
import {readPackage} from './read.ts';
import {
  type KeptMarkup,
  mergeBookViews,
  mergeSheetMarkup,
  newSheetMarkup,
  type PackageMarkup,
  packageMarkup,
  type SheetMarkupEdit,
} from './source-markup.ts';
import {writePackage} from './write.ts';

export interface FidelityDiagnostic {
  readonly code:
    | 'drawing-replaced'
    | 'sheet-deleted'
    | 'sheet-renamed'
    | 'chart-cache-retained'
    | 'unmodeled-structure';
  readonly message: string;
  readonly sheet?: string;
}

/** Map stable editor sheet identities to source and baseline names; array order is the final tab order. */
export interface WorkbookEditSheet {
  readonly name: string;
  readonly originalName?: string;
  readonly baselineName?: string;
}

export interface MergeXlsxEditsOptions {
  readonly sheets: readonly WorkbookEditSheet[];
  readonly maxUncompressedBytes?: number;
}

export interface MergeXlsxEditsResult {
  readonly data: Uint8Array;
  readonly diagnostics: readonly FidelityDiagnostic[];
}

function mergeCharts(source: Worksheet, baseline: Worksheet, edited: Worksheet): WorksheetChart[] {
  const originals = source.charts,
    before = baseline.charts,
    after = edited.charts;
  if (modelEqual(before, after)) return [...originals];
  const identity = (chart: WorksheetChart) =>
    chart.kind === 'chart' ? chart.source?.name : chart.part.name;
  const available = new Set(originals);
  const matched = new Map<WorksheetChart, WorksheetChart>();
  for (const previous of before) {
    const original =
      [...available].find((item) => identity(item) === identity(previous)) ??
      [...available].find(
        (item) =>
          item.kind === 'chart' &&
          previous.kind === 'chart' &&
          item.options.title === previous.options.title &&
          item.options.type === previous.options.type,
      ) ??
      (originals.length === before.length ? originals[before.indexOf(previous)] : undefined);
    if (original && available.delete(original)) matched.set(previous, original);
  }
  const used = new Set<WorksheetChart>();
  const result = after.flatMap((next): WorksheetChart[] => {
    const previous = before.find((item) => !used.has(item) && identity(item) === identity(next));
    if (previous) used.add(previous);
    const original = previous && matched.get(previous);
    // A chart of a kind only the editor reads is still in the source's drawing, as it was.
    if (previous && !original && modelEqual(previous, next)) return [];
    if (original?.kind === 'chart' && previous?.kind === 'chart' && next.kind === 'chart') {
      const editedXml =
        original.source && previous.source && next.source
          ? xmlSerialize(
              mergeXml(
                xmlTree(original.source.xml),
                xmlTree(previous.source.xml),
                xmlTree(next.source.xml),
              ),
            )
          : undefined;
      return [
        {
          ...original,
          ...(original.source && editedXml ? {source: {...original.source, editedXml}} : {}),
          options: patchModel(original.options, previous.options, next.options) ?? next.options,
          anchor: patchModel(original.anchor, previous.anchor, next.anchor) ?? next.anchor,
        },
      ];
    }
    return [
      next.kind === 'chart'
        ? {kind: 'chart' as const, options: next.options, anchor: next.anchor}
        : next,
    ];
  });
  // Objects the editor never exposed are still owned by the source workbook.
  result.push(...available);
  return result;
}

function notesOf(sheet: Worksheet): unknown {
  const notes: [string, string][] = [];
  for (const {cells} of sheet.rows())
    for (const cell of cells) if (cell.note !== undefined) notes.push([cell.address, cell.note]);
  return {notes, threads: sheet.commentThreads};
}

function cellImages(workbook: Workbook, sheet: Worksheet): unknown {
  return sheet.cellImages.map((image) => ({...image, image: workbook.getImage(image.imageId)}));
}

const PLAIN_FACET_KEYS = ['fill', 'border'] as const;

const alwaysCalculated = (value: CellValue): boolean =>
  typeof value === 'object' &&
  value !== null &&
  'alwaysCalculate' in value &&
  value.alwaysCalculate === true;

const formulaOf = (cell: {readonly value: CellValue} | undefined): string | undefined => {
  const value = cell?.value;
  return typeof value === 'object' && value !== null && 'formula' in value
    ? value.formula
    : undefined;
};

function mergeSheet(
  source: Worksheet,
  baseline: Worksheet,
  edited: Worksheet,
  original: Workbook,
  before: Workbook,
  after: Workbook,
  diagnostics: FidelityDiagnostic[],
): KeptMarkup {
  if (
    (baseline.rowCount !== edited.rowCount || baseline.columnCount !== edited.columnCount) &&
    (source.preservedReferences.length ||
      source[INTERNAL].preservedXml.some((xml) => /(?:sqref|ref)=/.test(xml)))
  )
    diagnostics.push({
      code: 'unmodeled-structure',
      sheet: source.name,
      message:
        'The used grid changed; references inside preserved objects outside the editor model may need review.',
    });
  const current = source.model,
    previous = baseline.model,
    next = edited.model;
  const cells = patchKeyed(
    current.cells,
    previous.cells,
    next.cells,
    (cell) => `${cell.row}:${cell.col}`,
  );
  const previousCells = new Map(previous.cells.map((cell) => [`${cell.row}:${cell.col}`, cell]));
  const nextCells = new Map(next.cells.map((cell) => [`${cell.row}:${cell.col}`, cell]));
  for (const cell of cells) {
    const key = `${cell.row}:${cell.col}`;
    const old = previousCells.get(key),
      editedCell = nextCells.get(key);
    if (
      editedCell &&
      !modelEqual(old?.value, editedCell.value) &&
      (isFormulaValue(cell.value) ||
        isSharedFormulaValue(cell.value) ||
        isFormulaValue(editedCell.value) ||
        isSharedFormulaValue(editedCell.value))
    ) {
      // A formula edit owns its whole value. Retaining the source's shared-formula
      // anchor would silently replace the user's new expression on the next read.
      // Its recalculation mark goes with the text, whichever of the two the editor states.
      const calculated = alwaysCalculated(cell.value) && formulaOf(old) === formulaOf(editedCell);
      cell.value = structuredClone(editedCell.value);
      if (calculated && (isFormulaValue(cell.value) || isSharedFormulaValue(cell.value)))
        cell.value = {...cell.value, alwaysCalculate: true};
    }
    if (
      editedCell &&
      isSharedFormulaValue(cell.value) &&
      cell.value.formula !== undefined &&
      !isSharedFormulaValue(editedCell.value)
    ) {
      // Editors expose the expanded expression, not the source's compression
      // group. A sibling must stay valid even when its former master is cleared.
      cell.value = {
        formula: cell.value.formula,
        ...(cell.value.alwaysCalculate === true ? {alwaysCalculate: true} : {}),
        ...(cell.value.result === undefined ? {} : {result: cell.value.result}),
      };
    }
  }
  const rows = patchKeyed(current.rows, previous.rows, next.rows, (row) => String(row.number));
  const columns = patchKeyed(current.columns, previous.columns, next.columns, (col) =>
    String(col.index),
  );
  // A cell the editor wrote states its format whole, as every cell in a file does, so what it does without is
  // not to come back from the column it lies in.
  const columnFormats = new Map(current.columns.map((col) => [col.index, col.properties]));
  for (const cell of cells) {
    const format = columnFormats.get(cell.col);
    if (
      format &&
      nextCells.has(`${cell.row}:${cell.col}`) &&
      lacksFacetOf(cell, pickStyleFacets(format))
    )
      cell[COLUMN_FORMAT] = pickStyleFacets(format);
    // Nor from the named style the source links the cell to.
    const named = original.namedStyles[cell[NAMED_STYLE_ID] ?? 0];
    const plain = PLAIN_FACET_KEYS.filter(
      (facet) => named?.[facet] !== undefined && cell[facet] === undefined,
    );
    if (plain.length > 0 && nextCells.has(`${cell.row}:${cell.col}`)) cell[PLAIN_FACETS] = plain;
  }
  const merged = patchModel(current, previous, next) ?? next;
  const charts = mergeCharts(source, baseline, edited);
  const shapeNodes = (xml: string) => {
    const nodes: ReturnType<typeof xmlTree>[] = [];
    const walk = (node: ReturnType<typeof xmlTree>) => {
      if (node.name.split(':').at(-1) === 'cNvPr') nodes.push(node);
      for (const child of xmlChildren(node)) walk(child);
    };
    const root = xmlTree(xml);
    walk(root);
    return {root, nodes};
  };
  type Shape = (typeof merged.shapes)[number];
  const shapeKeys = new Map<Shape, string | undefined>();
  const shapeKey = (shape: Shape): string | undefined => {
    if (!shapeKeys.has(shape))
      shapeKeys.set(
        shape,
        shape.kind === 'xml' ? shapeNodes(shape.xml).nodes[0]?.attrs.name : shape.options.name,
      );
    return shapeKeys.get(shape);
  };
  const unseen = new Set(current.shapes);
  const unseenByKey = new Map<string | undefined, Shape[]>();
  for (const shape of current.shapes) {
    const named = unseenByKey.get(shapeKey(shape));
    if (named === undefined) unseenByKey.set(shapeKey(shape), [shape]);
    else named.push(shape);
  }
  const previousByKey = new Map(
    [...previous.shapes].reverse().map((item) => [shapeKey(item), item]),
  );
  const originalByPrevious = new Map(
    previous.shapes.map((shape, index) => {
      const originalShape =
        unseenByKey.get(shapeKey(shape))?.find((item) => unseen.has(item)) ??
        (current.shapes.length === previous.shapes.length ? current.shapes[index] : undefined);
      if (originalShape) unseen.delete(originalShape);
      return [shapeKey(shape), originalShape];
    }),
  );
  const shapes = next.shapes.map((shape) => {
    const old = previousByKey.get(shapeKey(shape)),
      originalShape = originalByPrevious.get(shapeKey(shape));
    if (shape.kind !== 'xml' || old?.kind !== 'xml' || originalShape?.kind !== 'xml')
      return shape.kind === 'xml' ? {kind: 'xml' as const, xml: shape.xml} : shape;
    const originalTree = shapeNodes(originalShape.xml),
      oldTree = shapeNodes(old.xml),
      nextTree = shapeNodes(shape.xml);
    for (const [index, node] of originalTree.nodes.entries()) {
      const a = oldTree.nodes[index],
        b = nextTree.nodes[index];
      if (a && node.attrs.id) a.attrs.id = node.attrs.id;
      if (b && node.attrs.id) b.attrs.id = node.attrs.id;
    }
    return {
      ...originalShape,
      xml: xmlSerialize(mergeXml(originalTree.root, oldTree.root, nextTree.root)),
      modified: !modelEqual(old, shape),
    };
  });
  shapes.push(...unseen);
  const remapStyles = <T>(value: T): T => {
    if (Array.isArray(value)) return value.map(remapStyles) as T;
    if (!value || typeof value !== 'object') return value;
    return Object.fromEntries(
      Object.entries(value).map(([key, item]) => {
        const fragment =
          key.toLowerCase().endsWith('dxfid') &&
          (typeof item === 'number' || typeof item === 'string')
            ? after.differentialStyles[Number(item)]
            : undefined;
        return [
          key,
          fragment === undefined
            ? remapStyles(item)
            : typeof item === 'string'
              ? String(original[INTERNAL].adoptDifferentialStyle(fragment))
              : original[INTERNAL].adoptDifferentialStyle(fragment),
        ];
      }),
    ) as T;
  };
  const conditionalFormattings = modelEqual(
    previous.conditionalFormattings,
    next.conditionalFormattings,
  )
    ? current.conditionalFormattings
    : remapStyles(next.conditionalFormattings);
  // Tables by name, each on its own: the source's where the editor left one alone or never showed it.
  const tableKey = (table: {readonly name: string}): string => table.name.toLowerCase();
  const previousTables = new Map(previous.tables.map((table) => [tableKey(table), table])),
    nextTables = new Map(next.tables.map((table) => [tableKey(table), table]));
  const keptTables = new Set(
    current.tables
      .map(tableKey)
      .filter((key) => modelEqual(previousTables.get(key), nextTables.get(key))),
  );
  const tables = [
    ...current.tables.filter((table) => keptTables.has(tableKey(table))),
    ...next.tables.filter((table) => !keptTables.has(tableKey(table))).map(remapStyles),
  ];
  source.model = {...merged, cells, rows, columns, charts, shapes, conditionalFormattings, tables};
  // A chart sheet has one chart. One the source holds in a kind the model does not read gives way to the
  // editor's, which cannot be put beside it.
  if (source.kind === 'chartsheet' && charts.length > 0 && current.charts.length === 0)
    source[INTERNAL].replacePreservedReferences(
      source.preservedReferences.filter((ref) => ref.element !== 'drawing'),
    );
  if (!modelEqual(baseline.commentThreads, edited.commentThreads))
    source[INTERNAL].restoreCommentThreads(edited.commentThreads);
  if (!modelEqual(cellImages(before, baseline), cellImages(after, edited))) {
    source[INTERNAL].cellImages.splice(0);
    for (const image of edited.cellImages) {
      const media = after.getImage(image.imageId);
      if (media)
        source.addCellImage(
          original.addImage({buffer: media.data, extension: media.extension}),
          image.ref,
          image.alt,
        );
    }
  }
  const beforeBackground = before.exportImages(baseline).background,
    afterBackground = after.exportImages(edited).background;
  if (!modelEqual(beforeBackground, afterBackground)) {
    source.removeBackgroundImage();
    if (afterBackground)
      source.addBackgroundImage(
        original.addImage({buffer: afterBackground.data, extension: afterBackground.extension}),
      );
  }
  if (mergeDrawingPictures(source, baseline, edited, original, before, after))
    diagnostics.push({
      code: 'drawing-replaced',
      sheet: source.name,
      message:
        'Picture edits replaced picture anchors the editor did not fully expose; charts and shapes were retained.',
    });
  // Content added to a dialog sheet, which the editor shows as a grid, needs a worksheet to be in.
  if (source.kind === 'dialogsheet' && hasGridContent(source)) {
    source.kind = 'worksheet';
    diagnostics.push({
      code: 'unmodeled-structure',
      sheet: source.name,
      message:
        'The dialog sheet was given cells or objects and became a worksheet without its dialog.',
    });
  }
  const editedRows = new Set<number>();
  for (const key of new Set([...previousCells.keys(), ...nextCells.keys()]))
    if (!modelEqual(previousCells.get(key), nextCells.get(key)))
      editedRows.add(Number(key.slice(0, key.indexOf(':'))));
  const sameGrid = baseline.rowCount === edited.rowCount;
  return {
    comments: modelEqual(notesOf(baseline), notesOf(edited)),
    row: (number) => (!sameGrid ? 'moved' : editedRows.has(number) ? 'edited' : 'same'),
    table: (name) => keptTables.has(name),
  };
}

// Slicers and timelines know a sheet by its id, so the source's sheets keep theirs and a new one is numbered
// past them.
function sheetIdsOf(sheets: readonly Worksheet[], source: PackageMarkup): Map<Worksheet, number> {
  let next = Math.max(0, ...source.sheetIds.values()) + 1;
  const ids = new Map<Worksheet, number>(),
    taken = new Set<number>();
  for (const sheet of sheets) {
    const own = source.sheetIds.get(sheet);
    const id = own === undefined || taken.has(own) ? next++ : own;
    taken.add(id);
    ids.set(sheet, id);
  }
  return ids;
}

// The sheet the merged workbook opens on: the source's, until the editor opens another. Told by the sheet and
// not by its number, which counts only the sheets an editor shows.
function activeSheet(
  own: Worksheet | undefined,
  before: Workbook,
  after: Workbook,
  mappings: readonly WorkbookEditSheet[],
  mapped: readonly Worksheet[],
  ordered: readonly Worksheet[],
): Worksheet | undefined {
  const nameOf = (workbook: Workbook): string | undefined =>
    workbook.worksheets[workbook.activeTabIndex]?.name.toLowerCase();
  const next = mappings.findIndex(({name}) => name.toLowerCase() === nameOf(after));
  const untouched = mappings[next]?.baselineName?.toLowerCase() === nameOf(before);
  return untouched && own !== undefined && ordered.includes(own) ? own : mapped[next];
}

// A chart sheet or a dialog sheet missing from the baseline is one the editor could not show, so its absence
// from the edited sheets is no deletion. It stays behind the sheet it followed.
function keepUnshownSheets(
  ordered: Worksheet[],
  sources: readonly Worksheet[],
  before: Workbook,
  names: Set<string>,
): void {
  sources.forEach((sheet, index) => {
    if (ordered.includes(sheet) || sheet.kind === 'worksheet' || before.getWorksheet(sheet.name))
      return;
    const previous = sources.slice(0, index).findLast((other) => ordered.includes(other));
    ordered.splice(previous === undefined ? 0 : ordered.indexOf(previous) + 1, 0, sheet);
    const base = sheet.name;
    for (let copy = 2; names.has(sheet.name.toLowerCase()); copy++) {
      const suffix = ` (${copy})`;
      sheet[INTERNAL].rename(base.slice(0, 31 - suffix.length) + suffix);
    }
    names.add(sheet.name.toLowerCase());
  });
}

/**
 * Merge an editor's changes into its original workbook. The baseline is the editor's first export,
 * so a feature it never understood is not mistaken for a user deletion. Inputs are independently
 * bounded ZIP packages; the result includes actionable loss diagnostics.
 */
export function mergeXlsxEdits(
  originalBytes: Uint8Array,
  baselineBytes: Uint8Array,
  editedBytes: Uint8Array,
  options: MergeXlsxEditsOptions,
): MergeXlsxEditsResult {
  const readOptions =
    options.maxUncompressedBytes === undefined
      ? {}
      : {maxUncompressedBytes: options.maxUncompressedBytes};
  const originalMarkup = packageMarkup(true),
    beforeMarkup = packageMarkup(),
    afterMarkup = packageMarkup();
  const original = readPackage(originalBytes, {...readOptions, markup: originalMarkup}),
    before = readPackage(baselineBytes, {...readOptions, markup: beforeMarkup}),
    after = readPackage(editedBytes, {...readOptions, markup: afterMarkup});
  const markup = new Map<Worksheet, SheetMarkupEdit>();
  const diagnostics: FidelityDiagnostic[] = [],
    ordered: Worksheet[] = [],
    names = new Set<string>();
  const sources = new Map(original.worksheets.map((sheet) => [sheet.name.toLowerCase(), sheet]));
  for (const person of after.persons)
    if (!original.getPerson(person.id)) original.addPerson(person);
  for (const mapping of options.sheets) {
    if (names.has(mapping.name.toLowerCase()))
      throw new AuthoringError('edited sheet names must be unique');
    names.add(mapping.name.toLowerCase());
    const edited = after.requireWorksheet(mapping.name),
      baseline = mapping.baselineName ? before.getWorksheet(mapping.baselineName) : undefined;
    let source = mapping.originalName ? sources.get(mapping.originalName.toLowerCase()) : undefined;
    if (source && ordered.includes(source))
      throw new AuthoringError('an original sheet cannot be mapped twice');
    const editedMarkup = afterMarkup.sheets.get(edited);
    if (source && baseline) {
      const kept = mergeSheet(source, baseline, edited, original, before, after, diagnostics);
      const own = originalMarkup.sheets.get(source);
      if (own)
        markup.set(
          source,
          mergeSheetMarkup(own, beforeMarkup.sheets.get(baseline), editedMarkup, kept),
        );
    } else {
      let temporary = `Imported ${original.worksheets.length + 1}`;
      while (original.getWorksheet(temporary)) temporary += 'x';
      source = original.addWorksheet(temporary);
      source[INTERNAL].dialog = edited[INTERNAL].dialog;
      source.model = edited.model;
      source[INTERNAL].preservedXml.push(...edited[INTERNAL].preservedXml);
      source[INTERNAL].legacyDrawing = edited[INTERNAL].legacyDrawing;
      if (editedMarkup) markup.set(source, newSheetMarkup(editedMarkup));
      original.importImages(source, after.exportImages(edited));
      source[INTERNAL].replacePreservedReferences(edited.preservedReferences);
      source[INTERNAL].restoreCharts(edited.charts);
      source[INTERNAL].restoreCommentThreads(edited.commentThreads);
      for (const image of edited.cellImages) {
        const media = after.getImage(image.imageId);
        if (media)
          source.addCellImage(
            original.addImage({buffer: media.data, extension: media.extension}),
            image.ref,
            image.alt,
          );
      }
    }
    if (mapping.originalName && mapping.originalName !== mapping.name)
      diagnostics.push({
        code: 'sheet-renamed',
        sheet: mapping.name,
        message: `Renamed ${mapping.originalName}; references in opaque embedded objects may still use the old name.`,
      });
    source[INTERNAL].rename(mapping.name);
    ordered.push(source);
  }
  if (ordered.length === 0) throw new AuthoringError('an edited workbook needs at least one sheet');
  const mapped = [...ordered];
  const sourceActive = original.worksheets[original.activeTabIndex];
  keepUnshownSheets(ordered, [...sources.values()], before, names);
  const active = activeSheet(sourceActive, before, after, options.sheets, mapped, ordered);
  for (const sheet of original.worksheets)
    if (!ordered.includes(sheet))
      diagnostics.push({
        code: 'sheet-deleted',
        sheet: sheet.name,
        message: 'The sheet was deleted; embedded objects that reference it may need updating.',
      });
  original[INTERNAL].restoreWorksheets(ordered);
  const fragmentKey = (xml: string) => xmlTree(xml).name.split(':').at(-1) ?? '';
  const fragments = new Map(original[INTERNAL].preservedXml.map((xml) => [fragmentKey(xml), xml]));
  const previousFragments = new Map(
    before[INTERNAL].preservedXml.map((xml) => [fragmentKey(xml), xml]),
  );
  const nextFragments = new Map(after[INTERNAL].preservedXml.map((xml) => [fragmentKey(xml), xml]));
  for (const key of new Set([...previousFragments.keys(), ...nextFragments.keys()])) {
    const previous = previousFragments.get(key),
      next = nextFragments.get(key),
      source = fragments.get(key);
    if (previous === next) continue;
    if (!next) fragments.delete(key);
    else
      fragments.set(
        key,
        previous && source
          ? xmlSerialize(mergeXml(xmlTree(source), xmlTree(previous), xmlTree(next)))
          : next,
      );
  }
  original[INTERNAL].preservedXml.splice(0, Infinity, ...fragments.values());
  original.protection = patchModel(original.protection, before.protection, after.protection);
  original.fullCalcOnLoad =
    patchModel(original.fullCalcOnLoad, before.fullCalcOnLoad, after.fullCalcOnLoad) ?? false;
  Object.assign(original.view, patchModel(original.view, before.view, after.view));
  if (active !== undefined) original.view.activeTab = ordered.indexOf(active);
  original[INTERNAL].restoreDefinedNames(
    patchKeyed(
      original.definedNames,
      before.definedNames,
      after.definedNames,
      (name) => `${name.scope ?? ''}:${name.name}`,
    ),
  );
  const cacheDiagnostics: import('../../core/chart-cache.ts').ChartCacheDiagnostic[] = [];
  const bookViews = mergeBookViews(
    originalMarkup.bookViews,
    beforeMarkup.bookViews,
    afterMarkup.bookViews,
  );
  const data = writePackage(original, {
    chartCacheDiagnostics: cacheDiagnostics,
    markup: {
      sheets: markup,
      sheetIds: sheetIdsOf(ordered, originalMarkup),
      ...(bookViews === undefined ? {} : {bookViews}),
    },
  });
  diagnostics.push(
    ...cacheDiagnostics.map((item) => ({
      code: 'chart-cache-retained' as const,
      sheet: item.sheet,
      message: `Kept chart cache for ${item.formula}: ${item.reason}.`,
    })),
  );
  return {data, diagnostics};
}
