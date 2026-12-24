import type {Worksheet} from '../../core/worksheet.ts';
import {AuthoringError} from '../../errors.ts';
import {localName} from '../../xml/xml-scan.ts';
import {xmlChild, xmlChildren, xmlSerialize, xmlTree, type XmlNode} from '../../xml/xml-tree.ts';
import {XML_DECLARATION} from '../../xml/xml.ts';
import {RELATIONSHIPS_NS} from '../opc/namespaces.ts';
import {relsPathFor, resolveRelativePart} from '../opc/part-paths.ts';
import {SPREADSHEETML_NS} from './namespaces.ts';
import type {PackageMarkupEdit} from './source-markup.ts';

// What a chart sheet's part may hold, in schema order. The element names are a worksheet's; three of them
// have a shorter list of attributes, and the rest of a worksheet's children have no place in one.
const CHILDREN = [
  'sheetPr',
  'sheetViews',
  'sheetProtection',
  'customSheetViews',
  'pageMargins',
  'pageSetup',
  'headerFooter',
  'drawing',
  'legacyDrawing',
  'legacyDrawingHF',
  'picture',
  'webPublishItems',
  'extLst',
];
const ATTRIBUTES: Readonly<Record<string, ReadonlySet<string>>> = {
  sheetPr: new Set(['published', 'codeName']),
  sheetView: new Set(['tabSelected', 'zoomScale', 'workbookViewId', 'zoomToFit']),
  pageSetup: new Set([
    'paperSize',
    'paperHeight',
    'paperWidth',
    'firstPageNumber',
    'orientation',
    'usePrinterDefaults',
    'blackAndWhite',
    'draft',
    'useFirstPageNumber',
    'horizontalDpi',
    'verticalDpi',
    'copies',
    'r:id',
  ]),
};

function admitted(node: XmlNode): XmlNode {
  const name = localName(node.name),
    allowed = ATTRIBUTES[name];
  return {
    ...node,
    attrs:
      allowed === undefined
        ? node.attrs
        : Object.fromEntries(Object.entries(node.attrs).filter(([key]) => allowed.has(key))),
    children:
      name === 'sheetPr'
        ? xmlChildren(node, 'tabColor')
        : name === 'sheetViews'
          ? xmlChildren(node, 'sheetView').map(admitted)
          : name === 'sheetView'
            ? xmlChildren(node, 'extLst')
            : node.children,
  };
}

function chartSheetXml(
  worksheet: XmlNode,
  source: ReadonlyMap<string, unknown> | undefined,
): string {
  const children = CHILDREN.flatMap((name) =>
    xmlChildren(worksheet)
      .filter((child) => localName(child.name) === name)
      .map(admitted),
  );
  const views = children.find((child) => localName(child.name) === 'sheetViews');
  // A new chart sheet fills its window, as one Excel makes does. One read from a file has its own zoom.
  if (!source?.has('sheetViews'))
    for (const view of views === undefined ? [] : xmlChildren(views, 'sheetView'))
      view.attrs.zoomToFit = '1';
  return (
    XML_DECLARATION +
    xmlSerialize({
      name: 'chartsheet',
      attrs: {
        ...worksheet.attrs,
        xmlns: SPREADSHEETML_NS,
        'xmlns:r': RELATIONSHIPS_NS,
      },
      children: children.filter(
        // The model's protection is a worksheet's: it cannot say what a chart sheet locks.
        (child) => localName(child.name) !== 'sheetProtection' || source?.has('sheetProtection'),
      ),
    })
  );
}

/** Chart sheets share the chart/drawing allocator, then replace the grid-shaped sheet container. */
export function appendChartSheets(
  parts: Record<string, Uint8Array>,
  sheets: readonly Worksheet[],
  markup?: PackageMarkupEdit,
): void {
  const decoder = new TextDecoder(),
    encoder = new TextEncoder();
  const read = (path: string) => xmlTree(decoder.decode(parts[path]));
  const write = (path: string, xml: string) => {
    parts[path] = encoder.encode(xml);
  };
  for (const [index, sheet] of sheets.entries()) {
    if (sheet.kind !== 'chartsheet') continue;
    // A chart of a kind the model does not read stays in the drawing the sheet kept whole.
    const keptDrawing = sheet.preservedReferences.some((ref) => ref.element === 'drawing');
    if (sheet.rowCount > 0 || (sheet.charts.length !== 1 && !keptDrawing))
      throw new AuthoringError('a chart sheet must contain exactly one chart and no cells');
    const oldPath = `xl/worksheets/sheet${index + 1}.xml`,
      path = `xl/chartsheets/sheet${index + 1}.xml`;
    const old = read(oldPath),
      drawing = xmlChild(old, 'drawing');
    if (!drawing) throw new AuthoringError('chart sheet drawing is missing');
    write(path, chartSheetXml(old, markup?.sheets.get(sheet)?.elements));
    const rels = parts[relsPathFor(oldPath)];
    if (rels) parts[relsPathFor(path)] = rels;
    if (rels) {
      const drawingRel = xmlChildren(xmlTree(decoder.decode(rels)), 'Relationship').find(
        (rel) => rel.attrs.Type === `${RELATIONSHIPS_NS}/drawing`,
      );
      if (drawingRel?.attrs.Target) {
        const drawingPath = resolveRelativePart(oldPath, drawingRel.attrs.Target),
          tree = read(drawingPath);
        for (const anchor of xmlChildren(tree)) {
          // One anchored to the page already lies where the file put it.
          if (localName(anchor.name) === 'absoluteAnchor') continue;
          if (!xmlChild(anchor, 'graphicFrame') && !xmlChild(anchor, 'AlternateContent')) continue;
          const extent = xmlChild(anchor, 'ext') ?? {
            name: 'xdr:ext',
            attrs: {cx: '9144000', cy: '5715000'},
            children: [],
          };
          anchor.name = 'xdr:absoluteAnchor';
          delete anchor.attrs.editAs;
          anchor.children = [
            {name: 'xdr:pos', attrs: {x: '0', y: '0'}, children: []},
            extent,
            ...xmlChildren(anchor).filter(
              (child) => !['from', 'to', 'ext'].includes(child.name.split(':').at(-1) ?? ''),
            ),
          ];
        }
        write(drawingPath, XML_DECLARATION + xmlSerialize(tree));
      }
    }
    delete parts[oldPath];
    delete parts[relsPathFor(oldPath)];
    const workbookRels = read('xl/_rels/workbook.xml.rels');
    for (const rel of xmlChildren(workbookRels, 'Relationship'))
      if (rel.attrs.Target === `worksheets/sheet${index + 1}.xml`) {
        rel.attrs.Target = `chartsheets/sheet${index + 1}.xml`;
        rel.attrs.Type = `${RELATIONSHIPS_NS}/chartsheet`;
      }
    write('xl/_rels/workbook.xml.rels', XML_DECLARATION + xmlSerialize(workbookRels));
    const types = read('[Content_Types].xml');
    for (const type of xmlChildren(types, 'Override'))
      if (type.attrs.PartName === `/${oldPath}`) {
        type.attrs.PartName = `/${path}`;
        type.attrs.ContentType =
          'application/vnd.openxmlformats-officedocument.spreadsheetml.chartsheet+xml';
      }
    write('[Content_Types].xml', XML_DECLARATION + xmlSerialize(types));
  }
}
