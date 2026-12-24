import assert from 'node:assert/strict';
import {readdirSync, readFileSync} from 'node:fs';
import {test} from 'node:test';

import {Workbook} from '../../core/workbook.ts';
import {xmlChildren, xmlTree, type XmlNode} from '../../xml/xml-tree.ts';
import {mergeXlsxEdits} from './merge-edits.ts';
import {assertRelationshipsWired, partsOf, patchParts} from './package.test-support.ts';
import {readXlsx} from './read.ts';
import {writeXlsx} from './write.ts';

const DRAWING = 'xl/drawings/drawing1.xml';
const ANCHOR = {tl: {col: 0, row: 0}, ext: {width: 60, height: 30}};

// How a source spells a shape: `own` is formatting no editor here shows, so it tells which one it was.
interface Drawn {
  readonly id: number;
  readonly name?: string;
  readonly at: number;
  readonly own?: string;
  readonly text?: string;
}

const body = ({id, name = 'Rect', at, own, text = ''}: Drawn): string =>
  `<xdr:sp macro="" textlink=""><xdr:nvSpPr><xdr:cNvPr id="${id}" name="${name}"${own === undefined ? '' : ` descr="${own}"`}/><xdr:cNvSpPr/></xdr:nvSpPr>` +
  `<xdr:spPr><a:xfrm><a:off x="0" y="${at}"/><a:ext cx="9" cy="9"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr><xdr:txBody><a:bodyPr/><a:p><a:r><a:t>${text}</a:t></a:r></a:p></xdr:txBody></xdr:sp>`;

const point = (tag: string, row: number): string =>
  `<xdr:${tag}><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:${tag}>`;

const twoCell = (shape: Drawn, content = body(shape)): string =>
  `<xdr:twoCellAnchor editAs="oneCell">${point('from', shape.at)}${point('to', shape.at + 2)}${content}<xdr:clientData/></xdr:twoCellAnchor>`;

const oneCell = (shape: Drawn): string =>
  `<xdr:oneCellAnchor>${point('from', shape.at)}<xdr:ext cx="600000" cy="300000"/>${body(shape)}<xdr:clientData fLocksWithSheet="0"/></xdr:oneCellAnchor>`;

const absolute = (shape: Drawn): string =>
  `<xdr:absoluteAnchor><xdr:pos x="0" y="${shape.at}"/><xdr:ext cx="600000" cy="300000"/>${body(shape)}<xdr:clientData/></xdr:absoluteAnchor>`;

// A workbook whose sheet has a drawing of exactly these anchors.
function drawn(anchors: readonly string[]): Uint8Array {
  const workbook = new Workbook();
  workbook.addWorksheet('Data').addShape({text: 'x'}, ANCHOR);
  return patchParts(writeXlsx(workbook), {
    [DRAWING]: (xml) =>
      xml.replace(/(<xdr:wsDr[^>]*>).*(<\/xdr:wsDr>)/s, `$1${anchors.join('')}$2`),
  });
}

const sheets = [{name: 'Data', originalName: 'Data', baselineName: 'Data'}];

function merged(source: Uint8Array, before: Uint8Array, after: Uint8Array): Uint8Array {
  const {data} = mergeXlsxEdits(source, before, after, {sheets});
  assertRelationshipsWired(data);
  return data;
}

const drawingOf = (pkg: Uint8Array): string =>
  Object.entries(partsOf(pkg)).find(([path]) => /^xl\/drawings\/[^/]+\.xml$/.test(path))?.[1] ?? '';

const all = (xml: string, pattern: RegExp): string[] =>
  [...xml.matchAll(pattern)].map((match) => match[1] ?? '');

// The own mark of every object left, in the order they are drawn.
const marks = (pkg: Uint8Array): string[] =>
  all(drawingOf(pkg), /<xdr:cNvPr [^>]*descr="([^"]*)"/g);
const rowsOf = (pkg: Uint8Array): string[] =>
  all(drawingOf(pkg), /<xdr:from>.*?<xdr:row>(\d+)<\/xdr:row>/gs);

function assertUniqueIds(pkg: Uint8Array): void {
  const ids = all(drawingOf(pkg), /<xdr:cNvPr [^>]*?\bid="([^"]*)"/g);
  assert.equal(new Set(ids).size, ids.length, ids.join());
}

// Four copies of one shape, all called alike, as copying in Excel leaves them.
const FOUR: readonly Drawn[] = [0, 1, 2, 3].map((index) => ({id: index + 2, at: index * 5}));
const SOURCE = drawn(FOUR.map((shape, index) => twoCell({...shape, own: `own${index}`})));

test('copies of a shape under one name all survive a merge', () => {
  for (const pkg of [writeXlsx(readXlsx(SOURCE)), SOURCE])
    assert.deepEqual(marks(merged(SOURCE, pkg, pkg)), ['own0', 'own1', 'own2', 'own3']);
});

// What an editor does to a drawing, with ids kept, and with ids handed out anew at each save.
const editors: Readonly<Record<string, (shapes: readonly Drawn[]) => Uint8Array>> = {
  'keeping ids': (shapes) => drawn(shapes.map((shape) => twoCell(shape))),
  'numbering anew': (shapes) =>
    drawn(shapes.map((shape, index) => twoCell({...shape, id: index + 1}))),
};
const pick = (...indexes: number[]): Drawn[] => indexes.flatMap((index) => FOUR[index] ?? []);

for (const [editor, save] of Object.entries(editors)) {
  const edit = (after: readonly Drawn[]): Uint8Array => {
    const result = merged(SOURCE, save(FOUR), save(after));
    assertUniqueIds(result);
    return result;
  };

  test(`among shapes of one name the one removed goes, by an editor ${editor}`, () => {
    assert.deepEqual(marks(edit(pick(0, 2, 3))), ['own0', 'own2', 'own3']);
    assert.deepEqual(marks(edit(pick(3))), ['own3']);
    assert.deepEqual(marks(edit([])), []);
  });

  test(`among shapes of one name the one moved moves, by an editor ${editor}`, () => {
    const result = edit(FOUR.map((shape, index) => (index === 1 ? {...shape, at: 40} : shape)));
    assert.deepEqual(marks(result), ['own0', 'own1', 'own2', 'own3']);
    assert.deepEqual(rowsOf(result), ['0', '40', '10', '15']);
  });

  test(`among shapes of one name one is removed and another moved, by an editor ${editor}`, () => {
    const result = edit([
      ...pick(1),
      ...pick(2).map((shape) => ({...shape, at: 40})),
      ...pick(3).map((shape) => ({...shape, text: 'said'})),
    ]);
    assert.equal(rowsOf(result).join(), '5,40,15');
    assert.deepEqual(marks(result).slice(-1), ['own3']);
    assert.match(drawingOf(result), /descr="own3".*said/s);
  });

  test(`a copy put among shapes of one name is added there, by an editor ${editor}`, () => {
    const result = edit([...pick(0), {id: 9, at: 60, text: 'copy'}, ...pick(1, 2, 3)]);
    assert.deepEqual(marks(result), ['own0', 'own1', 'own2', 'own3']);
    assert.deepEqual(rowsOf(result), ['0', '60', '5', '10', '15']);
  });

  test(`shapes of one name are drawn in the order the editor puts them, by an editor ${editor}`, () => {
    assert.deepEqual(marks(edit(pick(3, 0, 1, 2))), ['own3', 'own0', 'own1', 'own2']);
  });
}

test('a shape the editor does not show stays where it is drawn', () => {
  const save = editors['numbering anew'];
  assert.ok(save);
  const result = merged(SOURCE, save(pick(0, 1, 3)), save(pick(1, 3)));
  assert.deepEqual(marks(result), ['own1', 'own2', 'own3']);
});

test('shapes that share an id, or have none, are all written back', () => {
  const source = drawn(FOUR.map((shape, index) => twoCell({...shape, id: 7, own: `own${index}`})));
  const without = patchParts(source, {[DRAWING]: (xml) => xml.replaceAll(' id="7"', '')});
  for (const pkg of [source, without]) {
    const workbook = readXlsx(pkg);
    assert.equal(marks(writeXlsx(workbook)).length, 4);
    workbook.requireWorksheet('Data').removeShape(1);
    assert.deepEqual(marks(writeXlsx(workbook)), ['own0', 'own2', 'own3']);
    const once = writeXlsx(readXlsx(pkg));
    assert.deepEqual(marks(merged(pkg, once, once)), ['own0', 'own1', 'own2', 'own3']);
  }
});

const group = (members: readonly Drawn[], id = 20): string =>
  twoCell(
    {id, at: 3},
    `<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="${id}" name="Group ${id}"/><xdr:cNvGrpSpPr/></xdr:nvGrpSpPr><xdr:grpSpPr/>${members.map(body).join('')}</xdr:grpSp>`,
  );

test('the members of a group are told apart like shapes outside of it', () => {
  const said = FOUR.map((shape, index) => ({...shape, text: `text${index}`}));
  const source = drawn([group(said.map((shape, index) => ({...shape, own: `own${index}`})))]);
  const renumbered = (shapes: readonly Drawn[]): Uint8Array =>
    drawn([
      group(
        shapes.map((shape, index) => ({...shape, id: index + 1})),
        shapes.length + 1,
      ),
    ]);
  const [first, , third, fourth] = said;
  assert.ok(first && third && fourth);

  const result = merged(
    source,
    renumbered(said),
    renumbered([third, {id: 0, at: 90, text: 'new'}, {...first, text: 'changed'}, fourth]),
  );
  assertUniqueIds(result);
  const xml = drawingOf(result);
  assert.deepEqual(marks(result), ['own2', 'own0', 'own3']);
  assert.match(xml, /name="Group 20"/);
  assert.deepEqual(all(xml, /<a:t>([^<]*)<\/a:t>/g), ['text2', 'new', 'changed', 'text3']);
});

test('a connector stays on the shapes it joins', () => {
  const connector = (id: number, from: number, to: number, own = ''): string =>
    twoCell(
      {id, at: 30},
      `<xdr:cxnSp macro=""><xdr:nvCxnSpPr><xdr:cNvPr id="${id}" name="Line"${own}/><xdr:cNvCxnSpPr><a:stCxn id="${from}" idx="0"/><a:endCxn id="${to}" idx="1"/></xdr:cNvCxnSpPr></xdr:nvCxnSpPr><xdr:spPr/></xdr:cxnSp>`,
    );
  const own = FOUR.map((shape, index) =>
    twoCell({...shape, id: shape.id + 10, own: `own${index}`}),
  );
  const source = drawn([...own, connector(30, 13, 15, ' descr="line"')]);
  const before = drawn([
    ...FOUR.map((shape, index) => twoCell({...shape, id: index + 1})),
    connector(5, 2, 4),
  ]);
  const after = drawn([
    ...pick(1, 2, 3).map((shape, index) => twoCell({...shape, id: index + 1})),
    twoCell({id: 4, at: 50, own: 'added'}),
    connector(5, 1, 4),
  ]);
  const xml = drawingOf(merged(source, before, after));
  assert.match(xml, /<a:stCxn id="13"/);
  const added = /<xdr:cNvPr id="(\d+)"[^>]*descr="added"/.exec(xml)?.[1];
  assert.match(xml, new RegExp(`<a:endCxn id="${added}"`));
});

test('a place taken from another kind of anchor is taken whole', () => {
  const shape = {id: 2, at: 4, own: 'own'};
  const plain = {id: 1, at: 4};
  const children = (pkg: Uint8Array): [string, string[]] => {
    const anchor = xmlChildren(xmlTree(drawingOf(pkg)))[0];
    assert.ok(anchor);
    return [anchor.name, xmlChildren(anchor).map(({name}) => name)];
  };
  const spelled = {oneCell, twoCell, absolute};
  const expected = {
    oneCell: ['xdr:oneCellAnchor', ['xdr:from', 'xdr:ext', 'xdr:sp', 'xdr:clientData']],
    twoCell: ['xdr:twoCellAnchor', ['xdr:from', 'xdr:to', 'xdr:sp', 'xdr:clientData']],
    absolute: ['xdr:absoluteAnchor', ['xdr:pos', 'xdr:ext', 'xdr:sp', 'xdr:clientData']],
  } as const;
  const kinds = ['oneCell', 'twoCell', 'absolute'] as const;
  for (const own of kinds)
    for (const other of kinds) {
      const source = drawn([spelled[own](shape)]);
      const before = drawn([spelled[other](plain)]);
      assert.deepEqual(children(merged(source, before, before)), expected[own]);
      const result = merged(source, before, drawn([spelled[other]({...plain, at: 9})]));
      assert.deepEqual(children(result), expected[other], `${own} moved as ${other}`);
      assert.deepEqual(marks(result), ['own']);
      assert.equal(/editAs=/.test(drawingOf(result)), other === 'twoCell');
      if (own === 'oneCell') assert.match(drawingOf(result), /fLocksWithSheet="0"/);
    }
});

const picture = (byte: number): {buffer: Uint8Array; extension: string} => ({
  buffer: new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10, byte]),
  extension: 'png',
});

// Pictures at the rows given, each showing the image its number names.
function pictured(images: readonly {readonly show: number; readonly at: number}[]): Uint8Array {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Data');
  for (const {show, at} of images)
    sheet.addImage(workbook.addImage(picture(show)), {
      tl: {col: 1, row: at},
      ext: {width: 40, height: 30},
    });
  return writeXlsx(workbook);
}

const shown = (pkg: Uint8Array): (number | undefined)[] => {
  const workbook = readXlsx(pkg);
  return workbook
    .requireWorksheet('Data')
    .images.map(({imageId}) => workbook.getImage(imageId)?.data.at(-1));
};

test('a change to one picture leaves the effects of the others and what the editor does not show', () => {
  const images = [1, 2, 1, 3].map((show, index) => ({show, at: index * 5}));
  let count = 0;
  const source = patchParts(pictured(images), {
    [DRAWING]: (xml) =>
      xml
        .replace(/ descr="[^"]*"/g, '')
        .replace(/<xdr:cNvPr /g, (tag) => `${tag}descr="own${count++}" `)
        .replace(/ name="[^"]*"/g, ' name="Picture"'),
  });
  assert.deepEqual(marks(source), ['own0', 'own1', 'own2', 'own3']);
  const seen = images.slice(0, 3);
  const [first, second, third] = seen;
  assert.ok(first && second && third);
  const result = merged(
    source,
    pictured(seen),
    pictured([second, {...third, at: 30}, {show: 9, at: 40}]),
  );
  assert.deepEqual(marks(result), ['own1', 'own2', 'own3']);
  assert.deepEqual(shown(result), [2, 1, 3, 9]);
  assert.equal(readXlsx(result).requireWorksheet('Data').images[1]?.anchor.from.row, 30);
});

test('what two sheets are given is not taken for one another, nor for what the source has', () => {
  const book = (show: readonly (number | undefined)[]): Uint8Array => {
    const workbook = new Workbook();
    show.forEach((image, index) => {
      const sheet = workbook.addWorksheet(`S${index}`);
      sheet.addShape({text: `shape${index}`}, ANCHOR);
      if (image !== undefined) sheet.addImage(workbook.addImage(picture(image)), ANCHOR);
    });
    return writeXlsx(workbook);
  };
  const {data} = mergeXlsxEdits(book([1, 2]), book([1, 2]), book([5, 6, 7]), {
    sheets: ['S0', 'S1', 'S2'].map((name, index) =>
      index < 2 ? {name, originalName: name, baselineName: name} : {name},
    ),
  });
  assertRelationshipsWired(data);
  const workbook = readXlsx(data);
  assert.deepEqual(
    workbook.worksheets.map((sheet) => [
      sheet.preservedReferences
        .flatMap(({parts}) => parts)
        .filter(({path}) => path.startsWith('xl/media/'))
        .map(({bytes}) => bytes.at(-1)),
      sheet.shapes.map((shape) => (shape.kind === 'xml' ? /shape\d/.exec(shape.xml)?.[0] : '')),
    ]),
    [
      [[5], ['shape0']],
      [[6], ['shape1']],
      [[7], ['shape2']],
    ],
  );
});

test('the first shape of a sheet that had none is written, and the last one removed leaves no drawing', () => {
  const plain = new Workbook();
  plain.addWorksheet('Data');
  const empty = writeXlsx(plain);
  const added = merged(empty, empty, drawn([twoCell({id: 1, at: 2, own: 'new'})]));
  assert.deepEqual(marks(added), ['new']);
  const removed = merged(added, writeXlsx(readXlsx(added)), empty);
  assert.equal(drawingOf(removed), '');
  assert.equal(readXlsx(removed).requireWorksheet('Data').shapes.length, 0);
});

const chartOf = (at: number, value: number) => ({
  options: {
    type: 'column',
    title: 'Chart',
    series: [{name: 'S', values: {values: [value]}}],
  } as const,
  anchor: {tl: {col: 1, row: at}, ext: {width: 300, height: 200}},
});
function charted(charts: readonly ReturnType<typeof chartOf>[]): Uint8Array {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Data');
  for (const {options, anchor} of charts) sheet.addChart(options, anchor);
  return writeXlsx(workbook);
}

test('of charts of one name the one removed goes', () => {
  const charts = [1, 2, 3].map((value) => chartOf(value * 20, value));
  let count = 0;
  const source = patchParts(charted(charts), {
    'xl/charts/chart1.xml': (xml) =>
      xml.replace('<c:chart>', '<c:roundedCorners val="1"/><c:chart>'),
    [DRAWING]: (xml) => xml.replace(/<xdr:cNvPr /g, (tag) => `${tag}descr="own${count++}" `),
  });
  const result = merged(source, charted(charts), charted(charts.slice(1)));
  assert.deepEqual(marks(result), ['own1', 'own2']);
  assert.deepEqual(
    readXlsx(result)
      .requireWorksheet('Data')
      .charts.map((chart) =>
        chart.kind === 'chart' ? chart.options.series[0]?.values.values[0] : undefined,
      ),
    [2, 3],
  );
});

// Every kind of object a drawing part holds, counted over the whole package.
function objectsIn(pkg: Uint8Array): Record<string, number> {
  const counts: Record<string, number> = {};
  const visit = (node: XmlNode): void => {
    const name = node.name.split(':').at(-1) ?? '';
    if (['sp', 'cxnSp', 'grpSp', 'pic', 'graphicFrame', 'contentPart'].includes(name))
      counts[name] = (counts[name] ?? 0) + 1;
    for (const child of xmlChildren(node)) visit(child);
  };
  for (const [path, xml] of Object.entries(partsOf(pkg)))
    if (/\/drawings?\/?[^/]*\.xml$/i.test(path) && xml.includes('wsDr')) visit(xmlTree(xml));
  return counts;
}

test('no drawing object of any corpus workbook is lost in a merge nobody edited', () => {
  const root = new URL('../../../test/corpus/fixtures/', import.meta.url);
  let drawings = 0;
  for (const file of readdirSync(root, {recursive: true, encoding: 'utf8'})) {
    if (!/\.xls[xm]$/.test(file)) continue;
    const source = new Uint8Array(readFileSync(new URL(file, root)));
    let saved: Uint8Array;
    try {
      saved = writeXlsx(readXlsx(source));
    } catch {
      continue;
    }
    const expected = objectsIn(source);
    if (Object.keys(expected).length === 0) continue;
    drawings++;
    const names = readXlsx(source).worksheets.map(({name}) => ({
      name,
      originalName: name,
      baselineName: name,
    }));
    for (const editor of [source, saved])
      assert.deepEqual(
        objectsIn(mergeXlsxEdits(source, editor, editor, {sheets: names}).data),
        expected,
        file,
      );
  }
  assert.ok(drawings > 0);
});
