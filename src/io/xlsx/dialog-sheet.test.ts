import assert from 'node:assert/strict';
import {test} from 'node:test';

import {strToU8, unzipSync, zipSync} from 'fflate';

import {Workbook} from '../../core/workbook.ts';
import {AuthoringError} from '../../errors.ts';
import {mergeXlsxEdits} from './merge-edits.ts';
import {
  assertRelationshipsWired,
  captureIn,
  partMatching,
  partText,
  patchParts,
} from './package.test-support.ts';
import {readXlsx} from './read.ts';
import {writeXlsx} from './write.ts';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const DIALOG =
  '<dialogsheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="' +
  `${REL}"><sheetViews><sheetView showRowColHeaders="0" workbookViewId="0"/></sheetViews>` +
  '<sheetFormatPr defaultColWidth="1" defaultRowHeight="5.25" customHeight="1"/><sheetProtection sheet="1"/>' +
  '<legacyDrawing r:id="rId1"/></dialogsheet>';
const VML =
  '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:x="urn:schemas-microsoft-com:office:excel">' +
  '<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Dialog"/></v:shape></xml>';

// Excel's own shape of a dialog sheet between two worksheets, with a note on the last one so that the
// writer has a VML part of its own.
function withDialog(): Uint8Array {
  const workbook = new Workbook();
  for (const name of ['First', 'Dialog', 'Last'])
    workbook.addWorksheet(name).getCell('A1').value = name;
  workbook.requireWorksheet('Last').getCell('A1').note = 'note';
  const pkg = patchParts(writeXlsx(workbook), {
    'xl/_rels/workbook.xml.rels': (xml) =>
      xml.replace(
        `${REL}/worksheet" Target="worksheets/sheet2.xml"`,
        `${REL}/dialogsheet" Target="dialogsheets/sheet1.xml"`,
      ),
    '[Content_Types].xml': (xml) =>
      xml.replace(
        /<Override PartName="\/xl\/worksheets\/sheet2.xml" ContentType="[^"]*"\/>/,
        '<Override PartName="/xl/dialogsheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml"/>',
      ),
  });
  return zipSync({
    ...unzipSync(pkg),
    'xl/dialogsheets/sheet1.xml': strToU8(DIALOG),
    'xl/dialogsheets/_rels/sheet1.xml.rels': strToU8(
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        `<Relationship Id="rId1" Type="${REL}/vmlDrawing" Target="../drawings/vmlDrawing9.vml"/></Relationships>`,
    ),
    'xl/drawings/vmlDrawing9.vml': strToU8(VML),
  });
}

function assertDialog(pkg: Uint8Array, names: readonly string[], dialog = 'Dialog'): void {
  assertRelationshipsWired(pkg);
  const workbook = readXlsx(pkg);
  assert.deepEqual(
    workbook.worksheets.map((sheet) => sheet.name),
    names,
  );
  for (const sheet of workbook.worksheets)
    assert.equal(sheet.kind, sheet.name === dialog ? 'dialogsheet' : 'worksheet');
  assert.equal(partText(pkg, 'xl/dialogsheets/sheet1.xml'), DIALOG);
  assert.match(
    partText(pkg, '[Content_Types].xml'),
    /PartName="\/xl\/dialogsheets\/sheet1.xml" ContentType="[^"]*dialogsheet\+xml"/,
  );
  const id = captureIn(
    partText(pkg, 'xl/workbook.xml'),
    new RegExp(`<sheet name="${dialog.replace(/[()]/g, '\\$&')}"[^>]* r:id="([^"]+)"`),
  );
  assert.match(
    partText(pkg, 'xl/_rels/workbook.xml.rels'),
    new RegExp(`Id="${id}" Type="[^"]*/dialogsheet" Target="dialogsheets/sheet1.xml"`),
  );
  const vml = captureIn(
    partText(pkg, 'xl/dialogsheets/_rels/sheet1.xml.rels'),
    /Target="\.\.\/([^"]+)"/,
  );
  assert.equal(partText(pkg, `xl/${vml}`), VML);
}

test('a dialog sheet is written back as it was read', () => {
  assertDialog(writeXlsx(readXlsx(withDialog())), ['First', 'Dialog', 'Last']);
});

test('the selected mark of a dialog sheet follows the active sheet', () => {
  const workbook = readXlsx(withDialog());
  workbook.view.activeTab = 1;
  const pkg = writeXlsx(workbook);
  assert.match(partText(pkg, 'xl/dialogsheets/sheet1.xml'), /<sheetView tabSelected="1" /);
  const other = readXlsx(pkg);
  other.view.activeTab = 0;
  assert.equal(partText(writeXlsx(other), 'xl/dialogsheets/sheet1.xml'), DIALOG);
});

const mapping = (names: readonly string[]) =>
  names.map((name) => ({name, originalName: name, baselineName: name}));

// An editor that shows a dialog sheet as an empty grid, and one that leaves it out.
function editor(
  names: readonly string[],
  change: (workbook: Workbook) => void = () => {},
): Uint8Array {
  const workbook = new Workbook();
  for (const name of names) {
    const sheet = workbook.addWorksheet(name);
    if (name !== 'Dialog') sheet.getCell('A1').value = name;
  }
  change(workbook);
  return writeXlsx(workbook);
}

test('a merge keeps a dialog sheet the editor shows as an empty grid', () => {
  const names = ['First', 'Dialog', 'Last'];
  const {data} = mergeXlsxEdits(
    withDialog(),
    editor(names),
    editor(names, (workbook) => {
      workbook.requireWorksheet('Last').getCell('B2').value = 'edited';
    }),
    {sheets: mapping(names)},
  );
  assertDialog(data, names);
});

test('a dialog sheet given a cell becomes the worksheet the cell needs', () => {
  const names = ['First', 'Dialog', 'Last'];
  const {data, diagnostics} = mergeXlsxEdits(
    withDialog(),
    editor(names),
    editor(names, (workbook) => {
      workbook.requireWorksheet('Dialog').getCell('B2').value = 'typed';
    }),
    {sheets: mapping(names)},
  );
  assertRelationshipsWired(data);
  const sheet = readXlsx(data).requireWorksheet('Dialog');
  assert.equal(sheet.kind, 'worksheet');
  assert.equal(sheet.getCell('B2').value, 'typed');
  assert.ok(diagnostics.some((item) => item.sheet === 'Dialog'));
});

test('a merge keeps a dialog sheet the editor never showed, in its place', () => {
  const baseline = editor(['First', 'Last']);
  const same = mergeXlsxEdits(withDialog(), baseline, baseline, {
    sheets: mapping(['First', 'Last']),
  });
  assertDialog(same.data, ['First', 'Dialog', 'Last']);
  assert.deepEqual(same.diagnostics, []);

  const moved = mergeXlsxEdits(
    withDialog(),
    baseline,
    editor(['Last', 'First', 'Dialog'], (workbook) => {
      workbook.requireWorksheet('Dialog').getCell('A1').value = 'new';
      workbook.view.activeTab = 1;
    }),
    {sheets: [...mapping(['Last', 'First']), {name: 'Dialog'}]},
  );
  assertDialog(moved.data, ['Last', 'First', 'Dialog (2)', 'Dialog'], 'Dialog (2)');
  assert.equal(readXlsx(moved.data).view.activeTab, 1);
});

test('the sheet a merge opens on is told by the sheet, not by its number among those shown', () => {
  const baseline = editor(['First', 'Last']);
  const {data} = mergeXlsxEdits(
    withDialog(),
    baseline,
    editor(['First', 'Last'], (workbook) => {
      workbook.view.activeTab = 1;
    }),
    {sheets: mapping(['First', 'Last'])},
  );
  assert.equal(readXlsx(data).view.activeTab, 2);
});

test('a dialog sheet the editor showed and no longer has is deleted', () => {
  const {data} = mergeXlsxEdits(
    withDialog(),
    editor(['First', 'Dialog', 'Last']),
    editor(['First', 'Last']),
    {sheets: mapping(['First', 'Last'])},
  );
  assert.deepEqual(
    readXlsx(data).worksheets.map((sheet) => sheet.name),
    ['First', 'Last'],
  );
  assert.throws(() => partMatching(data, /dialogsheets/));
});

test('a dialog sheet cannot be authored, and its copy without the part is a grid', () => {
  const workbook = readXlsx(withDialog());
  const copy = new Workbook();
  copy.addWorksheet('Copy').model = workbook.requireWorksheet('Dialog').model;
  assert.equal(copy.requireWorksheet('Copy').kind, 'worksheet');
  copy.requireWorksheet('Copy').kind = 'dialogsheet';
  assert.throws(() => writeXlsx(copy), AuthoringError);
  workbook.requireWorksheet('Dialog').getCell('A1').value = 1;
  assert.throws(() => writeXlsx(workbook), AuthoringError);
});
