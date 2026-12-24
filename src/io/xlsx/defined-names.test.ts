import assert from 'node:assert/strict';
import {test} from 'node:test';

import {Workbook} from '../../core/workbook.ts';
import {partText, patchParts, roundtrip} from './package.test-support.ts';
import {readXlsx} from './read.ts';
import {writeXlsx} from './write.ts';

function workbookXmlOf(workbook: Workbook): string {
  return partText(writeXlsx(workbook), 'xl/workbook.xml');
}

test('a global defined name is written into <definedNames> after <sheets>', () => {
  const wb = new Workbook();
  wb.addWorksheet('S').getCell('A1').value = 1;
  wb.defineName({name: 'TaxRate', refersTo: 'S!$A$1'});
  const xml = workbookXmlOf(wb);
  assert.match(
    xml,
    /<definedNames><definedName name="TaxRate">S!\$A\$1<\/definedName><\/definedNames>/,
  );
  assert.ok(xml.indexOf('<sheets>') < xml.indexOf('<definedNames>'), 'definedNames follows sheets');
});

test('no <definedNames> element is emitted when the workbook has none', () => {
  const wb = new Workbook();
  wb.addWorksheet('S').getCell('A1').value = 1;
  assert.doesNotMatch(workbookXmlOf(wb), /<definedNames/);
});

test('a sheet-scoped name round-trips back to its scope worksheet name', () => {
  const wb = new Workbook();
  wb.addWorksheet('First').getCell('A1').value = 1;
  wb.addWorksheet('Second').getCell('A1').value = 2;
  wb.defineName({name: 'Local', refersTo: 'Second!$A$1', scope: 'Second'});
  const back = roundtrip(wb);
  assert.deepEqual(
    [...back.definedNames],
    [{name: 'Local', refersTo: 'Second!$A$1', scope: 'Second'}],
  );
});

test('a comment and the hidden flag survive the round-trip', () => {
  const wb = new Workbook();
  wb.addWorksheet('S').getCell('A1').value = 1;
  wb.defineName({name: 'Secret', refersTo: 'S!$A$1', comment: 'internal use', hidden: true});
  const back = roundtrip(wb);
  assert.deepEqual(
    [...back.definedNames],
    [{name: 'Secret', refersTo: 'S!$A$1', comment: 'internal use', hidden: true}],
  );
});

test('special characters in the name and formula are escaped and round-trip verbatim', () => {
  const wb = new Workbook();
  wb.addWorksheet("O'Brien & Co").getCell('A1').value = 1;
  wb.defineName({name: 'Ampersand_Name', refersTo: "'O''Brien & Co'!$A$1"});
  const xml = workbookXmlOf(wb);
  assert.match(xml, /&amp;/);
  assert.doesNotMatch(xml, /&(?!(amp|lt|gt|quot|apos);)/);
  const back = roundtrip(wb);
  assert.equal(back.definedNames[0]?.refersTo, "'O''Brien & Co'!$A$1");
});

test('a name defined as a LAMBDA stores _xlfn. and _xlpm. but is modelled plain', () => {
  const wb = new Workbook();
  wb.addWorksheet('S').getCell('A1').value = 1;
  wb.defineName({name: 'Double', refersTo: 'LAMBDA(x,x*2)'});
  const xml = workbookXmlOf(wb);
  assert.match(
    xml,
    /<definedName name="Double">_xlfn\.LAMBDA\(_xlpm\.x,_xlpm\.x\*2\)<\/definedName>/,
  );
  const back = roundtrip(wb);
  assert.deepEqual([...back.definedNames], [{name: 'Double', refersTo: 'LAMBDA(x,x*2)'}]);
});

test('defineName rejects an empty name and an unknown scope', () => {
  const wb = new Workbook();
  wb.addWorksheet('S');
  assert.throws(() => wb.defineName({name: '', refersTo: 'S!$A$1'}), /cannot be empty/);
  assert.throws(
    () => wb.defineName({name: 'X', refersTo: 'S!$A$1', scope: 'Nope'}),
    /unknown worksheet/,
  );
});

test('a localSheetId pointing past the loaded sheets reads back as a global name', () => {
  const wb = new Workbook();
  wb.addWorksheet('S').getCell('A1').value = 1;
  wb.defineName({name: 'N', refersTo: 'S!$A$1'});
  const patched = patchParts(writeXlsx(wb), {
    'xl/workbook.xml': (xml) =>
      xml.replace('<definedName name="N">', '<definedName name="N" localSheetId="9">'),
  });
  const back = readXlsx(patched);
  assert.deepEqual([...back.definedNames], [{name: 'N', refersTo: 'S!$A$1'}]);
});

test('tens of thousands of names are written in one pass over them', () => {
  const wb = new Workbook();
  wb.addWorksheet('S').getCell('A1').value = 1;
  for (let i = 0; i < 30_000; i++) wb.defineName({name: `Name_${i}`, refersTo: `S!$A$${i + 1}`});
  const started = performance.now();
  assert.match(workbookXmlOf(wb), /name="Name_29999"/);
  // Reading every formula against a set of its own took minutes; the bound is only there to tell the two
  // apart on any machine.
  assert.ok(performance.now() - started < 20_000);
});
