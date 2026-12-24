// Excel shows the built-in formats 14, 22, 27 to 36 and 50 to 58 by the reader's regional settings, and a
// custom format as its code says. So which of the two a cell has is part of its look (ECMA-376 18.8.30).
import assert from 'node:assert/strict';
import {readFileSync} from 'node:fs';
import {test} from 'node:test';

import {Workbook} from '../../core/workbook.ts';
import {mergeXlsxEdits} from './merge-edits.ts';
import {captureIn, partText, patchParts, SHEET1} from './package.test-support.ts';
import {readXlsx} from './read.ts';
import {writeXlsx} from './write.ts';

// The number format a cell's xf names, and the file's own entry for it if there is one.
function formatOf(pkg: Uint8Array, address: string): {id: number; code: string | undefined} {
  const styles = partText(pkg, 'xl/styles.xml');
  const index = Number(
    captureIn(partText(pkg, SHEET1), new RegExp(`<c r="${address}" s="(\\d+)"`)),
  );
  const xfs = captureIn(styles, /<cellXfs[^>]*>(.*?)<\/cellXfs>/s);
  const id = Number([...xfs.matchAll(/<xf [^>]*?numFmtId="(\d+)"/g)][index]?.[1]);
  return {id, code: new RegExp(`<numFmt numFmtId="${id}" formatCode="([^"]*)"`).exec(styles)?.[1]};
}

function merged(original: Uint8Array): Uint8Array {
  const baseline = writeXlsx(readXlsx(original));
  const editor = readXlsx(baseline);
  const sheet = editor.worksheets[0];
  assert.ok(sheet);
  sheet.getCell('Z99').value = 'edited';
  return mergeXlsxEdits(original, baseline, writeXlsx(editor), {
    sheets: editor.worksheets.map(({name}) => ({name, originalName: name, baselineName: name})),
  }).data;
}

test('a short date of a file made by Excel keeps following the regional settings', () => {
  const original = readFileSync(
    new URL(
      '../../../test/corpus/fixtures/date-serial-1900-epoch-leap-year/serials.xlsx',
      import.meta.url,
    ),
  );
  assert.equal(formatOf(original, 'A60').id, 14);
  for (const result of [writeXlsx(readXlsx(original)), merged(original)])
    assert.deepEqual(formatOf(result, 'A60'), {id: 14, code: undefined});
});

// A1 to A6 with the ids given, over the entries given.
function formatted(ids: readonly number[], entries: string): Uint8Array {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Data');
  ids.forEach((_, index) => {
    sheet.getCell(`A${index + 1}`).value = 45000;
  });
  return patchParts(writeXlsx(workbook), {
    'xl/styles.xml': (xml) =>
      xml
        .replace(/(<styleSheet[^>]*>)/, `$1<numFmts count="1">${entries}</numFmts>`)
        .replace(
          /<cellXfs.*<\/cellXfs>/,
          `<cellXfs count="${ids.length + 1}"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>${ids
            .map(
              (id) =>
                `<xf numFmtId="${id}" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>`,
            )
            .join('')}</cellXfs>`,
        ),
    [SHEET1]: (xml) => xml.replace(/<c r="A(\d+)"/g, (cell, row: string) => `${cell} s="${row}"`),
  });
}

test('a custom format with the code of a built-in one stays custom beside it', () => {
  const original = formatted([14, 170, 36, 27], '<numFmt numFmtId="170" formatCode="mm-dd-yy"/>');
  let pkg = original;
  for (let round = 0; round < 2; round++) {
    pkg = round === 0 ? writeXlsx(readXlsx(pkg)) : merged(pkg);
    assert.deepEqual(formatOf(pkg, 'A1'), {id: 14, code: undefined});
    assert.equal(formatOf(pkg, 'A2').code, 'mm-dd-yy');
    assert.equal(formatOf(pkg, 'A3').id, 36);
    assert.equal(formatOf(pkg, 'A4').id, 27);
  }
});

test('a built-in id a file declares anew has the code it was given', () => {
  const pkg = writeXlsx(
    readXlsx(formatted([14, 4], '<numFmt numFmtId="14" formatCode="yyyy/mm"/>')),
  );
  assert.equal(formatOf(pkg, 'A1').code, 'yyyy/mm');
  assert.deepEqual(formatOf(pkg, 'A2'), {id: 4, code: undefined});
  const same = writeXlsx(
    readXlsx(formatted([14], '<numFmt numFmtId="14" formatCode="mm-dd-yy"/>')),
  );
  assert.deepEqual(formatOf(same, 'A1'), {id: 14, code: undefined});
});

test('the spelling goes with a copied style and ends with another format', () => {
  const workbook = readXlsx(formatted([170], '<numFmt numFmtId="170" formatCode="mm-dd-yy"/>'));
  const sheet = workbook.requireWorksheet('Data');
  for (const address of ['B1', 'C1', 'D1']) sheet.getCell(address).value = 45000;
  sheet.getCell('B1').style = sheet.getCell('A1').style;
  sheet.getCell('C1').numFmt = 'mm-dd-yy';
  sheet.getCell('D1').style = sheet.getCell('A1').style;
  sheet.getCell('D1').numFmt = '0.00';
  const pkg = writeXlsx(workbook);
  assert.equal(formatOf(pkg, 'B1').code, 'mm-dd-yy');
  assert.equal(formatOf(pkg, 'C1').id, 14);
  assert.equal(formatOf(pkg, 'D1').id, 2);
});

test('columns name built-in formats by their id', () => {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Data');
  sheet.getColumn(1).numFmt = 'mm-dd-yy';
  sheet.getCell('A1').value = 45000;
  const pkg = writeXlsx(workbook);
  assert.equal(formatOf(pkg, 'A1').id, 14);
  assert.doesNotMatch(partText(pkg, 'xl/styles.xml'), /<numFmts/);
  assert.equal(readXlsx(pkg).requireWorksheet('Data').getColumn(1).numFmt, 'mm-dd-yy');
});
