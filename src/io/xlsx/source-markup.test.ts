import assert from 'node:assert/strict';
import {test} from 'node:test';

import {strToU8, unzipSync, zipSync} from 'fflate';

import {Workbook} from '../../core/workbook.ts';
import {mergeXlsxEdits} from './merge-edits.ts';
import {
  assertRelationshipsWired,
  captureIn,
  elementIn,
  partMatching,
  partText,
  patchParts,
  SHEET1,
} from './package.test-support.ts';
import {readXlsx} from './read.ts';
import {writeXlsx} from './write.ts';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main';
const X14AC = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac';

// The editor these tests put between the original and the merge keeps what the model holds and nothing else,
// so its baseline has already lost everything the merge has to bring back.
function merged(original: Uint8Array, change: (workbook: Workbook) => void = () => {}): Uint8Array {
  const baseline = writeXlsx(readXlsx(original));
  const editor = readXlsx(baseline);
  change(editor);
  const {data} = mergeXlsxEdits(original, baseline, writeXlsx(editor), {
    sheets: editor.worksheets.map(({name}) => ({name, originalName: name, baselineName: name})),
  });
  assertRelationshipsWired(data);
  return data;
}

function sheeted(change: (workbook: Workbook) => void = () => {}): Uint8Array {
  const workbook = new Workbook();
  workbook.addWorksheet('Data').getCell('A1').value = 'x';
  change(workbook);
  return writeXlsx(workbook);
}

const editCell = (workbook: Workbook): void => {
  workbook.requireWorksheet('Data').getCell('C9').value = 'edited';
};

// Every element between the root and the grid's end that the model holds only in part.
const HEAD =
  '<sheetPr published="0"><outlinePr showOutlineSymbols="0"/><pageSetUpPr autoPageBreaks="0"/></sheetPr>' +
  '<sheetViews><sheetView showRowColHeaders="0" tabSelected="1" view="pageBreakPreview" topLeftCell="B3" zoomScale="70" zoomScaleNormal="85" workbookViewId="0">' +
  '<pane xSplit="1" ySplit="2" topLeftCell="D9" activePane="bottomRight" state="frozen"/>' +
  '<selection pane="topRight" activeCell="B1" sqref="B1"/><selection pane="bottomLeft" activeCell="A3" sqref="A3"/>' +
  '<selection pane="bottomRight" activeCell="E9" sqref="E9:F12"/></sheetView></sheetViews>' +
  '<sheetFormatPr baseColWidth="12" defaultColWidth="14.5" defaultRowHeight="22.5" customHeight="1" zeroHeight="1" x14ac:dyDescent="0.25"/>';
const TAIL =
  '<sheetProtection password="CC1A" objects="1"/>' +
  '<printOptions gridLines="1" gridLinesSet="0"/><pageMargins left="1" right="1" top="1" bottom="1" header="0.5" footer="0.5"/>' +
  '<pageSetup orientation="landscape" horizontalDpi="600" verticalDpi="300" copies="3" errors="NA"/>' +
  '<headerFooter scaleWithDoc="0" alignWithMargins="0"><oddHeader>&amp;CTitle</oddHeader></headerFooter>';

// The elements of a run of markup that holds no element within one of its own name.
function topLevel(markup: string): {readonly name: string; readonly text: string}[] {
  return [...markup.matchAll(/<(\w+)\b[^>]*?(?:\/>|>.*?<\/\1>)/g)].map((match) => ({
    name: match[1] ?? '',
    text: match[0],
  }));
}

const furnished = (): Uint8Array =>
  patchParts(sheeted(), {
    [SHEET1]: (xml) =>
      xml
        .replace(
          '<worksheet ',
          `<worksheet xmlns:x14ac="${X14AC}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x14ac" `,
        )
        .replace(/<sheetViews>.*<\/sheetViews><sheetFormatPr[^>]*>/, HEAD)
        .replace(/<\/sheetData>.*<\/worksheet>/, `</sheetData>${TAIL}</worksheet>`),
  });

test('a merge keeps the sheet settings the model holds only in part', () => {
  const result = merged(furnished(), editCell);
  const xml = partText(result, SHEET1);
  for (const {name, text} of topLevel(HEAD + TAIL))
    if (name !== 'sheetViews') assert.ok(xml.includes(text), text);
  assert.equal(readXlsx(result).requireWorksheet('Data').getCell('C9').value, 'edited');
  assert.match(xml, /<sheetView [^>]*topLeftCell="B3"[^>]*zoomScale="70"/);
  assert.equal(xml.match(/<selection /g)?.length, 3);
  assert.equal(xml.match(/tabSelected="1"/g)?.length, 1);
});

test('a setting the editor changes is changed in the source markup, in schema order', () => {
  const xml = partText(
    merged(furnished(), (workbook) => {
      const sheet = workbook.requireWorksheet('Data');
      sheet.tabColor = {argb: 'FF00FF00'};
      sheet.pageSetup.orientation = 'portrait';
      sheet.headerFooter.oddFooter = 'Page';
    }),
    SHEET1,
  );
  assert.match(
    xml,
    /<sheetPr published="0"><tabColor [^>]*\/><outlinePr showOutlineSymbols="0"\/><pageSetUpPr autoPageBreaks="0"\/><\/sheetPr>/,
  );
  assert.match(xml, /<pageSetup orientation="portrait" horizontalDpi="600" verticalDpi="300"/);
  assert.match(
    xml,
    /<headerFooter scaleWithDoc="0" alignWithMargins="0"><oddHeader>&amp;CTitle<\/oddHeader><oddFooter>Page<\/oddFooter><\/headerFooter>/,
  );
});

test('a freeze the editor moves brings its own pane and selections and leaves the zoom', () => {
  const xml = partText(
    merged(furnished(), (workbook) => {
      workbook.requireWorksheet('Data').freeze(1);
    }),
    SHEET1,
  );
  const view = elementIn(xml, /<sheetView .*<\/sheetView>/);
  assert.match(view, /zoomScale="70"/);
  assert.match(view, /<pane ySplit="1"/);
  assert.equal(view.match(/<selection /g)?.length, 1);
});

test('columns and rows keep what Excel worked out itself, and blank rows their format', () => {
  const original = patchParts(
    sheeted((workbook) => {
      const sheet = workbook.requireWorksheet('Data');
      sheet.getColumn(2).width = 20;
      sheet.getColumn(3).width = 30;
      sheet.getCell('A1').font = {bold: true};
      sheet.getCell('A2').value = 'y';
      sheet.getCell('A6').value = 'z';
    }),
    {
      [SHEET1]: (xml) =>
        xml
          .replace(
            /<cols>.*<\/cols>/,
            '<cols><col min="2" max="2" width="20" bestFit="1"/><col min="3" max="3" width="30" customWidth="1"/>' +
              '<col min="5" max="6" width="9.5" customWidth="0"/></cols>',
          )
          .replace('<row r="1"', '<row r="1" ht="31.5" thickBot="1"')
          .replace('<row r="2"', '<row r="2" ht="31.5" customHeight="0"')
          .replace('<row r="6"', '<row r="4" s="1" customFormat="1"/><row r="6"'),
    },
  );
  const untouched = partText(merged(original), SHEET1);
  assert.match(
    untouched,
    /<cols><col min="2" max="2" width="20" bestFit="1"\/><col min="3" max="3" width="30" customWidth="1"\/><col min="5" max="6" width="9.5" customWidth="0"\/><\/cols>/,
  );
  assert.match(untouched, /<row r="1" ht="31.5" thickBot="1">/);
  assert.match(untouched, /<row r="2" ht="31.5" customHeight="0">/);
  const style = captureIn(untouched, /<c r="A1" s="(\d+)"/);
  assert.match(untouched, new RegExp(`<row r="4" s="${style}" customFormat="1"/><row r="6"`));

  // A height worked out for the old text says nothing about the new one.
  const edited = partText(
    merged(original, (workbook) => {
      const sheet = workbook.requireWorksheet('Data');
      sheet.getCell('A2').value = 'longer';
      sheet.getColumn(2).width = 44;
    }),
    SHEET1,
  );
  assert.match(edited, /<row r="2">/);
  assert.match(edited, /<col min="2" max="2" width="44" customWidth="1"\/>/);
});

test('lists and links the editor leaves alone are written as the source spells them', () => {
  const validations =
    '<dataValidations count="1" disablePrompts="1"><dataValidation type="list" imeMode="off" sqref="B2 D4"><formula1>"a,b"</formula1></dataValidation></dataValidations>';
  const formats =
    '<conditionalFormatting pivot="1" sqref="A1:A3"><cfRule type="expression" priority="7"><formula>A1&gt;1</formula></cfRule></conditionalFormatting>';
  const sparklines = `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main"><x14:sparklineGroup dateAxis="1"><x14:colorSeries theme="6" tint="-0.5"/><x14:sparklines><x14:sparkline><xm:f>Data!A1:A3</xm:f><xm:sqref>F1</xm:sqref></x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext>`;
  const original = patchParts(
    sheeted((workbook) => {
      workbook.requireWorksheet('Data').addHyperlink({ref: 'A1', target: 'https://example.com/'});
    }),
    {
      [SHEET1]: (xml) =>
        xml
          .replace(
            '</sheetData>',
            `</sheetData><autoFilter ref="A1:B3"><filterColumn colId="0"><dynamicFilter type="aboveAverage"/></filterColumn></autoFilter>${formats}${validations}`,
          )
          .replace('<hyperlink ref="A1"', '<hyperlink ref="A1" display="Shown"')
          .replace('</worksheet>', `<extLst>${sparklines}</extLst></worksheet>`),
    },
  );
  const xml = partText(merged(original, editCell), SHEET1);
  assert.ok(xml.includes(formats));
  assert.ok(xml.includes(validations));
  assert.match(xml, /<dynamicFilter type="aboveAverage"\/>/);
  assert.match(xml, /<hyperlink [^>]*display="Shown"/);
  assert.match(xml, /<x14:sparklineGroup dateAxis="1"><x14:colorSeries theme="6" tint="-0.5"\/>/);
  assert.equal(xml.match(/<x14:sparklineGroup /g)?.length, 1);

  const changed = partText(
    merged(original, (workbook) => {
      const sheet = workbook.requireWorksheet('Data');
      sheet.addDataValidation('C3', {type: 'list', formulae: ['"c,d"']});
    }),
    SHEET1,
  );
  assert.equal(changed.match(/<dataValidation /g)?.length, 2);
  assert.ok(changed.includes(formats));
});

test('sheets keep their ids and the window its own state', () => {
  const original = patchParts(
    sheeted((workbook) => {
      workbook.addWorksheet('Second');
    }),
    {
      'xl/workbook.xml': (xml) =>
        xml
          .replace('sheetId="1"', 'sheetId="7"')
          .replace('sheetId="2"', 'sheetId="3"')
          .replace(
            /<workbookView [^>]*>/,
            '<workbookView showSheetTabs="0" xWindow="5" windowWidth="900" tabRatio="321" firstSheet="1"/><workbookView activeTab="1"/>',
          ),
    },
  );
  const xml = partText(merged(original, editCell), 'xl/workbook.xml');
  assert.match(xml, /name="Data" sheetId="7"/);
  assert.match(xml, /name="Second" sheetId="3"/);
  assert.match(
    xml,
    /<bookViews><workbookView showSheetTabs="0" xWindow="5" windowWidth="900" tabRatio="321" firstSheet="1"\/><workbookView activeTab="1"\/><\/bookViews>/,
  );

  const baseline = writeXlsx(readXlsx(original));
  const editor = readXlsx(baseline);
  editor.addWorksheet('New');
  const result = mergeXlsxEdits(original, baseline, writeXlsx(editor), {
    sheets: [{name: 'New'}, {name: 'Data', originalName: 'Data', baselineName: 'Data'}],
  });
  assert.match(partText(result.data, 'xl/workbook.xml'), /name="New" sheetId="8"/);
});

test('slicer styles in the extension list of the styles part survive a round trip', () => {
  const extension = `<ext uri="{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}"><x14:slicerStyles defaultSlicerStyle="Mine"><x14:slicerStyle name="Mine"/></x14:slicerStyles></ext>`;
  const original = patchParts(sheeted(), {
    'xl/styles.xml': (xml) =>
      xml
        .replace('<styleSheet ', `<styleSheet xmlns:x14="${X14}" `)
        .replace(
          '</styleSheet>',
          `<dxfs count="1"><dxf><font><b/></font><extLst><ext uri="other"/></extLst></dxf></dxfs><extLst>${extension}</extLst></styleSheet>`,
        ),
  });
  const xml = partText(writeXlsx(readXlsx(original)), 'xl/styles.xml');
  assert.ok(xml.endsWith(`<extLst>${extension}</extLst></styleSheet>`));
  assert.match(xml, new RegExp(`<styleSheet [^>]*xmlns:x14="${X14}"`));
});

const charted = (change: (xml: string) => string): Uint8Array => {
  const workbook = new Workbook();
  workbook.addWorksheet('Data').getCell('A1').value = 1;
  workbook.addChartSheet('Chart', {
    type: 'column',
    title: 'Sales',
    series: [{name: 'S', values: {values: [1]}}],
  });
  return patchParts(writeXlsx(workbook), {
    'xl/charts/chart1.xml': change,
    'xl/chartsheets/sheet2.xml': (xml) =>
      xml
        .replace(
          /<sheetViews>.*?<\/sheetViews>/,
          '<sheetPr published="0"/><sheetViews><sheetView zoomScale="60" workbookViewId="0"/></sheetViews><sheetProtection content="1"/>',
        )
        .replace(
          '<drawing ',
          '<headerFooter scaleWithDoc="0"><oddHeader>Chart</oddHeader></headerFooter><drawing ',
        ),
  });
};

test('a chart sheet whose chart the model does not read is kept with it', () => {
  // A 3-D chart is not one the chart model reads; the drawing that holds it is preserved whole.
  const original = charted((xml) => xml.replaceAll('c:barChart>', 'c:bar3DChart>'));
  assert.equal(readXlsx(original).requireWorksheet('Chart').charts.length, 0);
  const result = merged(original, editCell);
  const xml = partMatching(result, /^xl\/chartsheets\/sheet\d+\.xml$/);
  assert.match(xml, /<sheetView zoomScale="60" workbookViewId="0"\/>/);
  assert.match(xml, /<sheetPr published="0"\/>/);
  assert.match(xml, /<sheetProtection content="1"\/>/);
  assert.match(
    xml,
    /<headerFooter scaleWithDoc="0"><oddHeader>Chart<\/oddHeader><\/headerFooter><drawing /,
  );
  assert.match(partMatching(result, /^xl\/charts\/chart\d+\.xml$/), /<c:bar3DChart>/);
  assert.equal(readXlsx(result).requireWorksheet('Chart').kind, 'chartsheet');
  assertRelationshipsWired(writeXlsx(readXlsx(original)));
});

test('a chart only the editor reads is neither duplicated nor, on a chart sheet, put beside its edit', () => {
  const baseline = charted((xml) => xml.replace('Sales', 'Sold'));
  const original = charted((xml) => xml.replaceAll('c:barChart>', 'c:bar3DChart>'));
  const sheets = ['Data', 'Chart'].map((name) => ({name, originalName: name, baselineName: name}));
  const same = mergeXlsxEdits(original, baseline, baseline, {sheets});
  assert.match(partMatching(same.data, /^xl\/charts\/chart\d+\.xml$/), /<c:bar3DChart>/);

  const editor = charted((xml) => xml.replace('Sales', 'Changed'));
  const edited = mergeXlsxEdits(original, baseline, editor, {sheets});
  assertRelationshipsWired(edited.data);
  assert.match(partMatching(edited.data, /^xl\/charts\/chart\d+\.xml$/), /Changed/);
  assert.equal(
    partMatching(edited.data, /^xl\/drawings\/drawing\d+\.xml$/).match(/<xdr:graphicFrame /g)
      ?.length,
    1,
  );
});

// A sheet with one note and one form control, drawn in one VML part as Excel draws them, and an embedded
// object's picture among the sheet's relationships.
function controlled(): Uint8Array {
  const files = unzipSync(
    sheeted((workbook) => {
      workbook.requireWorksheet('Data').getCell('B2').note = 'Remember';
    }),
  );
  files['xl/ctrlProps/ctrlProp1.xml'] = strToU8(
    `<formControlPr xmlns="${X14}" objectType="CheckBox"/>`,
  );
  files['xl/media/image1.emf'] = strToU8('picture');
  const pkg = zipSync(files);
  return patchParts(pkg, {
    [SHEET1]: (xml) =>
      xml.replace(
        '</worksheet>',
        `<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:x14="${X14}" Requires="x14"><controls><control shapeId="1030" r:id="rId8" name="Check"><controlPr r:id="rId9"/></control></controls></mc:Choice></mc:AlternateContent></worksheet>`,
      ),
    'xl/worksheets/_rels/sheet1.xml.rels': (xml) =>
      xml.replace(
        '</Relationships>',
        `<Relationship Id="rId8" Type="${REL}/ctrlProp" Target="../ctrlProps/ctrlProp1.xml"/><Relationship Id="rId9" Type="${REL}/image" Target="../media/image1.emf"/></Relationships>`,
      ),
    'xl/comments1.xml': (xml) => xml.replace('<author></author>', '<author>Someone</author>'),
    'xl/drawings/vmlDrawing1.vml': (xml) =>
      xml
        .replace('width:108pt', 'width:333pt')
        .replace(
          '</xml>',
          '<v:shape id="_x0000_s1030" type="#_x0000_t201"><v:textbox><br></v:textbox><x:ClientData ObjectType="Checkbox"/></v:shape></xml>',
        ),
    '[Content_Types].xml': (xml) =>
      xml.replace(
        '</Types>',
        '<Default Extension="emf" ContentType="image/x-emf"/><Override PartName="/xl/ctrlProps/ctrlProp1.xml" ContentType="application/vnd.ms-excel.controlproperties+xml"/></Types>',
      ),
  });
}

test('notes left alone keep their author and their box', () => {
  const result = merged(controlled(), editCell);
  assert.match(partMatching(result, /comments\d+\.xml$/), /<author>Someone<\/author>/);
  const vml = partMatching(result, /\.vml$/);
  assert.match(vml, /width:333pt/);
  assert.match(vml, /_x0000_s1030/);
});

test('form controls stay in the drawing their sheet writes its notes in', () => {
  const results = [
    merged(controlled(), (workbook) => {
      workbook.requireWorksheet('Data').getCell('D4').note = 'Another';
    }),
    // Without a merge as well: a read and a write is enough to lose the shapes the controls name.
    writeXlsx(readXlsx(controlled())),
  ];
  for (const [index, result] of results.entries()) {
    assertRelationshipsWired(result);
    const vml = partMatching(result, /\.vml$/);
    assert.equal(vml.match(/ObjectType="Note"/g)?.length, index === 0 ? 2 : 1);
    assert.match(vml, /<v:shape id="_x0000_s1030".*?ObjectType="Checkbox"/);
    assert.match(vml, /<v:shape id="_x0000_s1031"/);
    const xml = partText(result, SHEET1);
    assert.equal(xml.match(/<legacyDrawing /g)?.length, 1);
    assert.ok(xml.indexOf('<legacyDrawing ') < xml.indexOf('<mc:AlternateContent'));
    // The picture an object shows is no background of the sheet.
    assert.doesNotMatch(xml, /<picture /);
    assert.equal(readXlsx(result).requireWorksheet('Data').backgroundImageId, undefined);
    assert.ok(partMatching(result, /\.emf$/));
  }
});

function tabled(): Uint8Array {
  const files = unzipSync(
    sheeted((workbook) => {
      const sheet = workbook.requireWorksheet('Data');
      for (const [name, anchor] of [
        ['First', 'A3'],
        ['Second', 'D3'],
      ] as const)
        sheet.addTable({
          name,
          ref: anchor,
          headerRow: true,
          columns: [{name: `${name} column`}],
          rowCount: 1,
        });
    }),
  );
  files['xl/queryTables/queryTable1.xml'] = strToU8(
    '<queryTable xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" name="Q" connectionId="1"/>',
  );
  files['xl/tables/_rels/table1.xml.rels'] = strToU8(
    `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/queryTable" Target="../queryTables/queryTable1.xml"/></Relationships>`,
  );
  return patchParts(zipSync(files), {
    'xl/tables/table1.xml': (xml) =>
      xml
        .replace(' id="1"', ' id="12" tableType="queryTable"')
        .replace(
          '</table>',
          `<extLst><ext uri="{504A1905-F514-4f6f-8877-14C23A59335A}" xmlns:x14="${X14}"><x14:table altText="Sales by month"/></ext></extLst></table>`,
        ),
    '[Content_Types].xml': (xml) =>
      xml.replace(
        '</Types>',
        '<Override PartName="/xl/queryTables/queryTable1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"/></Types>',
      ),
  });
}

test('a table with alternative text is read', () => {
  const [first, second] = readXlsx(tabled()).requireWorksheet('Data').tables;
  assert.equal(first?.name, 'First');
  assert.equal(second?.name, 'Second');
});

test('a table left alone is written as its part was, beside one that changed', () => {
  const original = tabled(),
    baseline = writeXlsx(readXlsx(original));
  const edited = patchParts(baseline, {
    'xl/tables/table2.xml': (xml) => xml.replace('TableStyleMedium2', 'TableStyleLight1'),
  });
  const {data: result} = mergeXlsxEdits(original, baseline, edited, {
    sheets: [{name: 'Data', originalName: 'Data', baselineName: 'Data'}],
  });
  assertRelationshipsWired(result);
  const first = partText(result, 'xl/tables/table1.xml');
  assert.match(first, /id="12" tableType="queryTable"/);
  assert.match(first, /altText="Sales by month"/);
  assert.match(partText(result, 'xl/tables/_rels/table1.xml.rels'), /queryTable1\.xml/);
  assert.ok(partText(result, 'xl/queryTables/queryTable1.xml'));
  assert.match(partText(result, 'xl/tables/table2.xml'), /id="2".*TableStyleLight1/);
});

test('pictures left alone keep their effects', () => {
  const original = patchParts(
    sheeted((workbook) => {
      const id = workbook.addImage({buffer: strToU8('png'), extension: 'png'});
      workbook
        .requireWorksheet('Data')
        .addImage(id, {tl: {col: 1, row: 1}, ext: {width: 40, height: 30}});
    }),
    {
      'xl/drawings/drawing1.xml': (xml) =>
        xml.replace('</xdr:spPr>', '<a:effectLst><a:glow rad="9"/></a:effectLst></xdr:spPr>'),
    },
  );
  assert.match(
    partMatching(merged(original, editCell), /drawings\/drawing\d+\.xml$/),
    /<a:glow rad="9"\/>/,
  );
});

test('a shape in a kept drawing keeps its link to a place in the workbook', () => {
  const linked = patchParts(
    sheeted((workbook) => {
      const id = workbook.addImage({buffer: strToU8('png'), extension: 'png'});
      workbook
        .requireWorksheet('Data')
        .addImage(
          id,
          {tl: {col: 1, row: 1}, ext: {width: 40, height: 30}},
          {hyperlink: {target: '#Data!C3'}},
        );
    }),
    {
      // A group is what makes the reader keep the drawing whole, with no merge asking for it.
      'xl/drawings/drawing1.xml': (xml) =>
        xml.replace(
          '</xdr:wsDr>',
          '<xdr:absoluteAnchor><xdr:pos x="0" y="0"/><xdr:ext cx="9" cy="9"/><xdr:grpSp/><xdr:clientData/></xdr:absoluteAnchor></xdr:wsDr>',
        ),
    },
  );
  for (const result of [writeXlsx(readXlsx(linked)), merged(linked, editCell)]) {
    assertRelationshipsWired(result);
    assert.match(partMatching(result, /drawing\d+\.xml\.rels$/), /Target="#Data!C3"/);
  }
});

test('a differential style offered in two forms is one style, with the prefix of its form declared', () => {
  const original = patchParts(sheeted(), {
    'xl/styles.xml': (xml) =>
      xml.replace(
        /(?:<dxfs[^>]*\/>)?<\/styleSheet>/,
        '<dxfs count="2"><mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><mc:Choice xmlns:v="urn:vendor" Requires="v"><dxf v:own="1"/></mc:Choice><mc:Fallback><dxf><font><b/></font></dxf></mc:Fallback></mc:AlternateContent><dxf><font><i/></font></dxf></dxfs></styleSheet>',
      ),
  });
  assert.deepEqual(readXlsx(original).differentialStyles, [
    '<dxf v:own="1"/>',
    '<dxf><font><i/></font></dxf>',
  ]);
  const xml = partText(writeXlsx(readXlsx(original)), 'xl/styles.xml');
  assert.match(xml, /<styleSheet [^>]*xmlns:v="urn:vendor"[^>]* mc:Ignorable="v"/);
});

test('the slicers of a table are registered in their own lists and no other', () => {
  const files = unzipSync(sheeted());
  files['xl/slicerCaches/slicerCache1.xml'] = strToU8(
    `<slicerCacheDefinition xmlns="${X14}" name="Slicer_A" sourceName="A"/>`,
  );
  files['xl/slicers/slicer1.xml'] = strToU8(`<slicers xmlns="${X14}"/>`);
  files['xl/worksheets/_rels/sheet1.xml.rels'] = strToU8(
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId4" Type="http://schemas.microsoft.com/office/2007/relationships/slicer" Target="../slicers/slicer1.xml"/></Relationships>',
  );
  const list = (uri: string, element: string): string =>
    `<extLst><ext uri="${uri}" xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main" xmlns:x14="${X14}">${element}</ext></extLst>`;
  const original = patchParts(zipSync(files), {
    [SHEET1]: (xml) =>
      xml.replace(
        '</worksheet>',
        `${list('{3A4CF648-6AED-40f4-86FF-DC5316D8AED3}', '<x14:slicerList><x14:slicer r:id="rId4"/></x14:slicerList>')}</worksheet>`,
      ),
    'xl/workbook.xml': (xml) =>
      xml.replace(
        '</workbook>',
        `${list('{46BE6895-7355-4a93-B00E-2C351335B9C9}', '<x15:slicerCaches><x14:slicerCache r:id="rId9"/></x15:slicerCaches>')}</workbook>`,
      ),
    'xl/_rels/workbook.xml.rels': (xml) =>
      xml.replace(
        '</Relationships>',
        '<Relationship Id="rId9" Type="http://schemas.microsoft.com/office/2007/relationships/slicerCache" Target="slicerCaches/slicerCache1.xml"/></Relationships>',
      ),
  });
  const result = writeXlsx(readXlsx(original));
  assertRelationshipsWired(result);
  assert.equal(partText(result, SHEET1).match(/<x14:slicer /g)?.length, 1);
  assert.equal(partText(result, 'xl/workbook.xml').match(/<x14:slicerCache /g)?.length, 1);
});

test('a time finer than a millisecond and the day that does not exist survive a merge', () => {
  const original = patchParts(
    sheeted((workbook) => {
      const sheet = workbook.requireWorksheet('Data');
      for (const ref of ['A2', 'A3']) sheet.getCell(ref).value = new Date(Date.UTC(2020, 0, 1));
    }),
    {
      [SHEET1]: (xml) =>
        xml.replace('<v>43831</v>', '<v>60</v>').replace('<v>43831</v>', '<v>0.64604166</v>'),
    },
  );
  for (const result of [writeXlsx(readXlsx(original)), merged(original, editCell)]) {
    const xml = partText(result, SHEET1);
    assert.match(xml, /<c r="A2"[^>]*><v>60<\/v>/);
    assert.match(xml, /<c r="A3"[^>]*><v>0.64604166<\/v>/);
  }
});

// Column A is red with two decimals. A1 states a plain format of its own, A2 has the column's, and A3 is blank
// and plain, which a sheet with a gap in a shaded column looks like.
function plainInFormattedColumn(): Uint8Array {
  const red = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFFF0000'}} as const;
  const pkg = sheeted((workbook) => {
    const sheet = workbook.requireWorksheet('Data');
    sheet.getColumn(1).fill = red;
    sheet.getColumn(1).numFmt = '0.00';
    sheet.getCell('A1').value = 1;
    sheet.getCell('A2').value = 2;
    sheet.getCell('A4').value = 4;
    sheet.getCell('B1').font = {bold: true};
  });
  const plain = captureIn(partText(pkg, SHEET1), /<c r="B1" s="(\d+)"/);
  return patchParts(pkg, {
    [SHEET1]: (xml) =>
      xml
        .replace(/<c r="A1" s="\d+"/, `<c r="A1" s="${plain}"`)
        .replace('<row r="4">', `<row r="3"><c r="A3" s="${plain}"/></row><row r="4">`),
  });
}

test('a plain cell in a formatted column stays plain', () => {
  const original = plainInFormattedColumn();
  for (const result of [writeXlsx(readXlsx(original)), merged(original, editCell)]) {
    const xml = partText(result, SHEET1);
    const plain = captureIn(xml, /<c r="A1" s="(\d+)"/);
    assert.equal(captureIn(xml, /<c r="A3" s="(\d+)"\/>/), plain);
    const sheet = readXlsx(result).requireWorksheet('Data');
    assert.equal(sheet.getCell('A1').fill, undefined);
    assert.equal(sheet.getCell('A1').numFmt, undefined);
    assert.equal(sheet.getCell('A2').numFmt, '0.00');
  }
});

test('a cell the editor clears of its format does not take it back from the column', () => {
  const original = plainInFormattedColumn(),
    baseline = writeXlsx(readXlsx(original));
  const plain = captureIn(partText(baseline, SHEET1), /<c r="A1" s="(\d+)"/);
  const edited = patchParts(baseline, {
    [SHEET1]: (xml) => xml.replace(/<c r="A2" s="\d+"/, `<c r="A2" s="${plain}"`),
  });
  const {data} = mergeXlsxEdits(original, baseline, edited, {
    sheets: [{name: 'Data', originalName: 'Data', baselineName: 'Data'}],
  });
  const sheet = readXlsx(data).requireWorksheet('Data');
  assert.equal(sheet.getCell('A2').fill, undefined);
  assert.equal(sheet.getCell('A2').numFmt, undefined);
  assert.ok(sheet.getCell('A4').fill);
});

test('a column formatted after the read reaches the cells that state no such format', () => {
  const workbook = readXlsx(plainInFormattedColumn());
  workbook.requireWorksheet('Data').getColumn(1).numFmt = '0.0%';
  const sheet = readXlsx(writeXlsx(workbook)).requireWorksheet('Data');
  assert.equal(sheet.getCell('A1').numFmt, '0.0%');
  assert.equal(sheet.getCell('A1').fill, undefined);
});

const TYPES_PART = 'xl/richData/rdRichValueTypes.xml';

test('the types of rich values are kept with the values', () => {
  const types =
    '<rvTypesInfo xmlns="http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2"><global/></rvTypesInfo>';
  const declared = patchParts(
    sheeted((workbook) => {
      workbook.requireWorksheet('Data').getCell('B1').value = {error: '#SPILL!'};
    }),
    {
      'xl/_rels/workbook.xml.rels': (xml) =>
        xml.replace(
          '</Relationships>',
          `<Relationship Id="rId99" Type="http://schemas.microsoft.com/office/2017/06/relationships/rdRichValueTypes" Target="richData/rdRichValueTypes.xml"/></Relationships>`,
        ),
      '[Content_Types].xml': (xml) =>
        xml.replace(
          '</Types>',
          `<Override PartName="/${TYPES_PART}" ContentType="application/vnd.ms-excel.rdrichvaluetypes+xml"/></Types>`,
        ),
    },
  );
  const original = zipSync({...unzipSync(declared), [TYPES_PART]: strToU8(types)});
  for (const result of [writeXlsx(readXlsx(original)), merged(original, editCell)]) {
    assertRelationshipsWired(result);
    assert.equal(partText(result, TYPES_PART), types);
    assert.match(
      partText(result, '[Content_Types].xml'),
      /rdRichValueTypes\.xml" ContentType="application\/vnd\.ms-excel\.rdrichvaluetypes\+xml"/,
    );
  }
  const workbook = readXlsx(original);
  workbook.requireWorksheet('Data').getCell('B1').value = null;
  assert.throws(() => partText(writeXlsx(workbook), TYPES_PART));
});

test('a formula that is always calculated stays one', () => {
  const original = patchParts(
    sheeted((workbook) => {
      const sheet = workbook.requireWorksheet('Data');
      sheet.getCell('B1').value = {formula: 'NOW()', result: 1};
      sheet.getCell('B2').value = {shareType: 'array', formula: 'RAND()', ref: 'B2', result: 1};
      sheet.getCell('C1').value = {formula: 'RAND()+A1', result: 1};
      sheet.getCell('C2').value = {sharedFormula: 'C1', result: 1};
      sheet.getCell('D1').value = {formula: 'A1', result: 1};
    }),
    {
      [SHEET1]: (xml) =>
        xml
          .replace(/<f([^>]*)>(NOW|RAND)/g, '<f$1 ca="1">$2')
          .replace(/<f t="shared" si="0"\/>/, '<f t="shared" si="0" ca="1"/>')
          .replace('<f>A1', '<f ca="0">A1'),
    },
  );
  const marks = (pkg: Uint8Array): readonly string[] =>
    [...partText(pkg, SHEET1).matchAll(/<c r="(\w+)"[^>]*><f [^>]*ca="1"/g)].map(
      (match) => match[1] ?? '',
    );
  assert.deepEqual(marks(original), ['B1', 'C1', 'B2', 'C2']);
  assert.deepEqual(marks(writeXlsx(readXlsx(original))), ['B1', 'C1', 'B2', 'C2']);

  // An editor without the mark: a new result leaves it, a new formula takes it away.
  const strip = (pkg: Uint8Array): Uint8Array =>
    patchParts(pkg, {[SHEET1]: (xml) => xml.replaceAll(' ca="1"', '')});
  const baseline = strip(writeXlsx(readXlsx(original)));
  const edited = readXlsx(baseline);
  const sheet = edited.requireWorksheet('Data');
  sheet.getCell('B1').value = {formula: 'NOW()', result: 2};
  sheet.getCell('C1').value = {formula: 'A1*2', result: 2};
  sheet.getCell('C2').value = {formula: 'RAND()+A2', result: 1};
  const {data} = mergeXlsxEdits(original, baseline, writeXlsx(edited), {
    sheets: [{name: 'Data', originalName: 'Data', baselineName: 'Data'}],
  });
  assert.deepEqual(marks(data), ['B1', 'B2', 'C2']);
});

test('the mark of an always calculated formula goes with its copies', () => {
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Data');
  sheet.getCell('A1').value = {formula: 'RAND()+B1', alwaysCalculate: true};
  sheet.duplicateRow(1);
  assert.deepEqual(sheet.getCell('A2').value, {formula: 'RAND()+B2', alwaysCalculate: true});
});

// A cell in a filled and bordered named style that itself has neither.
function plainInNamedStyle(): Uint8Array {
  const pkg = sheeted((workbook) => {
    const cell = workbook.requireWorksheet('Data').getCell('A1');
    cell.fill = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFFFFF00'}};
    cell.border = {top: {style: 'thin'}};
  });
  return patchParts(pkg, {
    'xl/styles.xml': (xml) => {
      const [fill, border] = [/fillId="([1-9]\d*)"/, /borderId="([1-9]\d*)"/].map((id) =>
        captureIn(xml, id),
      );
      return xml
        .replace(
          /<cellStyleXfs.*<\/cellStyleXfs>/,
          `<cellStyleXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="${fill}" borderId="${border}" applyFill="1" applyBorder="1"/></cellStyleXfs>`,
        )
        .replace(
          /<cellXfs.*<\/cellXfs>/,
          '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="1" applyFill="1" applyBorder="1"/></cellXfs>',
        )
        .replace(
          /<cellStyles.*<\/cellStyles>/,
          '<cellStyles count="2"><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Marked" xfId="1"/></cellStyles>',
        );
    },
  });
}

test('a fill and a border set to none in a named style stay none over several round trips', () => {
  let pkg = plainInNamedStyle();
  for (let round = 0; round < 3; round++) {
    const cell = readXlsx(pkg).requireWorksheet('Data').getCell('A1');
    assert.equal(cell.fill, undefined);
    assert.equal(cell.border, undefined);
    pkg = round === 1 ? merged(pkg, editCell) : writeXlsx(readXlsx(pkg));
  }
  const workbook = readXlsx(pkg);
  workbook.requireWorksheet('Data').getCell('A1').fill = {
    type: 'pattern',
    pattern: 'solid',
    fgColor: {argb: 'FF00FF00'},
  };
  const cell = readXlsx(writeXlsx(workbook)).requireWorksheet('Data').getCell('A1');
  assert.ok(cell.fill);
  assert.equal(cell.border, undefined);
});

test('a cell the editor clears of its fill does not take it back from its named style', () => {
  const original = patchParts(plainInNamedStyle(), {
    'xl/styles.xml': (xml) => xml.replace(' xfId="1" applyFill="1" applyBorder="1"', ' xfId="1"'),
  });
  assert.ok(readXlsx(original).requireWorksheet('Data').getCell('A1').fill);
  // This editor writes formats of its own and no named styles.
  const flat = (filled: boolean): Uint8Array =>
    sheeted((workbook) => {
      const cell = workbook.requireWorksheet('Data').getCell('A1');
      if (filled) cell.fill = {type: 'pattern', pattern: 'solid', fgColor: {argb: 'FFFFFF00'}};
      cell.border = {top: {style: 'thin'}};
    });
  const {data} = mergeXlsxEdits(original, flat(true), flat(false), {
    sheets: [{name: 'Data', originalName: 'Data', baselineName: 'Data'}],
  });
  const cell = readXlsx(data).requireWorksheet('Data').getCell('A1');
  assert.equal(cell.fill, undefined);
  assert.ok(cell.border);
});

test('a text repeated in every cell is written once by a merge', () => {
  const text = `a <long> text ${'x'.repeat(200_000)}`;
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Data');
  for (let row = 1; row <= 5000; row++) sheet.getCell(`A${row}`).value = text;
  const original = writeXlsx(workbook, {useSharedStrings: true});
  const edited = readXlsx(original);
  editCell(edited);
  const {data} = mergeXlsxEdits(original, original, writeXlsx(edited, {useSharedStrings: true}), {
    sheets: [{name: 'Data', originalName: 'Data', baselineName: 'Data'}],
  });
  const strings = partText(data, 'xl/sharedStrings.xml');
  assert.match(strings, /<sst [^>]*count="5001" uniqueCount="2"/);
  assert.doesNotMatch(partText(data, SHEET1), /inlineStr/);
  const cells = readXlsx(data).requireWorksheet('Data');
  assert.equal(cells.getCell('A5000').value, text);
  assert.equal(cells.getCell('C9').value, 'edited');
});

test('the readings of Japanese text stay with the text nobody edited', () => {
  const reading =
    '<rPh sb="0" eb="2"><t>カンジ</t></rPh><phoneticPr fontId="7" type="Hiragana" alignment="center"/>';
  const workbook = new Workbook();
  const sheet = workbook.addWorksheet('Data');
  sheet.getCell('A1').value = '漢字';
  sheet.getCell('A2').value = {richText: [{text: '漢', font: {bold: true}}, {text: '字'}]};
  sheet.getCell('A3').value = '東京';
  sheet.getCell('A4').value = 'plain';
  const original = patchParts(writeXlsx(workbook, {useSharedStrings: true}), {
    'xl/sharedStrings.xml': (xml) =>
      xml.replace(/<si>(.*?)<\/si>/g, (entry, inner: string) =>
        inner.includes('plain') ? entry : `<si>${inner}${reading}</si>`,
      ),
  });
  const strings = partText(
    merged(original, (editor) => {
      editor.requireWorksheet('Data').getCell('A3').value = '京都';
    }),
    'xl/sharedStrings.xml',
  );
  const kept = reading.replace('fontId="7"', 'fontId="0"');
  assert.ok(strings.includes(`<si><t>漢字</t>${kept}</si>`), strings);
  assert.match(strings, /<si><r><rPr>.*<t>字<\/t><\/r><rPh sb="0" eb="2">/);
  assert.ok(strings.includes('<si><t>京都</t></si>'));
  assert.ok(strings.includes('<si><t>plain</t></si>'));
  assert.equal(strings.match(/<rPh /g)?.length, 2);
});
