import assert from 'node:assert/strict';
import {test} from 'node:test';

import {mergeXml} from './xml-merge.ts';
import {xmlSerialize, xmlTree} from './xml-tree.ts';

const merge = (original: string, before: string, after: string): string =>
  xmlSerialize(mergeXml(xmlTree(original), xmlTree(before), xmlTree(after)));

test('several elements added to a kind the original has stay behind it, in their order', () => {
  assert.equal(
    merge(
      '<c><p i="0" own="1"/><p i="1"/><x/><extLst/></c>',
      '<c><p i="0"/><p i="1"/></c>',
      '<c><p i="0"/><p i="1"/><p i="2"/><p i="3"/></c>',
    ),
    '<c><p i="0" own="1"/><p i="1"/><p i="2"/><p i="3"/><x/><extLst/></c>',
  );
});

test('a kind the original lacks goes before the next one it has, or before the extensions', () => {
  assert.equal(
    merge('<c><b/><extLst/></c>', '<c><b/></c>', '<c><a/><a n="2"/><b/><d/></c>'),
    '<c><a/><a n="2"/><b/><d/><extLst/></c>',
  );
});

test('a removed element goes and what the author never had stays', () => {
  assert.equal(
    merge('<c><p/><p k="1"/><x/></c>', '<c><p/><p/></c>', '<c><p/></c>'),
    '<c><p/><x/></c>',
  );
});

test('the original is not written to', () => {
  const original = xmlTree('<c a="1"><p i="0">1</p></c>');
  const text = xmlSerialize(original);
  mergeXml(
    original,
    xmlTree('<c a="1"><p i="0">1</p></c>'),
    xmlTree('<c a="2"><p i="0">2</p><p/></c>'),
  );
  assert.equal(xmlSerialize(original), text);
});
