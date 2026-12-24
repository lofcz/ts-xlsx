import {localName} from './xml-scan.ts';
import {xmlChildren, type XmlNode} from './xml-tree.ts';

const ownText = (node: XmlNode): string =>
  node.children.filter((child) => typeof child === 'string').join('');

/** Whether two elements say the same, in whatever order their attributes come. */
export function sameXml(a: XmlNode, b: XmlNode): boolean {
  if (a === b) return true;
  const keys = Object.keys(a.attrs);
  if (a.name !== b.name || keys.length !== Object.keys(b.attrs).length) return false;
  if (keys.some((key) => a.attrs[key] !== b.attrs[key]) || ownText(a) !== ownText(b)) return false;
  const others = xmlChildren(b),
    children = xmlChildren(a);
  return (
    children.length === others.length &&
    children.every((child, index) => {
      const other = others[index];
      return other !== undefined && sameXml(child, other);
    })
  );
}

/** Apply only the authored differences, retaining markup outside the author's model. The result
 * shares the nodes it takes over unchanged. */
export function mergeXml(original: XmlNode, before: XmlNode, after: XmlNode): XmlNode {
  if (sameXml(before, after)) return original;
  const result: XmlNode = {...original, attrs: {...original.attrs}};
  for (const key of new Set([...Object.keys(before.attrs), ...Object.keys(after.attrs)])) {
    if (before.attrs[key] === after.attrs[key]) continue;
    const value = after.attrs[key];
    if (value === undefined) delete result.attrs[key];
    else result.attrs[key] = value;
  }
  const oldChildren = xmlChildren(before),
    newChildren = xmlChildren(after);
  if (oldChildren.length === 0 && newChildren.length === 0) {
    result.children = [...after.children];
    return result;
  }
  // Gathered first and applied in one pass: a chart's cache is one group of tens of thousands of points.
  const replaced = new Map<XmlNode, readonly XmlNode[]>();
  const added: {readonly name: string; readonly nodes: readonly XmlNode[]}[] = [];
  const names = new Set([...oldChildren, ...newChildren].map((child) => localName(child.name)));
  for (const name of names) {
    const oldGroup = xmlChildren(before, name),
      newGroup = xmlChildren(after, name),
      originals = xmlChildren(result, name);
    const beyond: XmlNode[] = [];
    for (let i = 0; i < Math.max(oldGroup.length, newGroup.length); i++) {
      const oldNode = oldGroup[i],
        newNode = newGroup[i],
        originalNode = originals[i];
      if (oldNode && newNode && sameXml(oldNode, newNode)) continue;
      if (originalNode)
        replaced.set(
          originalNode,
          newNode === undefined
            ? []
            : [oldNode ? mergeXml(originalNode, oldNode, newNode) : newNode],
        );
      else if (newNode) beyond.push(newNode);
    }
    // More of a kind the original has go behind its last one.
    const last = originals.at(-1);
    if (last === undefined) added.push({name, nodes: beyond});
    else if (beyond.length > 0) replaced.set(last, [...(replaced.get(last) ?? [last]), ...beyond]);
  }
  result.children = result.children.flatMap((child): readonly (XmlNode | string)[] =>
    typeof child === 'string' ? [child] : (replaced.get(child) ?? [child]),
  );
  for (const {name, nodes} of added) {
    if (nodes.length === 0) continue;
    // Insert before the next modeled sibling so extension lists stay last.
    const first = newChildren.findIndex((child) => localName(child.name) === name);
    const following = new Set(newChildren.slice(first + 1).map((child) => localName(child.name)));
    following.delete(name);
    const at = (wanted: (local: string) => boolean): number =>
      result.children.findIndex(
        (child) => typeof child !== 'string' && wanted(localName(child.name)),
      );
    const next = at((local) => following.has(local)),
      ext = at((local) => local === 'extLst');
    const index = next >= 0 ? next : ext >= 0 ? ext : result.children.length;
    result.children = [
      ...result.children.slice(0, index),
      ...nodes,
      ...result.children.slice(index),
    ];
  }
  return result;
}
