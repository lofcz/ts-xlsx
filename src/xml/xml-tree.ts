import {XmlParseError} from './errors.ts';
import {parseXml} from './xml-read.ts';
import {localName, type XmlAttributes} from './xml-scan.ts';
import {escapeAttr, escapeText} from './xml.ts';

/** An XML fragment as a tree, for editing metadata parts, never worksheet cell grids. */
export interface XmlNode {
  name: string;
  attrs: Record<string, string>;
  children: (XmlNode | string)[];
}

/**
 * Parse a fragment whole. How large it may be is settled before it gets here: a part of a file was bounded
 * when the package was inflated, and a part being written is the author's own. A count of nodes tells
 * neither apart, since a chart of two long series has more of them than a small hostile file.
 */
export function xmlTree(xml: string): XmlNode {
  let root: XmlNode | undefined;
  const stack: XmlNode[] = [];
  parseXml(xml, {
    onOpen(name: string, attrs: XmlAttributes, closed: boolean) {
      const node: XmlNode = {name, attrs: {...attrs}, children: []};
      const parent = stack.at(-1);
      if (parent) parent.children.push(node);
      else root = node;
      if (!closed) stack.push(node);
    },
    onText(text) {
      stack.at(-1)?.children.push(text);
    },
    onClose() {
      stack.pop();
    },
  });
  if (!root) throw new XmlParseError('XML fragment has no root');
  return root;
}

export function xmlChildren(node: XmlNode, name?: string): XmlNode[] {
  return node.children.filter(
    (child): child is XmlNode =>
      typeof child !== 'string' && (name === undefined || localName(child.name) === name),
  );
}

export function xmlChild(node: XmlNode | undefined, ...path: string[]): XmlNode | undefined {
  let current = node;
  for (const name of path) current = current && xmlChildren(current, name)[0];
  return current;
}

export function xmlText(node: XmlNode | undefined): string {
  return (
    node?.children.map((child) => (typeof child === 'string' ? child : xmlText(child))).join('') ??
    ''
  );
}

export function xmlSerialize(node: XmlNode): string {
  const attrs = Object.entries(node.attrs)
    .map(([key, value]) => ` ${key}="${escapeAttr(value)}"`)
    .join('');
  return node.children.length === 0
    ? `<${node.name}${attrs}/>`
    : `<${node.name}${attrs}>${node.children.map((child) => (typeof child === 'string' ? escapeText(child) : xmlSerialize(child))).join('')}</${node.name}>`;
}
