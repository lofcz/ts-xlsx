// The drawings of a merge: every shape, connector, group and picture of the source's drawing, with what the
// editor did to it. Charts are parts of their own and are merged with the model.
//
// The merge works on the markup, object by object. An object the editor left alone is the source's own, one
// it changed takes the change, one it never showed stays, and only one it removed goes.

import {type ImageAnchor, isOneCellAnchor} from '../../core/image.ts';
import {INTERNAL} from '../../core/internal.ts';
import {modelEqual, patchModel} from '../../core/model-patch.ts';
import type {
  PreservedPart,
  PreservedRelationship,
  PreservedWorksheetReference,
} from '../../core/preserved.ts';
import {Workbook} from '../../core/workbook.ts';
import type {Worksheet} from '../../core/worksheet.ts';
import {mergeXml, sameXml} from '../../xml/xml-merge.ts';
import {localName} from '../../xml/xml-scan.ts';
import {
  xmlChild,
  xmlChildren,
  xmlSerialize,
  xmlText,
  xmlTree,
  type XmlNode,
} from '../../xml/xml-tree.ts';
import {XML_DECLARATION} from '../../xml/xml.ts';
import {RELATIONSHIPS_NS} from '../opc/namespaces.ts';
import {extensionOf} from '../opc/part-paths.ts';
import {
  capturePartClosure,
  contentTypeResolver,
  openSpreadsheetPackage,
  readPartRelationships,
} from '../opc/read-opc.ts';
import {type ObjectTraits, pairObjects, pairRendered} from './match-objects.ts';
import {DRAWINGML_NS, XDR_NS} from './namespaces.ts';
import {importedShapes} from './shape-xml.ts';
import {writeXlsx} from './write.ts';

const encoder = new TextEncoder(),
  decoder = new TextDecoder();

const DRAWING_REL = `${RELATIONSHIPS_NS}/drawing`;
const DRAWING_TYPE = 'application/vnd.openxmlformats-officedocument.drawing+xml';
const ANCHORS = new Set(['oneCellAnchor', 'twoCellAnchor', 'absoluteAnchor']);
const GEOMETRY = new Set(['from', 'to', 'ext', 'pos']);
const OBJECTS = new Set([
  'sp',
  'cxnSp',
  'grpSp',
  'pic',
  'graphicFrame',
  'contentPart',
  'AlternateContent',
]);

/** Names for the parts a merge brings over, of which no two are the same and none is the source's. */
export class PartNames {
  #next = 1;
  take(path: string): string {
    const extension = extensionOf(path) || 'bin';
    const number = this.#next++;
    if (path.startsWith('xl/media/')) return `xl/media/merged${number}.${extension}`;
    if (path.startsWith('xl/drawings/')) return `xl/drawings/merged${number}.${extension}`;
    return `xl/fidelityEdits/part${number}.${extension}`;
  }
}

/** Parts of another package under names of their own, so that none is taken for the source's of that name. */
export function adoptParts<
  T extends {readonly entryPath: string; readonly parts: readonly PreservedPart[]},
>(reference: T, names: PartNames): T {
  const paths = new Map(reference.parts.map((part) => [part.path, names.take(part.path)]));
  const renamed = (path: string): string => paths.get(path) ?? path;
  return {
    ...reference,
    entryPath: renamed(reference.entryPath),
    parts: reference.parts.map((part) => ({
      ...part,
      path: renamed(part.path),
      rels: part.rels.map((rel) =>
        rel.external ? rel : {...rel, targetPath: renamed(rel.targetPath)},
      ),
    })),
  };
}

// A sheet's drawing with the parts it reaches. Pictures the model holds are rendered as the writer would.
function drawingOf(workbook: Workbook, sheet: Worksheet): PreservedWorksheetReference | undefined {
  const preserved = sheet.preservedReferences.find((ref) => ref.element === 'drawing');
  if (preserved || sheet.images.length === 0) return preserved;
  const temporary = new Workbook(),
    target = temporary.addWorksheet('Images');
  temporary.importImages(target, {...workbook.exportImages(sheet), background: undefined});
  const {pkg} = openSpreadsheetPackage(writeXlsx(temporary), Infinity);
  const entryPath = readPartRelationships('xl/worksheets/sheet1.xml', pkg.partText).targetPath(
    'drawing',
  );
  if (!entryPath) return undefined;
  const parts = capturePartClosure(
    entryPath,
    pkg.partText,
    pkg.partBytes,
    contentTypeResolver(pkg.partText('[Content_Types].xml') ?? ''),
  );
  return parts && {element: 'drawing', relType: DRAWING_REL, entryPath, parts};
}

// Relationship ids mean something only in the drawing they are in, so objects are compared and merged with
// what the ids point at in their place: a number for each distinct target, the same in all three drawings.
const TARGET = '\uE000target:';
class Targets {
  readonly #external = new Map<string, number>();
  readonly #parts = new Map<number, {bytes: Uint8Array; number: number}[]>();
  #next = 1;

  tokenOf(rel: PreservedRelationship, parts: ReadonlyMap<string, PreservedPart>): string {
    const part = rel.external ? undefined : parts.get(rel.targetPath);
    if (part === undefined) {
      const key = `${rel.type} ${rel.targetPath}`;
      const known = this.#external.get(key) ?? this.#next++;
      this.#external.set(key, known);
      return TARGET + known;
    }
    const alike = this.#parts.get(part.bytes.length) ?? [];
    this.#parts.set(part.bytes.length, alike);
    let entry = alike.find(({bytes}) => bytes.every((byte, index) => byte === part.bytes[index]));
    if (entry === undefined) {
      entry = {bytes: part.bytes, number: this.#next++};
      alike.push(entry);
    }
    return TARGET + entry.number;
  }
}

interface Drawing {
  readonly reference: PreservedWorksheetReference | undefined;
  readonly parts: ReadonlyMap<string, PreservedPart>;
  readonly tree: XmlNode;
  readonly rels: readonly PreservedRelationship[];
  /** The token of each relationship, by its id. */
  readonly tokens: ReadonlyMap<string, string>;
}

function openDrawing(
  reference: PreservedWorksheetReference | undefined,
  targets: Targets,
): Drawing {
  const parts = new Map(reference?.parts.map((part) => [part.path, part]));
  const entry = reference && parts.get(reference.entryPath);
  const rels = entry?.rels ?? [];
  const tokens = new Map(rels.map((rel) => [rel.id, targets.tokenOf(rel, parts)]));
  const withTokens = (node: XmlNode): void => {
    for (const [key, value] of Object.entries(node.attrs)) {
      const token = key.includes(':') && !key.startsWith('xmlns') ? tokens.get(value) : undefined;
      if (token !== undefined) node.attrs[key] = token;
    }
    for (const child of xmlChildren(node)) withTokens(child);
  };
  const tree = entry
    ? xmlTree(decoder.decode(entry.bytes))
    : {
        name: 'xdr:wsDr',
        attrs: {'xmlns:xdr': XDR_NS, 'xmlns:a': DRAWINGML_NS, 'xmlns:r': RELATIONSHIPS_NS},
        children: [],
      };
  // A chart is found by its relationship, which its frame is to keep.
  for (const child of xmlChildren(tree)) if (!holdsChart(child, rels)) withTokens(child);
  return {reference, parts, tree, rels, tokens};
}

function holdsChart(node: XmlNode, rels: readonly PreservedRelationship[]): boolean {
  const frame =
    xmlChild(node, 'graphicFrame') ?? xmlChild(node, 'AlternateContent', 'Choice', 'graphicFrame');
  const id = xmlChild(frame, 'graphic', 'graphicData', 'chart')?.attrs['r:id'];
  return id !== undefined && rels.some((rel) => rel.id === id && /\/chart(?:Ex)?$/.test(rel.type));
}

/** The object an anchor holds, or the object itself where it lies in a group. */
const objectOf = (node: XmlNode): XmlNode | undefined =>
  ANCHORS.has(localName(node.name))
    ? xmlChildren(node).find((child) => OBJECTS.has(localName(child.name)))
    : node;

const isGroup = (node: XmlNode | undefined): node is XmlNode =>
  node !== undefined && localName(node.name) === 'grpSp';

// The `cNvPr` naming an object: in its first child, or in that of the object it offers as a choice.
function identityOf(node: XmlNode | undefined): XmlNode | undefined {
  if (node === undefined) return undefined;
  if (localName(node.name) === 'AlternateContent') {
    const choice = xmlChild(node, 'Choice') ?? xmlChild(node, 'Fallback');
    return identityOf(choice && xmlChildren(choice)[0]);
  }
  for (const child of xmlChildren(node)) {
    const found = xmlChild(child, 'cNvPr');
    if (found) return found;
  }
  return undefined;
}

// A name an editor makes of the id it hands out, as "Group 7", without the number.
function nameOf(identity: XmlNode | undefined): string | undefined {
  const {name, id} = identity?.attrs ?? {};
  if (name === undefined || name === '') return undefined;
  return id !== undefined && name.endsWith(` ${id}`) ? `${name.slice(0, -id.length)}#` : name;
}

const geometryOf = (anchor: XmlNode): XmlNode => ({
  name: anchor.name,
  attrs: anchor.attrs.editAs === undefined ? {} : {editAs: anchor.attrs.editAs},
  children: xmlChildren(anchor).filter((child) => GEOMETRY.has(localName(child.name))),
});

function traitsOf(node: XmlNode, coarse: boolean): ObjectTraits {
  const object = objectOf(node),
    identity = identityOf(object);
  const bare = (item: XmlNode): XmlNode => {
    const attrs = Object.fromEntries(
      Object.entries(item.attrs).filter(
        ([key]) =>
          !key.startsWith('xmlns') &&
          !(key === 'id' && ['cNvPr', 'stCxn', 'endCxn'].includes(localName(item.name))) &&
          !(key === 'name' && item === identity),
      ),
    );
    return {
      name: localName(item.name),
      attrs,
      children: item.children.map((child) => (typeof child === 'string' ? child : bare(child))),
    };
  };
  let place: string | undefined;
  if (object !== node) {
    // An editor renders a place in its own units, and what survives that is the cell.
    const from = xmlChild(node, 'from');
    place = coarse
      ? `${xmlText(xmlChild(from, 'col'))} ${xmlText(xmlChild(from, 'row'))}`
      : xmlSerialize(bare(geometryOf(node)));
  } else if (!coarse) {
    const box = xmlChildren(node)
      .map((child) => xmlChild(child, 'xfrm'))
      .find((found) => found !== undefined);
    place = box && xmlSerialize(bare(box));
  }
  return {
    id: identity?.attrs.id,
    name: nameOf(identity),
    kind: object === undefined ? '' : localName(object.name),
    content: object === undefined ? '' : xmlSerialize(bare(object)),
    place,
    text: object === undefined ? '' : textIn(object),
  };
}

const textIn = (node: XmlNode): string =>
  localName(node.name) === 't' ? xmlText(node) : xmlChildren(node).map(textIn).join('');

/** Which object is which, over the three drawings and into their groups. */
class Matches {
  /** The source's object of one in the baseline. */
  readonly source = new Map<XmlNode, XmlNode>();
  /** The baseline's object of one the editor wrote last. */
  readonly baseline = new Map<XmlNode, XmlNode>();

  pair(own: readonly XmlNode[], before: readonly XmlNode[], after: readonly XmlNode[]): void {
    const link = (
      from: readonly XmlNode[],
      to: readonly XmlNode[],
      into: Map<XmlNode, XmlNode>,
      rendered: boolean,
    ): void => {
      const pairs = (rendered ? pairRendered : pairObjects)(
        from.map((node) => traitsOf(node, rendered)),
        to.map((node) => traitsOf(node, rendered)),
      );
      for (const [toIndex, fromIndex] of pairs) {
        const target = to[toIndex],
          origin = from[fromIndex];
        if (target && origin) into.set(target, origin);
      }
    };
    link(own, before, this.source, true);
    link(before, after, this.baseline, false);
    const inside = (node: XmlNode | undefined): XmlNode[] => {
      const object = node && objectOf(node);
      return isGroup(object) ? members(object) : [];
    };
    for (const node of after) {
      const old = this.baseline.get(node);
      if (old === undefined || !isGroup(objectOf(node))) continue;
      const origin = this.source.get(old);
      this.pair(inside(origin), inside(old), inside(node));
    }
  }
}

const members = (group: XmlNode): XmlNode[] =>
  xmlChildren(group).filter((child) => OBJECTS.has(localName(child.name)));

class DrawingMerge {
  readonly #matches: Matches;
  /** The ids of the merged drawing for those of the baseline and of the edited one. */
  readonly #oldIds = new Map<string, string>();
  readonly #newIds = new Map<string, string>();
  readonly #prefixes: Readonly<Record<string, string>>;
  #lastId: number;

  constructor(matches: Matches, own: Drawing, after: Drawing, all: readonly XmlNode[]) {
    this.#matches = matches;
    this.#lastId = 0;
    const highest = (node: XmlNode): void => {
      if (localName(node.name) === 'cNvPr')
        this.#lastId = Math.max(this.#lastId, Number(node.attrs.id) || 0);
      for (const child of xmlChildren(node)) highest(child);
    };
    highest(own.tree);
    this.#prefixes = Object.fromEntries(
      Object.entries(after.tree.attrs).filter(
        ([key]) => key.startsWith('xmlns:') && own.tree.attrs[key] === undefined,
      ),
    );
    this.#number(all);
  }

  // Say what every id becomes before any object is merged: a connector may cite one that comes later.
  #number(after: readonly XmlNode[]): void {
    const note = (ids: Map<string, string>, from: string | undefined, to: string): void => {
      if (from !== undefined && !ids.has(from)) ids.set(from, to);
    };
    for (const node of after) {
      const old = this.#matches.baseline.get(node),
        own = old && this.#matches.source.get(old);
      const id = identityOf(own && objectOf(own))?.attrs.id ?? String(++this.#lastId);
      note(this.#newIds, identityOf(objectOf(node))?.attrs.id, id);
      if (old) note(this.#oldIds, identityOf(objectOf(old))?.attrs.id, id);
      const object = objectOf(node);
      if (isGroup(object)) this.#number(members(object));
    }
  }

  // An object of the baseline or the edited drawing in the terms of the merged one. What names it is left out
  // where the source's object has its own; one that is new gets the id set aside for it.
  #translated(node: XmlNode, ids: ReadonlyMap<string, string>, fresh: boolean): XmlNode {
    const attrs = {...node.attrs};
    const name = localName(node.name);
    if (name === 'cNvPr') {
      const id = attrs.id === undefined ? undefined : ids.get(attrs.id);
      if (fresh && id !== undefined) attrs.id = id;
      else delete attrs.id;
    }
    return {
      ...node,
      attrs,
      children: node.children.flatMap((child): (XmlNode | string)[] => {
        if (typeof child === 'string') return [child];
        if (!['stCxn', 'endCxn'].includes(localName(child.name)))
          return [this.#translated(child, ids, fresh)];
        // A connector whose end is on nothing known ends where it is drawn.
        const id = child.attrs.id === undefined ? undefined : ids.get(child.attrs.id);
        return id === undefined ? [] : [{...child, attrs: {...child.attrs, id}}];
      }),
    };
  }

  /** A list of objects, anchored or in a group, with the editor's changes; anything else in it stays. */
  list(
    own: readonly (XmlNode | string)[],
    before: readonly XmlNode[],
    after: readonly XmlNode[],
  ): (XmlNode | string)[] {
    const {source, baseline} = this.#matches;
    const kept = new Map<XmlNode, XmlNode>();
    const survivors: XmlNode[] = [];
    const added = new Map<XmlNode | undefined, XmlNode[]>();
    let previous: XmlNode | undefined;
    for (const node of after) {
      const old = baseline.get(node),
        origin = old && source.get(old);
      if (old && origin) {
        kept.set(origin, this.#merged(origin, old, node));
        survivors.push(origin);
        previous = origin;
        continue;
      }
      // One only the editor reads is in the source as something else, and nothing was done to it.
      if (old && this.#same(old, node)) continue;
      const list = added.get(previous) ?? [];
      list.push(this.#added(node));
      added.set(previous, list);
    }
    const shown = new Set(before.flatMap((node) => source.get(node) ?? []));
    const result = own.filter(
      (child) => typeof child === 'string' || !shown.has(child) || kept.has(child),
    );
    // Objects brought forward or sent back trade places among themselves; what the editor does not show
    // stays where it is between them.
    const survived = new Set(survivors);
    const earlier = before.flatMap((node) => {
      const origin = source.get(node);
      return origin && survived.has(origin) ? [origin] : [];
    });
    if (earlier.some((node, index) => node !== survivors[index])) {
      const order = survivors.values();
      result.forEach((child, index) => {
        if (typeof child !== 'string' && survived.has(child))
          result[index] = order.next().value ?? child;
      });
    }
    const last = result.findLast((child) => typeof child !== 'string' && survived.has(child));
    const first = result.findIndex((child) => typeof child !== 'string' && survived.has(child));
    const output = result.flatMap((child, index): (XmlNode | string)[] => {
      if (typeof child === 'string') return [child];
      const behind = child === last ? [] : (added.get(child) ?? []);
      return [
        ...(index === first ? (added.get(undefined) ?? []) : []),
        kept.get(child) ?? child,
        ...behind,
      ];
    });
    // What was put on top of everything is on top of what the editor does not show as well.
    if (typeof last === 'object') output.push(...(added.get(last) ?? []));
    else output.push(...(added.get(undefined) ?? []));
    return output;
  }

  #same(old: XmlNode, node: XmlNode): boolean {
    const [a, b] = this.#comparable(old, node);
    return sameXml(a, b);
  }

  // The two states of an object as its source is to see them, without what differs only by numbering.
  #comparable(old: XmlNode, node: XmlNode): [XmlNode, XmlNode] {
    const a = this.#translated(old, this.#oldIds, false),
      b = this.#translated(node, this.#newIds, false);
    const made = (item: XmlNode): string | undefined => nameOf(identityOf(objectOf(item)));
    const [x, y] = [identityOf(objectOf(a)), identityOf(objectOf(b))];
    if (x && y && made(old) === made(node)) {
      delete x.attrs.name;
      delete y.attrs.name;
    }
    return [a, b];
  }

  #merged(own: XmlNode, old: XmlNode, node: XmlNode): XmlNode {
    const [before, after] = this.#comparable(old, node);
    if (sameXml(before, after)) return own;
    const [object, was, is] = [objectOf(own), objectOf(before), objectOf(after)];
    if (object === undefined || was === undefined || is === undefined) return own;
    const body = this.#mergedObject(object, was, is, objectOf(old), objectOf(node));
    if (own === object) return body;
    const place = this.#place(own, before, after);
    const {editAs: _editAs, ...attrs} = own.attrs;
    return {
      name: place.name,
      attrs: {...this.#prefixes, ...attrs, ...place.attrs},
      children: [
        ...place.children,
        ...own.children.flatMap((child): (XmlNode | string)[] => {
          if (typeof child === 'string') return [child];
          if (GEOMETRY.has(localName(child.name))) return [];
          if (child === object) return [body];
          const name = localName(child.name);
          const [a, b] = [xmlChild(before, name), xmlChild(after, name)];
          return [a && b ? mergeXml(child, a, b) : child];
        }),
      ],
    };
  }

  // The place of an anchor. Between two anchors of one kind a move is what changed of it; between two kinds
  // the numbers mean different things, so the place is the editor's whole.
  #place(own: XmlNode, before: XmlNode, after: XmlNode): XmlNode {
    const place = geometryOf(own),
      [was, is] = [geometryOf(before), geometryOf(after)];
    if (sameXml(was, is)) return place;
    const kind = localName(own.name);
    const alike = kind === localName(before.name) && kind === localName(after.name);
    const next = alike ? mergeXml(place, was, is) : is;
    const attrs: Record<string, string> = {...next.attrs};
    // The attribute belongs to one kind of anchor and must not outlive the change to another.
    if (localName(next.name) !== 'twoCellAnchor') delete attrs.editAs;
    return {...next, attrs};
  }

  #mergedObject(
    own: XmlNode,
    before: XmlNode,
    after: XmlNode,
    old: XmlNode | undefined,
    node: XmlNode | undefined,
  ): XmlNode {
    const kind = localName(own.name);
    if (kind !== localName(before.name) || kind !== localName(after.name)) {
      const identity = identityOf(after),
        known = identityOf(own)?.attrs;
      if (identity) identity.attrs = {...known, ...identity.attrs};
      return after;
    }
    if (!isGroup(own) || !isGroup(old) || !isGroup(node)) return mergeXml(own, before, after);
    // The members of a group are objects of their own.
    const frame = (group: XmlNode): XmlNode => ({
      ...group,
      children: group.children.filter(
        (child) => typeof child === 'string' || !OBJECTS.has(localName(child.name)),
      ),
    });
    const merged = mergeXml(frame(own), frame(before), frame(after));
    const inside = this.list(members(own), members(old), members(node));
    const at = merged.children.findIndex(
      (child) => typeof child !== 'string' && localName(child.name) === 'extLst',
    );
    const end = at === -1 ? merged.children.length : at;
    return {
      ...merged,
      children: [...merged.children.slice(0, end), ...inside, ...merged.children.slice(end)],
    };
  }

  #added(node: XmlNode): XmlNode {
    const added = this.#translated(node, this.#newIds, true);
    return {...added, attrs: {...this.#prefixes, ...added.attrs}};
  }

  /** Give an id to whatever has none, which is what the editor put inside an object of the source. */
  complete(node: XmlNode): void {
    if (localName(node.name) === 'cNvPr' && node.attrs.id === undefined)
      node.attrs = {...node.attrs, id: String(++this.#lastId)};
    for (const child of xmlChildren(node)) this.complete(child);
  }
}

// Put relationships back where the tokens are: the source's own where it has one to the same target, and
// otherwise one of the edited drawing's, with the parts it reaches.
function relinked(tree: XmlNode, own: Drawing, after: Drawing, names: PartNames) {
  const parts: PreservedPart[] = [],
    rels = [...own.rels];
  const byToken = new Map<string, string>();
  for (const [id, token] of own.tokens) if (!byToken.has(token)) byToken.set(token, id);
  const offered = new Map<string, PreservedRelationship>();
  for (const rel of after.rels) {
    const token = after.tokens.get(rel.id);
    if (token !== undefined && !offered.has(token)) offered.set(token, rel);
  }
  const taken = new Set(rels.map((rel) => rel.id));
  const copied = new Map<string, string>();
  const copy = (path: string): string => {
    const known = copied.get(path);
    if (known !== undefined) return known;
    const part = after.parts.get(path);
    if (part === undefined) return path;
    const target = names.take(path);
    copied.set(path, target);
    parts.push({
      ...part,
      path: target,
      rels: part.rels.map((rel) =>
        rel.external ? rel : {...rel, targetPath: copy(rel.targetPath)},
      ),
    });
    return target;
  };
  let next = 1;
  const idOf = (token: string): string | undefined => {
    const known = byToken.get(token);
    if (known !== undefined) return known;
    const rel = offered.get(token);
    if (rel === undefined) return undefined;
    while (taken.has(`rId${next}`)) next++;
    const id = `rId${next}`;
    taken.add(id);
    byToken.set(token, id);
    rels.push({...rel, id, targetPath: rel.external ? rel.targetPath : copy(rel.targetPath)});
    return id;
  };
  const used = new Set<string>();
  const link = (node: XmlNode): XmlNode => ({
    ...node,
    attrs: Object.fromEntries(
      Object.entries(node.attrs).flatMap(([key, value]) => {
        const id = value.startsWith(TARGET) ? idOf(value) : value;
        if (id !== undefined && key.includes(':')) used.add(id);
        return id === undefined ? [] : [[key, id]];
      }),
    ),
    children: node.children.map((child) => (typeof child === 'string' ? child : link(child))),
  });
  const linked = link(tree);
  // A picture nothing shows any more goes with what showed it.
  const live = rels.filter((rel) => !rel.type.endsWith('/image') || used.has(rel.id));
  return {tree: linked, rels: live, parts};
}

/**
 * Bring the editor's changes to the shapes and pictures of a sheet into its source's drawing. The drawing is
 * left as it is where the editor changed nothing.
 */
export function mergeDrawings(
  source: Worksheet,
  baseline: Worksheet,
  edited: Worksheet,
  original: Workbook,
  before: Workbook,
  after: Workbook,
  names: PartNames,
): void {
  const references = [drawingOf(before, baseline), drawingOf(after, edited)] as const;
  if (references[0] === undefined && references[1] === undefined) return;
  const targets = new Targets();
  const old = openDrawing(references[0], targets),
    next = openDrawing(references[1], targets);
  const anchors = ({tree, rels}: Drawing): XmlNode[] =>
    xmlChildren(tree).filter(
      (node) => ANCHORS.has(localName(node.name)) && !holdsChart(node, rels),
    );
  const was = anchors(old),
    is = anchors(next);
  if (was.length === is.length && was.every((node, index) => sameXml(node, is[index] ?? node)))
    return;

  const own = openDrawing(drawingOf(original, source), targets);
  const matches = new Matches();
  matches.pair(anchors(own), was, is);
  const merge = new DrawingMerge(matches, own, next, is);
  const children = merge.list(own.tree.children, was, is);
  if (
    children.length === own.tree.children.length &&
    children.every((child, index) => child === own.tree.children[index])
  )
    return;
  const merged: XmlNode = {...own.tree, children};
  merge.complete(merged);
  const {tree, rels, parts} = relinked(merged, own, next, names);

  const kept = own.reference !== undefined && source.preservedReferences.includes(own.reference);
  original.importImages(source, {
    anchored: [],
    background: original.exportImages(source).background,
  });
  const others = source.preservedReferences.filter((ref) => ref.element !== 'drawing');
  source[INTERNAL].shapes.splice(0);
  source[INTERNAL].replacePreservedReferences(others);
  if (xmlChildren(tree).length === 0) return;
  const text = XML_DECLARATION + xmlSerialize(tree);
  // Pictures the model held get a drawing of their own name: the rendered one's is anybody's.
  const reference = own.reference && (kept ? own.reference : adoptParts(own.reference, names));
  const entryPath = reference?.entryPath ?? names.take('xl/drawings/drawing.xml');
  const entry: PreservedPart = {
    path: entryPath,
    contentType:
      reference?.parts.find((part) => part.path === entryPath)?.contentType ?? DRAWING_TYPE,
    bytes: encoder.encode(text),
    rels: rels.map((rel) => {
      const renamed = reference?.parts
        .find((part) => part.path === entryPath)
        ?.rels.find((item) => item.id === rel.id);
      return renamed ?? rel;
    }),
  };
  source[INTERNAL].replacePreservedReferences([
    ...others,
    {
      ...(reference ?? {element: 'drawing' as const, relType: DRAWING_REL}),
      entryPath,
      parts: [
        entry,
        ...(reference?.parts.filter((part) => part.path !== entryPath) ?? []),
        ...parts,
      ],
    },
  ]);
  source[INTERNAL].shapes.push(...importedShapes(text));
}

/** An anchor a merge gives a chart: what changed of the source's, or the editor's whole if it is of another kind. */
export function mergeChartAnchor(
  own: ImageAnchor,
  before: ImageAnchor,
  after: ImageAnchor,
): ImageAnchor {
  if (modelEqual(before, after)) return own;
  const kind = isOneCellAnchor(after);
  return isOneCellAnchor(own) === kind && isOneCellAnchor(before) === kind
    ? (patchModel(own, before, after) ?? after)
    : after;
}
