// A sheet's `<legacyDrawing>`: one VML part drawing both the boxes of its notes and its form controls,
// ActiveX controls and embedded objects.
//
// The notes' boxes are the model's, drawn afresh from the notes. The rest is nothing the model holds, and
// the `<controls>` and `<oleObjects>` a sheet carries through a round trip name their shapes in this part,
// so a part regenerated from the notes alone would leave them pointing at nothing. This keeps those shapes
// and puts the notes' boxes beside them, since a sheet has room for one such drawing.
//
// The part is read as text. VML is written by hand in half the toolchains that emit it, and a part with an
// unclosed `<br>` is one Excel opens.

import {type CommentCell, vmlDrawingXml} from './comments.ts';

const SHAPE = /<((?:[\w.-]+:)?shape)\b(?:[^>"']|"[^"]*"|'[^']*')*?(?:\/>|>[\s\S]*?<\/\1\s*>)/g;
const NOTE = /\bObjectType\s*=\s*["']Note["']/i;

/** Whether the drawing holds any shape that is no note's box. */
export function drawsControls(vml: string): boolean {
  return (vml.match(SHAPE) ?? []).some((shape) => !NOTE.test(shape));
}

/** The drawing with its notes' boxes replaced by one for each of `comments`. */
export function withNoteBoxes(vml: string, comments: readonly CommentCell[]): string {
  const controls = vml.replace(SHAPE, (shape) => (NOTE.test(shape) ? '' : shape));
  if (comments.length === 0) return controls;
  const end = controls.lastIndexOf('</');
  if (end === -1) return controls;
  // Shape ids are drawn from the blocks of 1024 the drawing's `idmap` claims, so the boxes are numbered on
  // from the ones in use.
  const used = [...controls.matchAll(/_x0000_s(\d+)/g)].map((match) => Number(match[1]));
  const block = Number(/<(?:[\w.-]+:)?idmap\b[^>]*\bdata\s*=\s*["'](\d+)/.exec(controls)?.[1] ?? 1);
  const next = used.reduce((highest, id) => Math.max(highest, id), block * 1024) + 1;
  const boxes = vmlDrawingXml(comments, next);
  const from = boxes.indexOf('<v:shapetype'),
    shapes = boxes.indexOf('<v:shape ');
  const typed = /\bid\s*=\s*["']_x0000_t202["']/.test(controls);
  return (
    controls.slice(0, end) +
    boxes.slice(typed ? shapes : from, boxes.lastIndexOf('</xml>')) +
    controls.slice(end)
  );
}
