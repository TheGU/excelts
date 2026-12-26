import type { ImagePlacement } from '../../core/image.js';
import { checkedKeptChart } from '../../core/chart.js';
import type {
  AttributeSlot,
  CornerSlot,
  KeptChart,
  KeptDrawing,
  KeptRelationship,
  KeptXml,
} from '../../core/preserved.js';
import type { Worksheet } from '../../core/worksheet.js';
import { descendants, native, readDrawing } from '../drawing.js';
import { drawingBindings, drawingMain, drawingNs } from '../xml.js';
import { invalid, optional, optionalPart, type Budget } from './budget.js';
import { ChildCaptures, compatibility } from './capture.js';
import type { KeptParts } from './kept-parts.js';
import { ReferenceRules } from './kept-rules.js';
import { child, type XmlAttribute, type XmlNode } from './node.js';
import type { Package } from './package.js';

// What an anchor needs besides its object.
const positions = {
  oneCellAnchor: ['from', 'ext'],
  twoCellAnchor: ['from', 'to'],
  absoluteAnchor: ['pos', 'ext'],
};
const anchors = Object.keys(positions);
const frame = ['from', 'to', 'pos', 'ext', 'clientData'];
const isDrawing = ({ uri, name }: XmlNode, names: readonly string[]) =>
  uri === drawingNs && names.includes(name);

/** The rules for one anchor, or for alternate content around anchors. */
class AnchorRules extends ReferenceRules {
  readonly shapeIds = new Set<number>();
  #editAs: string | undefined;
  #root: XmlNode | undefined;

  protected override reference(attribute: string, id: string): AttributeSlot {
    return { slot: 'relationship', attribute, id };
  }
  override attribute(attribute: XmlAttribute, element: XmlNode) {
    if (attribute.name === 'id' && ['cNvPr', 'stCxn', 'endCxn'].includes(element.name)) {
      const id = Number(attribute.value);
      if (Number.isSafeInteger(id) && id > 0) this.shapeIds.add(id);
    }
    return super.attribute(attribute, element);
  }
  override element(node: XmlNode, parent: XmlNode | undefined) {
    this.#root ??= node;
    if (!parent && !isDrawing(node, anchors))
      if (node.name !== 'AlternateContent' || node.uri !== compatibility) invalid('UNSUPPORTED');
    if (parent && parent.name !== 'absoluteAnchor' && isDrawing(parent, anchors)) {
      // A picture on its own is an image placement.
      if (parent === this.#root && isDrawing(node, ['pic'])) invalid('UNSUPPORTED');
      if (isDrawing(node, ['from', 'to'])) {
        this.#editAs = parent.name === 'twoCellAnchor' ? parent.attrs.editAs : undefined;
        return 'replace';
      }
    }
    return super.element(node, parent);
  }
  replace(node: XmlNode, prefix: string): CornerSlot {
    const element = node.name === 'to' ? 'to' : 'from';
    const editAs = this.#editAs;
    return {
      slot: 'corner',
      element,
      prefix,
      ...native(node),
      ...(element === 'from' && (editAs === 'oneCell' || editAs === 'absolute') && { editAs }),
    };
  }
}

function isComplete({ name, children }: XmlNode): boolean {
  const needed = positions[name as keyof typeof positions];
  return (
    needed.every((item) => children.some((node) => isDrawing(node, [item]))) &&
    children.some((node) => !isDrawing(node, frame))
  );
}

/** The ID of the chart that an anchor holds directly, so not of one inside a group. */
function chartId({ children }: XmlNode): string | undefined {
  // Excel wraps the newer charts, and shows older versions a text instead.
  const objects = children.flatMap((node) =>
    node.name === 'AlternateContent' && node.uri === compatibility
      ? (node.children.find(({ name }) => name === 'Choice')?.children ?? [])
      : [node],
  );
  const frame = objects.find((node) => isDrawing(node, ['graphicFrame']));
  const inside = (node: XmlNode | undefined, name: string) =>
    node?.children.find((item) => item.name === name && item.uri === drawingMain);
  const chart = inside(inside(frame, 'graphic'), 'graphicData')?.children[0];
  return chart?.name === 'chart' ? chart.attrs['r:id'] : undefined;
}
function readChart(
  anchor: XmlNode,
  xml: KeptXml,
  relationships: readonly KeptRelationship[],
  keptParts: KeptParts,
): KeptChart | undefined {
  const id = chartId(anchor);
  const found = relationships.find((item) => item.id === id);
  const options = found && keptParts.chart(found.target);
  if (!options) return undefined;
  const sized = anchor.name === 'oneCellAnchor';
  const { cx, cy } = child(anchor, 'ext')?.attrs ?? {};
  const chart = {
    options,
    editAs: (anchor.attrs.editAs ?? (sized ? 'oneCell' : 'twoCell')) as KeptChart['editAs'],
    ...(sized && { ext: { width: Number(cx) / 9525, height: Number(cy) / 9525 } }),
  };
  // One without a usable place is kept but not listed.
  return optional(() => checkedKeptChart(chart, xml));
}

/** The pictures of a drawing part as placements, and every other object as kept markup. */
export function readDrawings(
  sheet: Worksheet,
  pkg: Package,
  path: string,
  context: { budget: Budget; imageIds: ReadonlyMap<string, number>; keptParts: KeptParts },
): { images: ImagePlacement[]; drawings: KeptDrawing[] } {
  const { budget, imageIds, keptParts } = context;
  const captures = new ChildCaptures(budget, () => new AnchorRules(), drawingBindings);
  const root = pkg.drawing(path, captures);
  const rels = pkg.relationships(path);
  const images: ImagePlacement[] = [];
  const drawings: KeptDrawing[] = [];
  for (const node of root.children) {
    const only = { ...root, children: [node] };
    const own = readDrawing(sheet, only, rels, imageIds);
    const found = captures.found.get(node);
    const inside = found ? descendants(only, anchors) : [];
    if (found && inside.length && inside.every(isComplete)) {
      const { xml, rules } = found;
      const relationships = optionalPart(() => keptParts.drawing(rules.references, rels));
      if (relationships) {
        const [anchor, other] = inside;
        const chart =
          anchor && !other ? readChart(anchor, xml, relationships, keptParts) : undefined;
        drawings.push({
          index: images.length,
          xml,
          shapeIds: [...rules.shapeIds],
          relationships,
          ...(own.length && { pictures: own.map(({ model }) => model) }),
          ...(chart && { chart }),
        });
      }
    }
    images.push(...own);
  }
  return { images, drawings };
}
