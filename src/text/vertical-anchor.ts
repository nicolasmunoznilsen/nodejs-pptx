import { readAttr, type XmlNode } from '../ooxml/xml.js';

/**
 * Vertical anchoring of a text frame, mirroring the `ST_TextAnchoringType` values of
 * `a:bodyPr/@anchor`.
 */
export type VerticalAnchor = 'top' | 'middle' | 'bottom';

/** Public vertical-anchor name -> OOXML `anchor` value. */
export const VERTICAL_ANCHOR_TO_OOXML: Readonly<Record<VerticalAnchor, string>> = Object.freeze({
  top: 't',
  middle: 'ctr',
  bottom: 'b',
});

/** OOXML `anchor` value -> public vertical-anchor name. */
export const OOXML_TO_VERTICAL_ANCHOR: Readonly<Record<string, VerticalAnchor>> = Object.freeze(
  Object.fromEntries(
    Object.entries(VERTICAL_ANCHOR_TO_OOXML).map(([name, value]) => [value, name as VerticalAnchor]),
  ) as Record<string, VerticalAnchor>,
);

/** Resolve a public vertical-anchor name to its OOXML value. */
export function verticalAnchorToOoxml(value: unknown): string | undefined {
  if (typeof value !== 'string' || !Object.hasOwn(VERTICAL_ANCHOR_TO_OOXML, value)) return undefined;
  return (VERTICAL_ANCHOR_TO_OOXML as Record<string, string>)[value];
}

/** Resolve an OOXML vertical-anchor value to its public name. */
export function verticalAnchorFromOoxml(raw: unknown): VerticalAnchor | undefined {
  if (typeof raw !== 'string' || !Object.hasOwn(OOXML_TO_VERTICAL_ANCHOR, raw)) return undefined;
  return OOXML_TO_VERTICAL_ANCHOR[raw];
}

/** Read `a:bodyPr/@anchor`; unknown values are reported as inherited. */
export function readVerticalAnchor(bodyPr: XmlNode | undefined): VerticalAnchor | undefined {
  return verticalAnchorFromOoxml(readAttr(bodyPr, 'anchor'));
}

/** Write or clear `a:bodyPr/@anchor`, including a namespace-prefixed attribute. */
export function writeVerticalAnchor(bodyPr: XmlNode, value: VerticalAnchor | undefined): void {
  const raw = value === undefined ? undefined : verticalAnchorToOoxml(value);
  if (value !== undefined && raw === undefined) throw new TypeError(describeInvalidVerticalAnchor(value));
  // `readAttr` accepts namespace-prefixed attributes. Remove every spelling of
  // anchor on an explicit write so clearing cannot leave a second value behind.
  for (const key of Object.keys(bodyPr)) {
    if (!key.startsWith('@_')) continue;
    const name = key.slice(2);
    if (name === 'anchor' || name.endsWith(':anchor')) delete bodyPr[key];
  }
  if (raw !== undefined) bodyPr['@_anchor'] = raw;
}

/** @internal Shared message for rejected vertical-anchor values. */
function describeInvalidVerticalAnchor(value: unknown): string {
  return `Invalid vertical anchor: ${JSON.stringify(value)}. Expected one of: ${Object.keys(VERTICAL_ANCHOR_TO_OOXML).join(', ')}, or undefined.`;
}

/** Validate a public vertical-anchor value before any XML is changed. */
export function assertVerticalAnchor(value: unknown): VerticalAnchor | undefined {
  if (value === undefined) return undefined;
  if (verticalAnchorToOoxml(value) === undefined) {
    throw new TypeError(describeInvalidVerticalAnchor(value));
  }
  return value as VerticalAnchor;
}
