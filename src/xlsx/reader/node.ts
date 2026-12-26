import { invalid } from './budget.js';

export interface XmlNode {
  name: string;
  uri: string;
  attrs: Record<string, string>;
  children: XmlNode[];
  text: string;
}

/** An attribute as the parser delivers it, with its prefix. */
export interface XmlAttribute {
  name: string;
  prefix: string;
  local: string;
  uri: string;
  value: string;
}

/** A start tag as the parser delivers it. The declarations of the package cannot name
 * the types of the parser, because consumers do not have them. */
export interface XmlTag {
  name: string;
  prefix: string;
  local: string;
  uri: string;
  attributes: Record<string, XmlAttribute>;
}

export function children(node: XmlNode, name: string): XmlNode[] {
  return node.children.filter((item) => item.uri === node.uri && item.name === name);
}

export function child(node: XmlNode, name: string): XmlNode | undefined {
  return node.children.find((item) => item.uri === node.uri && item.name === name);
}

export function readFlag(value: string): boolean {
  if (value === '1' || value === 'true') return true;
  if (value === '0' || value === 'false') return false;
  return invalid();
}
