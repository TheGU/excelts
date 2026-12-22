import { invalid } from './budget.js';

export interface XmlNode {
  name: string;
  uri: string;
  attrs: Record<string, string>;
  children: XmlNode[];
  text: string;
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
