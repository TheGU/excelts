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
