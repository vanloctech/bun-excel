/** Bun's native, non-compact XML tree. No intermediate application tree. */
export interface XMLNode {
  name: string;
  attributes: Record<string, string>;
  children: Array<
    XMLNode | string | { comment: string } | { target: string; data: string }
  >;
}

// Structural declaration for consumers using older @types/bun releases.
const xml = (
  Bun as typeof Bun & {
    XML: { parse(input: string, options: { compact: false }): XMLNode };
  }
).XML;
export const MAX_XML_SIZE = 50 * 1024 * 1024;
const MAX_XML_NODES = 500_000;

export function isElement(node: XMLNode['children'][number]): node is XMLNode {
  return typeof node === 'object' && 'name' in node;
}

export function* elementChildren(node: XMLNode): Generator<XMLNode> {
  for (const child of node.children) if (isElement(child)) yield child;
}

export function parseXML(input: string): XMLNode {
  if (input.length > MAX_XML_SIZE) throw new Error('XML input too large');
  if (!xml) throw new Error('bun-excel requires Bun 1.4.5 or newer');
  // One pre-parse scan, because Bun.XML materializes the whole tree before
  // validate() runs:
  // - OOXML does not need DTDs: reject real declarations up front.
  // - Bound the element count from start tags. Comments, CDATA and processing
  //   instructions are skipped: their text may hold literal '<' (and
  //   declaration-like text) without creating elements. Text and attribute
  //   values cannot contain a raw '<', so every other '<' starts a tag.
  let tags = 0;
  let offset = 0;
  while ((offset = input.indexOf('<', offset)) !== -1) {
    let terminator: string | undefined;
    if (input.startsWith('<!--', offset)) terminator = '-->';
    else if (input.startsWith('<![CDATA[', offset)) terminator = ']]>';
    else if (input.startsWith('<?', offset)) terminator = '?>';
    if (terminator) {
      const end = input.indexOf(terminator, offset + 2);
      // Unterminated: leave the error to the parser.
      if (end < 0) break;
      offset = end + terminator.length;
      continue;
    }
    if (input.startsWith('<!', offset))
      throw new Error('DTD and declarations are not allowed in XLSX XML');
    if (input.charCodeAt(offset + 1) !== 47 && ++tags > MAX_XML_NODES)
      throw new Error(
        `XML parsing aborted: exceeded maximum node count (${MAX_XML_NODES})`,
      );
    offset++;
  }
  const root = xml.parse(input, { compact: false });
  let count = 0;
  function validate(node: XMLNode, depth: number): void {
    if (depth >= 100)
      throw new Error('XML parsing aborted: exceeded maximum depth (100)');
    if (++count > MAX_XML_NODES)
      throw new Error(
        `XML parsing aborted: exceeded maximum node count (${MAX_XML_NODES})`,
      );
    for (const key of ['__proto__', 'constructor', 'prototype']) {
      if (Object.hasOwn(node.attributes, key)) delete node.attributes[key];
    }
    for (const child of node.children)
      if (isElement(child)) validate(child, depth + 1);
  }
  validate(root, 1);
  return root;
}

export function findChild(node: XMLNode, tag: string): XMLNode | undefined {
  for (const child of node.children) {
    if (
      isElement(child) &&
      (child.name === tag || child.name.endsWith(`:${tag}`))
    )
      return child;
  }
  return undefined;
}

export function findChildren(node: XMLNode, tag: string): XMLNode[] {
  return node.children.filter(
    (child): child is XMLNode =>
      isElement(child) &&
      (child.name === tag || child.name.endsWith(`:${tag}`)),
  );
}

export function getTextContent(node: XMLNode | undefined): string {
  if (!node) return '';
  let text = '';
  for (const child of node.children) {
    if (typeof child === 'string') text += child;
    else if (isElement(child)) text += getTextContent(child);
  }
  return text;
}
