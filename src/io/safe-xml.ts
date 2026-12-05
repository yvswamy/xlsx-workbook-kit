import { InvalidWorkbookError, ResourceLimitError } from '../errors.js';

export interface XmlNode {
  readonly name: string;
  readonly attributes: Readonly<Record<string, string>>;
  readonly children: XmlNode[];
  text: string;
  readonly textParts: string[];
}

export interface XmlParseLimits {
  maxNodes?: number;
  maxDepth?: number;
}

const DEFAULT_XML_LIMITS: Required<XmlParseLimits> = { maxNodes: 1_000_000, maxDepth: 64 };

/** A small, non-validating XML reader for OOXML parts. DTDs and custom entities are always rejected. */
export function parseSafeXml(source: string, limits: XmlParseLimits = {}): XmlNode {
  if (/<!\s*(?:DOCTYPE|ENTITY)\b/i.test(source)) {
    throw new InvalidWorkbookError('DTD and entity declarations are not allowed in workbook XML.');
  }

  const maxNodes = limits.maxNodes ?? DEFAULT_XML_LIMITS.maxNodes;
  const maxDepth = limits.maxDepth ?? DEFAULT_XML_LIMITS.maxDepth;
  const root: XmlNode = { name: '#document', attributes: {}, children: [], text: '', textParts: [] };
  const stack: XmlNode[] = [root];
  let cursor = 0;
  let nodeCount = 0;

  while (cursor < source.length) {
    if (source[cursor] !== '<') {
      const end = source.indexOf('<', cursor);
      const next = end < 0 ? source.length : end;
      const decoded = decodeXmlEntities(source.slice(cursor, next));
      if (stack.length === 1 && decoded.trim().length > 0) throw new InvalidWorkbookError('Text is not allowed outside the XML root element.');
      stack.at(-1)!.textParts.push(decoded);
      cursor = next;
      continue;
    }

    if (source.startsWith('<!--', cursor)) {
      const end = source.indexOf('-->', cursor + 4);
      if (end < 0) throw new InvalidWorkbookError('Workbook XML contains an unterminated comment.');
      if (source.slice(cursor + 4, end).includes('--')) throw new InvalidWorkbookError('Workbook XML contains an invalid comment.');
      cursor = end + 3;
      continue;
    }
    if (source.startsWith('<![CDATA[', cursor)) {
      const end = source.indexOf(']]>', cursor + 9);
      if (end < 0) throw new InvalidWorkbookError('Workbook XML contains an unterminated CDATA section.');
      const cdata = source.slice(cursor + 9, end);
      assertXmlCharacters(cdata);
      stack.at(-1)!.textParts.push(cdata);
      cursor = end + 3;
      continue;
    }
    if (source.startsWith('<?', cursor)) {
      const end = source.indexOf('?>', cursor + 2);
      if (end < 0) throw new InvalidWorkbookError('Workbook XML contains an unterminated processing instruction.');
      const instruction = source.slice(cursor + 2, end).trim();
      if (cursor !== 0 || !/^xml(?:\s|$)/i.test(instruction)) {
        throw new InvalidWorkbookError('Unsupported processing instruction in workbook XML.');
      }
      if (/encoding\s*=\s*["'](?!utf-?8["'])[^"']+["']/i.test(instruction)) {
        throw new InvalidWorkbookError('Only UTF-8 workbook XML is supported.');
      }
      cursor = end + 2;
      continue;
    }
    if (source.startsWith('<!', cursor)) throw new InvalidWorkbookError('Unsupported XML declaration in workbook XML.');

    const tagEnd = findTagEnd(source, cursor + 1);
    if (tagEnd < 0) throw new InvalidWorkbookError('Workbook XML contains an unterminated tag.');
    const rawTag = source.slice(cursor + 1, tagEnd);
    if (rawTag.startsWith('/')) {
      const closingName = rawTag.slice(1).trim();
      const open = stack.pop();
      if (!open || open === root || open.name !== closingName) {
        throw new InvalidWorkbookError(`Workbook XML has a mismatched closing tag: ${closingName}.`);
      }
      cursor = tagEnd + 1;
      continue;
    }

    const selfClosing = /\/\s*$/.test(rawTag);
    const content = selfClosing ? rawTag.replace(/\/\s*$/, '') : rawTag;
    const parsed = parseStartTag(content);
    const node: XmlNode = { name: parsed.name, attributes: parsed.attributes, children: [], text: '', textParts: [] };
    stack.at(-1)!.children.push(node);
    nodeCount += 1;
    if (nodeCount > maxNodes) throw new ResourceLimitError(`XML contains more than ${maxNodes} elements.`);
    if (!selfClosing) {
      stack.push(node);
      if (stack.length - 1 > maxDepth) throw new ResourceLimitError(`XML nesting exceeds ${maxDepth} levels.`);
    }
    cursor = tagEnd + 1;
  }

  if (stack.length !== 1) throw new InvalidWorkbookError(`Workbook XML is missing a closing tag for ${stack.at(-1)!.name}.`);
  if (root.children.length !== 1) throw new InvalidWorkbookError('Workbook XML must contain exactly one root element.');
  const documentRoot = root.children[0]!;
  finalizeText(documentRoot);
  return documentRoot;
}

export function descendants(node: XmlNode, localName: string): XmlNode[] {
  const result: XmlNode[] = [];
  const visit = (current: XmlNode) => {
    for (const child of current.children) {
      if (localNameOf(child.name) === localName) result.push(child);
      visit(child);
    }
  };
  visit(node);
  return result;
}

export function child(node: XmlNode, localName: string): XmlNode | undefined {
  return node.children.find(item => localNameOf(item.name) === localName);
}

export function localNameOf(name: string): string {
  const separator = name.indexOf(':');
  return separator < 0 ? name : name.slice(separator + 1);
}

export function textContent(node: XmlNode): string {
  return node.text + node.children.map(textContent).join('');
}

function findTagEnd(source: string, start: number): number {
  let quote = '';
  for (let index = start; index < source.length; index += 1) {
    const character = source[index]!;
    if (quote) {
      if (character === quote) quote = '';
    } else if (character === '"' || character === "'") {
      quote = character;
    } else if (character === '>') {
      return index;
    }
  }
  return -1;
}

function parseStartTag(content: string): { name: string; attributes: Record<string, string> } {
  const nameMatch = /^\s*([A-Za-z_][A-Za-z0-9_.:-]*)/.exec(content);
  if (!nameMatch) throw new InvalidWorkbookError('Workbook XML contains an invalid element name.');
  const name = nameMatch[1]!;
  const attributes: Record<string, string> = Object.create(null) as Record<string, string>;
  let cursor = nameMatch[0].length;

  while (cursor < content.length) {
    while (/\s/.test(content[cursor] ?? '')) cursor += 1;
    if (cursor >= content.length) break;
    const attributeMatch = /^([A-Za-z_][A-Za-z0-9_.:-]*)\s*=\s*("([^"]*)"|'([^']*)')/.exec(content.slice(cursor));
    if (!attributeMatch) throw new InvalidWorkbookError(`Workbook XML contains a malformed attribute in <${name}>.`);
    const attributeName = attributeMatch[1]!;
    const attributeValue = attributeMatch[3] ?? attributeMatch[4] ?? '';
    if (attributeValue.includes('<')) throw new InvalidWorkbookError(`Workbook XML contains an unescaped < in attribute ${attributeName}.`);
    if (Object.hasOwn(attributes, attributeName)) throw new InvalidWorkbookError(`Workbook XML contains a duplicate attribute: ${attributeName}.`);
    attributes[attributeName] = decodeXmlEntities(attributeValue);
    cursor += attributeMatch[0].length;
  }
  return { name, attributes };
}

function decodeXmlEntities(value: string): string {
  assertXmlCharacters(value);
  if (/&(?!amp;|lt;|gt;|quot;|apos;|#\d+;|#x[\da-f]+;)/i.test(value)) {
    throw new InvalidWorkbookError('Workbook XML contains an invalid or unsupported entity reference.');
  }
  return value.replace(/&([^;]+);/g, (_match, entity: string) => {
    switch (entity) {
      case 'amp': return '&';
      case 'lt': return '<';
      case 'gt': return '>';
      case 'quot': return '"';
      case 'apos': return "'";
      default: {
        const numeric = entity.startsWith('#x') || entity.startsWith('#X')
          ? Number.parseInt(entity.slice(2), 16)
          : entity.startsWith('#') ? Number.parseInt(entity.slice(1), 10) : NaN;
        if (!Number.isInteger(numeric) || !isAllowedXmlCodePoint(numeric)) {
          throw new InvalidWorkbookError(`Workbook XML contains an unsupported entity: &${entity};`);
        }
        return String.fromCodePoint(numeric);
      }
    }
  });
}

function isAllowedXmlCodePoint(codePoint: number): boolean {
  return codePoint === 0x9 || codePoint === 0xa || codePoint === 0xd ||
    (codePoint >= 0x20 && codePoint <= 0xd7ff) ||
    (codePoint >= 0xe000 && codePoint <= 0xfffd) ||
    (codePoint >= 0x10000 && codePoint <= 0x10ffff);
}

function finalizeText(node: XmlNode): void {
  node.text = node.textParts.join('');
  node.textParts.length = 0;
  for (const childNode of node.children) finalizeText(childNode);
}

function assertXmlCharacters(value: string): void {
  for (const character of value) {
    if (!isAllowedXmlCodePoint(character.codePointAt(0)!)) {
      throw new InvalidWorkbookError('Workbook XML contains a character that is not allowed by XML 1.0.');
    }
  }
}
