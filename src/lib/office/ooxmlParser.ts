/**
 * Pure, zero-dependency XML tree parser for OOXML (.docx / .odt / .xlsx) files.
 * Works identically in both browser and Node.js (`node:test`), properly handles
 * nested same-name elements (e.g. nested <w:tbl>), XML namespaces, self-closing tags,
 * CDATA sections, and XML entities.
 */

export interface XmlNode {
  tag: string;
  localName: string;
  attrs: Record<string, string>;
  children: Array<XmlNode | string>;
}

export function decodeXmlEntities(input: string): string {
  if (!input.includes('&')) return input;
  return input
    .replace(/&#x([0-9a-fA-F]+);/g, (_, hex: string) => {
      const cp = parseInt(hex, 16);
      return Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff
        ? String.fromCodePoint(cp)
        : '';
    })
    .replace(/&#(\d+);/g, (_, dec: string) => {
      const cp = parseInt(dec, 10);
      return Number.isFinite(cp) && cp >= 0 && cp <= 0x10ffff
        ? String.fromCodePoint(cp)
        : '';
    })
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&nbsp;/g, '\u00a0')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&amp;/g, '&');
}

export function getLocalName(tagOrAttr: string): string {
  const idx = tagOrAttr.indexOf(':');
  return idx >= 0 ? tagOrAttr.slice(idx + 1) : tagOrAttr;
}

function parseAttributes(attrString: string): Record<string, string> {
  const attrs: Record<string, string> = {};
  const attrRegex = /([^\s=/>]+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;
  let match: RegExpExecArray | null = attrRegex.exec(attrString);
  while (match) {
    const key = match[1];
    const val = decodeXmlEntities(match[2] ?? match[3] ?? '');
    attrs[key] = val;
    const local = getLocalName(key);
    if (!(local in attrs)) {
      attrs[local] = val;
    }
    match = attrRegex.exec(attrString);
  }
  return attrs;
}

export function parseXml(xml: string): XmlNode | null {
  const root: XmlNode = {
    tag: '__root__',
    localName: '__root__',
    attrs: {},
    children: [],
  };
  const stack: XmlNode[] = [root];

  const len = xml.length;
  let i = 0;

  while (i < len) {
    const lt = xml.indexOf('<', i);
    if (lt === -1) {
      const tail = xml.slice(i);
      if (tail) stack[stack.length - 1].children.push(decodeXmlEntities(tail));
      break;
    }

    if (lt > i) {
      const text = xml.slice(i, lt);
      if (text) stack[stack.length - 1].children.push(decodeXmlEntities(text));
    }

    // Comment <!-- ... -->
    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      i = end === -1 ? len : end + 3;
      continue;
    }

    // CDATA <![CDATA[ ... ]]>
    if (xml.startsWith('<![CDATA[', lt)) {
      const end = xml.indexOf(']]>', lt + 9);
      const data = end === -1 ? xml.slice(lt + 9) : xml.slice(lt + 9, end);
      stack[stack.length - 1].children.push(data);
      i = end === -1 ? len : end + 3;
      continue;
    }

    // Processing instruction <? ... ?>
    if (xml.startsWith('<?', lt)) {
      const end = xml.indexOf('?>', lt + 2);
      i = end === -1 ? len : end + 2;
      continue;
    }

    // DOCTYPE / declaration <! ... >
    if (xml.startsWith('<!', lt)) {
      const end = xml.indexOf('>', lt + 2);
      i = end === -1 ? len : end + 1;
      continue;
    }

    // Find closing '>' respecting quotes
    let gt = lt + 1;
    let inQuote: '"' | "'" | null = null;
    while (gt < len) {
      const ch = xml[gt];
      if (inQuote) {
        if (ch === inQuote) inQuote = null;
      } else if (ch === '"' || ch === "'") {
        inQuote = ch;
      } else if (ch === '>') {
        break;
      }
      gt++;
    }
    if (gt >= len) break;

    const rawTag = xml.slice(lt + 1, gt).trim();
    i = gt + 1;
    if (!rawTag) continue;

    // Closing tag </...>
    if (rawTag.startsWith('/')) {
      const closeName = rawTag.slice(1).trim();
      const closeLocal = getLocalName(closeName);
      for (let s = stack.length - 1; s >= 1; s--) {
        if (stack[s].tag === closeName || stack[s].localName === closeLocal) {
          stack.length = s;
          break;
        }
      }
      continue;
    }

    const selfClosing = rawTag.endsWith('/');
    const inner = selfClosing ? rawTag.slice(0, -1).trim() : rawTag;
    const spaceIdx = inner.search(/[\s\t\r\n]/);
    const tagName = spaceIdx === -1 ? inner : inner.slice(0, spaceIdx);
    const attrPart = spaceIdx === -1 ? '' : inner.slice(spaceIdx + 1);

    const node: XmlNode = {
      tag: tagName,
      localName: getLocalName(tagName),
      attrs: attrPart ? parseAttributes(attrPart) : {},
      children: [],
    };

    stack[stack.length - 1].children.push(node);
    if (!selfClosing) {
      stack.push(node);
    }
  }

  for (const child of root.children) {
    if (typeof child !== 'string') return child;
  }
  return null;
}

export function isXmlNode(child: XmlNode | string): child is XmlNode {
  return typeof child !== 'string';
}

export function getChildElements(node: XmlNode, localName?: string): XmlNode[] {
  const result: XmlNode[] = [];
  for (const c of node.children) {
    if (isXmlNode(c) && (!localName || c.localName === localName)) {
      result.push(c);
    }
  }
  return result;
}

export function findFirstChild(node: XmlNode, localName: string): XmlNode | null {
  for (const c of node.children) {
    if (isXmlNode(c) && c.localName === localName) return c;
  }
  return null;
}

export function findAllDescendants(node: XmlNode, localName: string): XmlNode[] {
  const out: XmlNode[] = [];
  const stack: XmlNode[] = [node];
  while (stack.length > 0) {
    const cur = stack.pop()!;
    for (let i = cur.children.length - 1; i >= 0; i--) {
      const c = cur.children[i];
      if (isXmlNode(c)) {
        if (c.localName === localName) out.push(c);
        stack.push(c);
      }
    }
  }
  return out;
}

export function getTextContent(node: XmlNode): string {
  let out = '';
  for (const c of node.children) {
    if (typeof c === 'string') {
      out += c;
    } else {
      out += getTextContent(c);
    }
  }
  return out;
}

export function getAttr(node: XmlNode, ...names: string[]): string | undefined {
  for (const name of names) {
    if (name in node.attrs) return node.attrs[name];
  }
  return undefined;
}
