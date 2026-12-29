// Pure-JS zero-dependency XML parser for well-formed MathML (MIT License)

const NAMED_ENTITIES = {
  amp: '&',
  lt: '<',
  gt: '>',
  quot: '"',
  apos: "'",
  nbsp: '\u00A0',
};

export function decodeXmlEntities(str) {
  if (!str || !str.includes('&')) return str;
  return str.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|[a-zA-Z]+);/g, (m, entity) => {
    if (entity[0] === '#') {
      const code =
        entity[1] === 'x' || entity[1] === 'X'
          ? parseInt(entity.slice(2), 16)
          : parseInt(entity.slice(1), 10);
      if (!Number.isNaN(code)) return String.fromCodePoint(code);
      return m;
    }
    return NAMED_ENTITIES[entity] ?? m;
  });
}

export function escapeXml(str) {
  return String(str)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

/**
 * Parse well-formed XML string (e.g. Temml MathML with xml:true) into a light AST:
 * { type: 'element', tag: string, attrs: Record<string, string>, children: Node[] }
 * { type: 'text', value: string }
 */
export function parseXml(xml) {
  let pos = 0;
  const len = xml.length;
  const root = { type: 'element', tag: '#root', attrs: {}, children: [] };
  const stack = [root];

  while (pos < len) {
    const lt = xml.indexOf('<', pos);
    if (lt === -1) {
      const text = decodeXmlEntities(xml.slice(pos));
      if (text) stack[stack.length - 1].children.push({ type: 'text', value: text });
      break;
    }
    if (lt > pos) {
      const text = decodeXmlEntities(xml.slice(pos, lt));
      if (text) stack[stack.length - 1].children.push({ type: 'text', value: text });
    }

    // Comment <!-- ... -->
    if (xml.startsWith('<!--', lt)) {
      const end = xml.indexOf('-->', lt + 4);
      pos = end === -1 ? len : end + 3;
      continue;
    }
    // Processing instruction <? ... ?> or <!DOCTYPE ...>
    if (xml[lt + 1] === '?' || xml[lt + 1] === '!') {
      const end = xml.indexOf('>', lt + 2);
      pos = end === -1 ? len : end + 1;
      continue;
    }
    // Closing tag </tag>
    if (xml[lt + 1] === '/') {
      const gt = xml.indexOf('>', lt + 2);
      if (gt === -1) break;
      const closeTag = xml.slice(lt + 2, gt).trim();
      for (let i = stack.length - 1; i >= 1; i--) {
        if (stack[i].tag === closeTag) {
          stack.length = i;
          break;
        }
      }
      pos = gt + 1;
      continue;
    }

    // Opening tag <tag attr="val" ...> or <tag .../>
    let i = lt + 1;
    while (i < len && !/[\s/>]/.test(xml[i])) i++;
    const tag = xml.slice(lt + 1, i);
    const attrs = {};
    let selfClosing = false;

    while (i < len) {
      while (i < len && /\s/.test(xml[i])) i++;
      if (i >= len) break;
      if (xml[i] === '/') {
        selfClosing = true;
        i++;
        if (xml[i] === '>') i++;
        break;
      }
      if (xml[i] === '>') {
        i++;
        break;
      }
      // Read attribute name
      const nameStart = i;
      while (i < len && !/[\s=/>]/.test(xml[i])) i++;
      const attrName = xml.slice(nameStart, i);
      while (i < len && /\s/.test(xml[i])) i++;
      let attrVal = '';
      if (xml[i] === '=') {
        i++;
        while (i < len && /\s/.test(xml[i])) i++;
        const quote = xml[i];
        if (quote === '"' || quote === "'") {
          i++;
          const valStart = i;
          const endQuote = xml.indexOf(quote, valStart);
          if (endQuote === -1) {
            attrVal = decodeXmlEntities(xml.slice(valStart));
            i = len;
          } else {
            attrVal = decodeXmlEntities(xml.slice(valStart, endQuote));
            i = endQuote + 1;
          }
        } else {
          const valStart = i;
          while (i < len && !/[\s/>]/.test(xml[i])) i++;
          attrVal = decodeXmlEntities(xml.slice(valStart, i));
        }
      }
      if (attrName) attrs[attrName] = attrVal;
    }

    const node = { type: 'element', tag, attrs, children: [] };
    stack[stack.length - 1].children.push(node);
    if (!selfClosing) {
      stack.push(node);
    }
    pos = i;
  }

  return root.children.find((c) => c.type === 'element') || root;
}
