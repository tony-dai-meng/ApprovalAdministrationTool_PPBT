/** A small XML reader for the query's <filter>: it knows the line and column of everything, for error messages, and needs no browser. */

export interface Position { line: number; column: number }
export interface XmlAttribute extends Position { name: string; value: string }
export interface XmlElement extends Position { kind: 'element'; name: string; attributes: XmlAttribute[]; children: XmlNode[] }
export interface XmlText extends Position { kind: 'text' | 'comment'; text: string }
export type XmlNode = XmlElement | XmlText

export class XmlError extends Error {
  constructor(message: string, readonly line: number, readonly column: number) {
    super(message)
  }
}

const at: Position = { line: 0, column: 0 }

export const element = (name: string, attributes: Record<string, string> = {}, children: XmlNode[] = []): XmlElement => ({
  kind: 'element', name, children, ...at, attributes: Object.entries(attributes).map(([key, value]) => ({ name: key, value, ...at })),
})
export const comment = (text: string): XmlText => ({ kind: 'comment', text: ` ${text.replace(/--/g, '- -')} `, ...at })
export const text = (value: string): XmlText => ({ kind: 'text', text: value, ...at })
export const attribute = (node: XmlElement, name: string) => node.attributes.find((a) => a.name === name)
export const elements = (node: XmlElement) => node.children.filter((child): child is XmlElement => child.kind === 'element')

export const escapeXml = (value: string) =>
  value.replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' })[c]!)

const ENTITIES: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }

/** Reads a document with a single root element; throws {@link XmlError} where it is not valid XML. */
export function parseXml(source: string): XmlElement {
  let index = 0
  const position = (offset: number): Position => {
    const before = source.slice(0, offset)
    return { line: before.split('\n').length, column: offset - (before.lastIndexOf('\n') + 1) + 1 }
  }
  const fail = (message: string, offset = index): never => {
    const { line, column } = position(offset)
    throw new XmlError(message, line, column)
  }
  const unescape = (value: string, offset: number) =>
    value.replace(/&(?:#(\d+)|#x([\da-f]+)|(\w+));|&/gi, (match, decimal, hex, name, shift: number) => {
      if (decimal || hex) {
        const code = parseInt(decimal ?? hex, decimal ? 10 : 16)
        return code <= 0x10ffff ? String.fromCodePoint(code) : fail('That character code does not exist.', offset + shift)
      }
      return ENTITIES[name] ?? fail(match === '&' ? 'Write & as &amp;.' : `${match} is not a known entity.`, offset + shift)
    })
  const name = () => {
    const match = /^[A-Za-z_][\w\-.:]*/.exec(source.slice(index, index + 200))
    if (!match) return fail('A name is expected here.')
    index += match[0].length
    return match[0]
  }
  const space = () => {
    const start = index
    while (/\s/.test(source[index] ?? '')) index++
    return index > start
  }

  function readElement(): XmlElement {
    const start = index++
    const node: XmlElement = { kind: 'element', name: name(), attributes: [], children: [], ...position(start) }
    for (;;) {
      const spaced = space()
      if (source.startsWith('/>', index)) {
        index += 2
        return node
      }
      if (source[index] === '>') break
      if (index >= source.length) fail(`<${node.name}> is not finished.`, start)
      if (!spaced) fail('A space is expected here.')
      const from = index
      const key = name()
      if (attribute(node, key)) fail(`'${key}' is written twice.`, from)
      space()
      if (source[index] !== '=') fail(`'${key}' needs a value: ${key}="...".`)
      index++
      space()
      const quote = source[index]
      if (quote !== '"' && quote !== "'") fail('The value must be in quotes.')
      const end = source.indexOf(quote, ++index)
      if (end < 0) fail('The closing quote is missing.', index - 1)
      const raw = source.slice(index, end)
      if (raw.includes('<')) fail('Write < as &lt; in a value.', index + raw.indexOf('<'))
      node.attributes.push({ name: key, value: unescape(raw, index), ...position(from) })
      index = end + 1
    }
    index++
    for (;;) {
      if (index >= source.length) fail(`<${node.name}> has no closing </${node.name}>.`, start)
      if (source.startsWith('</', index)) {
        const from = index
        index += 2
        const closing = name()
        if (closing !== node.name) fail(`</${closing}> does not match <${node.name}>.`, from)
        space()
        if (source[index] !== '>') fail('A > is expected here.')
        index++
        return node
      }
      node.children.push(readNode())
    }
  }

  function readComment(): XmlText {
    const start = index
    const end = source.indexOf('-->', index + 4)
    if (end < 0) fail('The comment has no closing -->.')
    index = end + 3
    return { kind: 'comment', text: source.slice(start + 4, end), ...position(start) }
  }

  function readNode(): XmlNode {
    if (source.startsWith('<!--', index)) return readComment()
    if (source.startsWith('<!', index) || source.startsWith('<?', index)) return fail('Only elements and comments can be used here.')
    if (source[index] === '<') return readElement()
    const start = index
    const end = source.indexOf('<', index)
    index = end < 0 ? source.length : end
    return { kind: 'text', text: unescape(source.slice(start, index), start), ...position(start) }
  }

  let root: XmlElement | undefined
  while (index < source.length) {
    const start = index
    const node = readNode()
    if (node.kind === 'element') {
      if (root) fail('There can only be one outermost element.', start)
      root = node
    } else if (node.kind === 'text' && node.text.trim()) fail('Text is not allowed outside the outermost element.', start)
  }
  return root ?? fail('There is no element.')
}

/** Writes an element as indented XML. */
export function formatXml(node: XmlNode, indent = ''): string {
  if (node.kind !== 'element') return indent + (node.kind === 'comment' ? `<!--${node.text}-->` : escapeXml(node.text.trim()))
  const open = `${indent}<${node.name}${node.attributes.map((a) => ` ${a.name}="${escapeXml(a.value)}"`).join('')}`
  const children = node.children.filter((child) => child.kind !== 'text' || child.text.trim())
  if (children.length === 0) return `${open} />`
  if (children.length === 1 && children[0].kind === 'text') return `${open}>${escapeXml(children[0].text)}</${node.name}>`
  return `${open}>\n${children.map((child) => formatXml(child, `${indent}  `)).join('\n')}\n${indent}</${node.name}>`
}
