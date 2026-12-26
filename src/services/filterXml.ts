import { type Position, type XmlElement, type XmlNode, XmlError, attribute, comment, element, elements, formatXml, parseXml, text } from './xml'

/** Checks and edits the <filter> of the approvals query. Errors stop it from running; warnings do not. */

export interface Problem extends Position { message: string; isError: boolean }

const words = (list: string) => new Set(list.split(/\s+/))
const ALLOWED: Record<string, string[]> = { filter: ['type'], condition: ['attribute', 'operator', 'value'], value: [] }

const NO_VALUE = words(`null not-null yesterday today tomorrow last-seven-days next-seven-days last-week this-week next-week last-month this-month
  next-month last-year this-year next-year eq-userid ne-userid eq-userteams eq-useroruserteams eq-useroruserhierarchy eq-useroruserhierarchyandteams
  eq-businessid ne-businessid eq-userlanguage this-fiscal-year this-fiscal-period next-fiscal-year next-fiscal-period last-fiscal-year last-fiscal-period`)
const VALUE_LIST = words(`in not-in between not-between contain-values not-contain-values in-fiscal-period-and-year in-or-before-fiscal-period-and-year
  in-or-after-fiscal-period-and-year`)
const ONE_VALUE = words(`eq ne neq gt ge lt le like not-like begins-with not-begin-with ends-with not-end-with on on-or-before on-or-after last-x-hours
  next-x-hours last-x-days next-x-days last-x-weeks next-x-weeks last-x-months next-x-months last-x-years next-x-years olderthan-x-minutes
  olderthan-x-hours olderthan-x-days olderthan-x-weeks olderthan-x-months olderthan-x-years last-x-fiscal-years last-x-fiscal-periods
  next-x-fiscal-years next-x-fiscal-periods in-fiscal-year in-fiscal-period under eq-or-under not-under above eq-or-above`)

export const describeProblem = (problem: Problem) =>
  `${problem.isError ? 'Error' : 'Warning'}: Line ${problem.line}, column ${problem.column}: ${problem.message}`

export function validateFilter(xml: string, tableColumns: Set<string> | null): Problem[] {
  if (!xml.trim()) return []
  let root: XmlElement
  try {
    root = parseXml(xml)
  } catch (error) {
    if (!(error instanceof XmlError)) throw error
    return [{ line: error.line, column: error.column, message: `The XML is not valid: ${error.message}`, isError: true }]
  }

  const problems: Problem[] = []
  const add = ({ line, column }: Position, message: string, isError = true) => { problems.push({ line, column, message, isError }) }
  if (root.name !== 'filter') add(root, `The editable part must be a single <filter> element; <${root.name}> cannot be used here.`)
  else check(root, null)
  return problems.sort((a, b) => a.line - b.line || a.column - b.column)

  function check(node: XmlElement, parent: XmlElement | null): void {
    const { name } = node
    if (!Object.hasOwn(ALLOWED, name)) return add(node, `<${name}> is not allowed. Only <filter>, <condition> and <value> can be used; the rest of the query is fixed.`)
    if (parent && parent.name !== (name === 'value' ? 'condition' : 'filter')) return add(node, `<${name}> cannot go inside <${parent.name}>.`)
    for (const item of node.attributes) {
      if (!ALLOWED[name].includes(item.name)) add(item, `The attribute '${item.name}' is not allowed on <${name}> (allowed: ${ALLOWED[name].join(', ') || 'no attributes'}).`)
    }
    for (const child of node.children) {
      if (child.kind === 'text' && child.text.trim() && name !== 'value') add(child, `Text is not allowed inside <${name}>: "${child.text.trim().slice(0, 30)}".`)
    }
    if (name === 'filter') {
      const type = attribute(node, 'type')
      if (type && type.value !== 'and' && type.value !== 'or') add(type, 'A filter\'s type must be "and" or "or".')
    } else if (name === 'condition') checkCondition(node)
    else if (!node.children.some((child) => child.kind === 'text' && child.text.trim())) add(node, '<value> is empty.')
    for (const child of elements(node)) check(child, node)
  }

  function checkCondition(node: XmlElement): void {
    const column = attribute(node, 'attribute')
    if (!column?.value.trim()) add(node, 'A <condition> needs an attribute="..." naming a column of the approval table.')
    else if (tableColumns && !tableColumns.has(column.value)) {
      const lower = column.value.toLowerCase()
      add(column, tableColumns.has(lower) ? `Column names are lower case: use "${lower}".` : `The approval table has no column named "${column.value}".`)
    }

    const operator = attribute(node, 'operator')
    if (!operator?.value.trim()) return add(node, 'A <condition> needs an operator="...", for example eq, ne, like, in or null.')
    const op = operator.value
    const values = elements(node).filter((child) => child.name === 'value').length
    const hasValue = attribute(node, 'value') !== undefined
    if (hasValue && values > 0) add(node, 'Use either value="..." or <value> elements, not both.')
    else if (NO_VALUE.has(op)) {
      if (hasValue || values > 0) add(operator, `The operator "${op}" takes no value; the value is ignored.`, false)
    } else if (VALUE_LIST.has(op)) {
      if (!hasValue && values === 0) add(operator, `The operator "${op}" needs values: add <value>...</value> elements inside the condition.`)
      else if (op.endsWith('between') && values !== 2) add(operator, `The operator "${op}" needs exactly two <value> elements.`)
    } else if (ONE_VALUE.has(op)) {
      if (!hasValue && values === 0) add(operator, `The operator "${op}" needs a value="...".`)
    } else add(operator, `"${op}" is not a FetchXML operator this tool knows; Dataverse will reject it if it is not valid.`, false)
  }
}

// ---------------------------------------------------------------- the grid's own filters, added to the query

const MARKER = 'Grid filters and search'
const isMarker = (node: XmlNode) => node.kind === 'comment' && node.text.trim().startsWith(MARKER)

function parseFilter(xml: string): XmlElement | null {
  try {
    const root = parseXml(xml.trim() || '<filter type="and" />')
    return root.name === 'filter' ? root : null
  } catch {
    return null // being edited; its errors are already shown
  }
}

/** Puts the grid's filters below a marker comment, replacing those put there before. Invalid XML is left alone. */
export function withGridFilters(xml: string, gridFilters: XmlNode[]): string {
  let root = parseFilter(xml)
  if (!root) return xml
  const marker = root.children.findIndex(isMarker)
  if (marker < 0 && gridFilters.length === 0) return xml
  if (marker >= 0) root.children.splice(marker)
  if (gridFilters.length > 0) {
    if (attribute(root, 'type')?.value === 'or') root = element('filter', { type: 'and' }, elements(root).length > 0 ? [root] : root.children)
    root.children.push(comment(`${MARKER} (updated automatically; edits below this line are replaced)`), ...gridFilters)
  }
  return formatXml(root)
}

/** Makes the grid's filters ordinary conditions, as when the query is run. */
export function withoutMarker(xml: string): string {
  const root = parseFilter(xml)
  const marker = root?.children.findIndex(isMarker) ?? -1
  if (!root || marker < 0) return xml
  root.children.splice(marker, 1)
  return formatXml(root)
}

export const fetchCondition = (name: string, operator: string, value?: string) =>
  element('condition', { attribute: name, operator, ...(value === undefined ? {} : { value }) })

/** "eq" for one value, "in" for several, null for none. */
export function equalOrIn(name: string, values: string[]): XmlElement | null {
  const distinct = [...new Set(values)]
  if (distinct.length < 2) return distinct.length === 0 ? null : fetchCondition(name, 'eq', distinct[0])
  return element('condition', { attribute: name, operator: 'in' }, distinct.map((value) => element('value', {}, [text(value)])))
}
