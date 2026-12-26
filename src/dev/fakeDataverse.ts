import type { DataverseApi, Row } from '../services/dataverse'
import { type XmlElement, attribute, elements, parseXml } from '../services/xml'

/**
 * A small in-memory Dataverse for tests and browser previews: it runs the FetchXML this tool writes (filters, inner
 * joins, paging) on rows shaped as the Web API returns them, and records every change made.
 */
export class FakeDataverse implements DataverseApi {
  changes: { table: string; id: string; record: Row }[] = []
  queries: string[] = []
  pageSize = 5000
  /** Set to make a change fail. */
  failOn: ((table: string, id: string, record: Row) => boolean) | null = null

  constructor(readonly tables: Record<string, Row[]>, readonly userId: string, readonly captions: Record<string, string>) {}

  fetchXmlQuery: DataverseApi['fetchXmlQuery'] = async (xml) => {
    this.queries.push(xml)
    const fetch = parseXml(xml)
    const entity = elements(fetch)[0]
    const rows = this.select(entity)
    for (const order of elements(entity).filter((node) => node.name === 'order').reverse()) {
      const column = value(order, 'attribute')!
      const direction = value(order, 'descending') === 'true' ? -1 : 1
      rows.sort((a, b) => direction * String(read(a, column) ?? '').localeCompare(String(read(b, column) ?? '')))
    }
    const size = Math.min(this.pageSize, Number(value(fetch, 'count')))
    const start = (Number(value(fetch, 'page')) - 1) * size
    const more = rows.length > start + size
    const cookie = encodeURIComponent(encodeURIComponent('<cookie page="1"><id last="{A&B}" /></cookie>'))
    return {
      value: rows.slice(start, start + size),
      '@Microsoft.Dynamics.CRM.morerecords': more,
      ...(more ? { '@Microsoft.Dynamics.CRM.fetchxmlpagingcookie': `<cookie pagenumber="2" pagingcookie="${cookie}" istracking="False" />` } : {}),
    }
  }

  update: DataverseApi['update'] = async (table, id, record) => {
    if (this.failOn?.(table, id, record)) throw new Error('Dataverse refused the change.')
    this.changes.push({ table, id, record })
    const row = this.tables[table].find((item) => item[`${table}id`] === id)!
    for (const [key, change] of Object.entries(record)) {
      const bound = /^(\w+)@odata\.bind$/.exec(key)
      if (bound) setOwner(row, bound[1], /\(([^)]+)\)/.exec(String(change))![1], this.tables.systemuser)
      else row[key] = change
    }
  }

  create: DataverseApi['create'] = async (table, record) => {
    this.changes.push({ table, id: 'new', record })
    return { id: 'new' }
  }

  execute: DataverseApi['execute'] = async ({ operationName }) =>
    operationName === 'WhoAmI' ? { UserId: this.userId } : { Detail: { EnvironmentId: 'Default-00000000-0000-0000-0000-000000000000', TenantId: 'tenant' } }

  /** The request table's allow-reassignment column, where an environment has one. */
  requestColumn = ''

  getEntityRelatedMetadata = (async (table: string) => ({
    value: table === 'msdyn_flow_approvalrequest' ? (this.requestColumn ? [{ LogicalName: this.requestColumn, IsValidForUpdate: true }] : []) : Object.entries(this.captions).map(([LogicalName, Label]) => ({ LogicalName, DisplayName: { UserLocalizedLabel: { Label }, LocalizedLabels: [] } })),
  })) as unknown as DataverseApi['getEntityRelatedMetadata']

  private select(entity: XmlElement): Row[] {
    const name = value(entity, 'name')!
    let rows = (this.tables[name] ?? []).map((row) => ({ ...row }))
    for (const node of elements(entity)) {
      if (node.name === 'filter') rows = rows.filter((row) => matches(row, node))
      if (node.name !== 'link-entity') continue
      const linked = this.select(node)
      const alias = value(node, 'alias')
      rows = rows.flatMap((row) => linked.filter((other) => read(other, value(node, 'from')!) === read(row, value(node, 'to')!))
        .map((other) => (alias ? { ...row, ...Object.fromEntries(Object.entries(other).map(([key, item]) => [`${alias}.${key}`, item])) } : row)))
    }
    return rows
  }
}

const value = (node: XmlElement, name: string) => attribute(node, name)?.value
const read = (row: Row, column: string) => row[column] ?? row[`_${column}_value`]

function matches(row: Row, filter: XmlElement): boolean {
  const results = elements(filter).map((node) => {
    if (node.name === 'filter') return matches(row, node)
    const stored = read(row, value(node, 'attribute')!)
    const text = stored === undefined || stored === null ? null : typeof stored === 'boolean' ? String(Number(stored)) : String(stored)
    const wanted = value(node, 'value')
    switch (value(node, 'operator')) {
      case 'eq': return text === wanted
      case 'ne': return text !== wanted
      case 'in': return elements(node).some((item) => item.children.map((child) => (child.kind === 'text' ? child.text : '')).join('') === text)
      case 'null': return text === null
      case 'not-null': return text !== null
      case 'like': return (text ?? '').toLowerCase().includes(wanted!.replace(/^%|%$/g, '').toLowerCase())
      default: throw new Error(`The fake Dataverse does not know the operator ${value(node, 'operator')}.`)
    }
  })
  return value(filter, 'type') === 'or' ? results.some(Boolean) : results.every(Boolean)
}

/** Points a lookup at a user, as the Web API returns it. */
export function setOwner(row: Row, column: string, userId: string, users: Row[]) {
  row[`_${column}_value`] = userId
  row[`_${column}_value@OData.Community.Display.V1.FormattedValue`] = users.find((user) => user.systemuserid === userId)?.fullname ?? userId
  row[`_${column}_value@Microsoft.Dynamics.CRM.lookuplogicalname`] = 'systemuser'
}
