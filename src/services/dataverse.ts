import { escapeXml } from './xml'

/** The part of PPTB's dataverseAPI this tool uses. */
export type DataverseApi = Pick<DataverseAPI.API, 'fetchXmlQuery' | 'update' | 'create' | 'execute' | 'getEntityRelatedMetadata'>

export type Row = Record<string, unknown>
export interface Reference { id: string; name: string; type: string }

const PAGE_SIZE = 5000
const IDS_PER_QUERY = 100 // the query travels in the URL, which has a length limit

/** A FetchXML condition; an array means "in", null means "null" (or another operator that takes no value). */
export function condition(attribute: string, value: string | number | string[] | null, operator?: string): string {
  if (value === null) return `<condition attribute="${attribute}" operator="${operator ?? 'null'}" />`
  if (Array.isArray(value)) {
    return `<condition attribute="${attribute}" operator="in">${value.map((v) => `<value>${escapeXml(v)}</value>`).join('')}</condition>`
  }
  return `<condition attribute="${attribute}" operator="${operator ?? 'eq'}" value="${escapeXml(String(value))}" />`
}

export const attributes = (...names: string[]) => names.map((name) => `<attribute name="${name}" />`).join('')

/** Runs a query on a table (`body` is what goes inside <entity>) and returns the rows of every page. */
export async function fetchAll(api: DataverseApi, table: string, body: string): Promise<Row[]> {
  const rows: Row[] = []
  let cookie = ''
  for (let page = 1; ; page++) {
    const paging = cookie ? ` paging-cookie="${escapeXml(cookie)}"` : ''
    const result = (await api.fetchXmlQuery(
      `<fetch page="${page}" count="${PAGE_SIZE}"${paging}><entity name="${table}">${body}</entity></fetch>`,
    )) as unknown as { value: Row[] } & Row
    rows.push(...result.value)
    if (!result['@Microsoft.Dynamics.CRM.morerecords'] || result.value.length === 0) return rows
    cookie = pagingCookie(result['@Microsoft.Dynamics.CRM.fetchxmlpagingcookie'])
  }
}

/** The Web API wraps the cookie in an element and URL-encodes it twice. */
function pagingCookie(value: unknown): string {
  const encoded = /pagingcookie="([^"]*)"/.exec(String(value ?? ''))?.[1]
  return encoded ? decodeURIComponent(decodeURIComponent(encoded)) : ''
}

/** As {@link fetchAll}, for rows matching any of many IDs, a batch of IDs at a time. */
export async function fetchByIds(api: DataverseApi, table: string, ids: string[], body: (ids: string[]) => string): Promise<Row[]> {
  const unique = [...new Set(ids)]
  const rows: Row[] = []
  for (let i = 0; i < unique.length; i += IDS_PER_QUERY) rows.push(...(await fetchAll(api, table, body(unique.slice(i, i + IDS_PER_QUERY)))))
  return rows
}

export async function fetchOne(api: DataverseApi, table: string, id: string, columns: string[]): Promise<Row> {
  const [row] = await fetchAll(api, table, `${attributes(...columns)}<filter>${condition(`${table}id`, id)}</filter>`)
  if (!row) throw new Error('It no longer exists.')
  return row
}

const FORMATTED = '@OData.Community.Display.V1.FormattedValue'

export const textOf = (row: Row, column: string) => (row[column] == null ? '' : String(row[column]))
export const numberOf = (row: Row, column: string) => Number(row[column] ?? 0)
export const formatted = (row: Row, column: string) => (row[column + FORMATTED] as string | undefined) ?? textOf(row, column)

export function lookup(row: Row, column: string): Reference | null {
  const key = `_${column}_value`
  const id = row[key] as string | undefined
  if (!id) return null
  return {
    id,
    name: (row[key + FORMATTED] as string | undefined) ?? id,
    type: (row[`${key}@Microsoft.Dynamics.CRM.lookuplogicalname`] as string | undefined) ?? 'systemuser',
  }
}

/** What went wrong, in words, from whatever was thrown. */
export function messageOf(error: unknown): string {
  const message = error instanceof Error ? error.message : typeof error === 'string' ? error : JSON.stringify(error)
  return message.replace(/^Error invoking remote method '[^']*': (?:Error: )?/, '')
}
