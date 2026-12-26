import {
  APPROVAL, COLUMNS, CURRENTLY_WITH, CURRENT_STEP, CUSTOM_WAIT_FOR_ALL, DETAILS, FINISHED_STATUSES, LOOKUPS, MODEL_TYPE, MODEL_TYPE_NAMES,
  REQUEST, RESPONSE, SWITCHABLE, TITLE, hasCustomResponses, isCustomWaitForAll, isEveryoneMustApprove,
} from './columns'
import { type DataverseApi, type Reference, type Row, attributes, condition, fetchAll, formatted, lookup, numberOf, textOf } from './dataverse'

export interface Column { name: string; caption: string; switchable: boolean; calculated: boolean }

/** A value as shown, and as stored in Dataverse (a person's ID, a choice's number, 1 or 0 for Yes/No). */
export interface Cell { shown: string; stored: string }

export interface Approval {
  id: string
  title: string
  cells: Record<string, Cell>
  details: string
  createdOn: string
  open: boolean
  custom: boolean
  waitingOn: Reference[]
}

export interface LoadResult {
  columns: Column[]
  approvals: Approval[]
  tableColumns: Set<string>
  /** The fixed start of the query, shown above the filter. */
  queryStart: string
}

export const DEFAULT_FILTER = `<filter type="and">
  <!-- Add conditions here, for example only pending approvals:
  <condition attribute="statuscode" operator="eq" value="192350001" /> -->
</filter>`

export const QUERY_END = '  </entity>\n</fetch>'

/** Every approval the filter lets through, newest first, with who each is waiting on. */
export async function loadApprovals(api: DataverseApi, filter: string): Promise<LoadResult> {
  const metadata = (await api.getEntityRelatedMetadata(APPROVAL, 'Attributes', ['LogicalName', 'DisplayName'])) as { value: Row[] }
  const captions = new Map(metadata.value.map((row) => [textOf(row, 'LogicalName'), labelOf(row.DisplayName)]))
  const columns = COLUMNS.filter((name) => name === CURRENTLY_WITH || captions.has(name)).map((name): Column => ({
    name,
    caption: name === CURRENTLY_WITH ? 'Currently With' : captions.get(name) || name,
    switchable: SWITCHABLE.has(name),
    calculated: name === CURRENTLY_WITH,
  }))

  const read = columns.filter((column) => !column.calculated).map((column) => column.name)
  for (const hidden of [DETAILS, 'createdon']) if (captions.has(hidden)) read.push(hidden)
  const order = '<order attribute="createdon" descending="true" />'
  const [waiting, rows] = await Promise.all([
    currentApprovers(api),
    fetchAll(api, APPROVAL, attributes(...read) + order + withoutComments(filter)),
  ])

  return {
    columns,
    approvals: rows.map((row) => toApproval(row, columns, waiting)),
    tableColumns: new Set(captions.keys()),
    queryStart: ['<fetch>', `  <entity name="${APPROVAL}">`, ...read.map((name) => `    ${attributes(name)}`), `    ${order}`].join('\n'),
  }
}

const withoutComments = (xml: string) => xml.replace(/<!--[\s\S]*?-->/g, '').trim()

function labelOf(label: unknown): string {
  const value = label as { UserLocalizedLabel?: { Label?: string }; LocalizedLabels?: { Label: string }[] } | null
  return value?.UserLocalizedLabel?.Label ?? value?.LocalizedLabels?.[0]?.Label ?? ''
}

/**
 * Who each approval waits on: the owners of its active requests. A finished approval keeps unanswered requests active,
 * so only open approvals count. A sequential approval has every step's requests active from the start, so only those on
 * its current step count. "Custom responses – Wait for all" keeps answered requests active, so who responded is left out.
 */
async function currentApprovers(api: DataverseApi): Promise<Map<string, Reference[]>> {
  const requestApproval = `${REQUEST}_approval`
  const requestStep = `${REQUEST}_stepnumber`
  const responseApproval = `${RESPONSE}_approval`
  const responseStep = `${RESPONSE}_stepnumber`
  const open = condition('statecode', 0)
  const [requests, responses] = await Promise.all([
    fetchAll(api, REQUEST, `${attributes(requestApproval, 'ownerid', requestStep)}<filter>${open}</filter>`
      + `<link-entity name="${APPROVAL}" from="${APPROVAL}id" to="${requestApproval}" alias="approval">`
      + `${attributes(CURRENT_STEP, MODEL_TYPE)}<filter>${open}</filter></link-entity>`),
    fetchAll(api, RESPONSE, `${attributes(responseApproval, responseStep, 'ownerid')}`
      + `<link-entity name="${APPROVAL}" from="${APPROVAL}id" to="${responseApproval}">`
      + `<filter>${open}${condition(MODEL_TYPE, CUSTOM_WAIT_FOR_ALL)}</filter></link-entity>`),
  ])

  const key = (approval: string, step: number, person: string) => `${approval}|${step}|${person}`
  const responded = new Set(responses.map((row) =>
    key(lookup(row, responseApproval)?.id ?? '', numberOf(row, responseStep), lookup(row, 'ownerid')?.id ?? '')))
  const result = new Map<string, Reference[]>()
  for (const row of requests) {
    const approval = lookup(row, requestApproval)?.id
    const owner = lookup(row, 'ownerid')
    const step = numberOf(row, requestStep)
    if (!approval || !owner || step !== numberOf(row, `approval.${CURRENT_STEP}`)) continue
    if (isCustomWaitForAll(textOf(row, `approval.${MODEL_TYPE}`)) && responded.has(key(approval, step, owner.id))) continue
    const people = result.get(approval) ?? []
    if (!people.some((person) => person.id === owner.id)) people.push(owner)
    result.set(approval, people)
  }
  for (const people of result.values()) people.sort((a, b) => a.name.localeCompare(b.name))
  return result
}

function toApproval(row: Row, columns: Column[], waiting: Map<string, Reference[]>): Approval {
  const id = textOf(row, `${APPROVAL}id`)
  const modelType = textOf(row, MODEL_TYPE)
  const people = waiting.get(id) ?? []
  const cells = Object.fromEntries(columns.map(({ name }): [string, Cell] => {
    if (name === CURRENTLY_WITH) {
      // Its answered requests stay active until everyone has answered, so this cannot say who is left; the windows do.
      if (people.length > 0 && isEveryoneMustApprove(modelType)) return [name, { shown: 'N/A', stored: 'N/A' }]
      return [name, { shown: people.map((person) => person.name).join('; '), stored: people.map((person) => person.id).join('; ') }]
    }
    if (LOOKUPS.has(name)) {
      const reference = lookup(row, name)
      return [name, { shown: reference?.name ?? '', stored: reference?.id ?? '' }]
    }
    const value = row[name]
    const stored = typeof value === 'boolean' ? (value ? '1' : '0') : textOf(row, name)
    const shown = name === MODEL_TYPE ? MODEL_TYPE_NAMES[stored.toLowerCase()] ?? stored : formatted(row, name)
    return [name, { shown, stored }]
  }))
  return {
    id,
    cells,
    title: textOf(row, TITLE) || id,
    details: textOf(row, DETAILS),
    createdOn: textOf(row, 'createdon'),
    open: !FINISHED_STATUSES.has(textOf(row, 'statuscode')),
    custom: hasCustomResponses(modelType),
    waitingOn: people,
  }
}
