import type { Approval, Column } from './approvals'
import { equalOrIn, fetchCondition } from './filterXml'
import { type XmlElement, type XmlNode, comment, element } from './xml'

/** What the grid shows: which rows, in which order. The values a filter keeps are as displayed; '' stands for empty cells. */
export interface GridState {
  search: string
  filters: Record<string, string[]>
  stored: string[] // the switchable columns showing their stored values
  sort: { column: string; descending: boolean } | null
}

export const EMPTY_GRID: GridState = { search: '', filters: {}, stored: [], sort: null }

const collator = new Intl.Collator(undefined, { sensitivity: 'base' })

export const cellText = (approval: Approval, column: string, state: GridState) =>
  approval.cells[column]?.[state.stored.includes(column) ? 'stored' : 'shown'] ?? ''

export function visibleApprovals(approvals: Approval[], columns: Column[], state: GridState, exceptColumn?: string): Approval[] {
  const search = state.search.trim().toLowerCase()
  const filters = Object.entries(state.filters).filter(([name]) => name !== exceptColumn && columns.some((column) => column.name === name))
  const rows = approvals.filter((approval) =>
    filters.every(([name, kept]) => kept.includes(cellText(approval, name, state)))
    && (!search || columns.some((column) => cellText(approval, column.name, state).toLowerCase().includes(search))))
  const { sort } = state
  if (!sort) return rows
  const direction = sort.descending ? -1 : 1
  return rows.sort((a, b) => direction * collator.compare(cellText(a, sort.column, state), cellText(b, sort.column, state)))
}

/** The values a column's filter menu offers: those of the rows every other filter lets through. */
export const filterValues = (approvals: Approval[], columns: Column[], state: GridState, column: string) =>
  [...new Set(visibleApprovals(approvals, columns, state, column).map((approval) => cellText(approval, column, state)))].sort(collator.compare)

/** Switches a column between friendly and stored values; its filter keeps the same rows. */
export function toggleStored(approvals: Approval[], state: GridState, column: string): GridState {
  const stored = state.stored.includes(column) ? state.stored.filter((name) => name !== column) : [...state.stored, column]
  const next = { ...state, stored }
  const kept = state.filters[column]
  if (!kept) return next
  const values = approvals.filter((approval) => kept.includes(cellText(approval, column, state))).map((approval) => cellText(approval, column, next))
  return { ...next, filters: { ...state.filters, [column]: [...new Set(values)] } }
}

/** The grid's filters and search as FetchXML, to be added to the query. Calculated columns only get a comment. */
export function gridFiltersAsFetchXml(approvals: Approval[], columns: Column[], state: GridState): XmlNode[] {
  const nodes: XmlNode[] = []
  const storedWhere = (column: string, matches: (shown: string) => boolean) =>
    approvals.filter((approval) => matches(cellText(approval, column, state))).map((approval) => approval.cells[column].stored).filter(Boolean)

  for (const [name, kept] of Object.entries(state.filters)) {
    const column = columns.find((item) => item.name === name)
    if (!column) continue
    if (column.calculated) {
      nodes.push(comment(`${column.caption} filter: applied in the grid only (calculated by this tool, so not part of the query)`))
      continue
    }
    const parts = [
      equalOrIn(name, storedWhere(name, (shown) => shown !== '' && kept.includes(shown))),
      kept.includes('') ? fetchCondition(name, 'null') : null,
    ].filter((part): part is XmlElement => part !== null)
    nodes.push(parts.length === 0 ? comment(`${column.caption} filter: none of its values could be matched to stored values`)
      : parts.length === 1 ? parts[0] : element('filter', { type: 'or' }, parts))
  }

  const search = state.search.trim()
  if (!search) return nodes
  const gridOnly = columns.filter((column) => column.calculated).map((column) => column.caption).join(', ')
  if (gridOnly) nodes.push(comment(`Search "${search}" also checks ${gridOnly} in the grid only (calculated by this tool, so not part of the query)`))
  const conditions = columns.filter((column) => !column.calculated).map(({ name, switchable }) => {
    // Where the text shown is not what is stored (a choice, a person), match the stored values whose text has the search in it.
    const isText = !switchable && approvals.every((approval) => approval.cells[name].shown === approval.cells[name].stored)
    return isText ? fetchCondition(name, 'like', `%${search.replace(/[[%_]/g, '[$&]')}%`)
      : equalOrIn(name, storedWhere(name, (shown) => shown.toLowerCase().includes(search.toLowerCase())))
  }).filter((part): part is XmlElement => part !== null)
  nodes.push(element('filter', { type: 'or' }, conditions))
  return nodes
}
