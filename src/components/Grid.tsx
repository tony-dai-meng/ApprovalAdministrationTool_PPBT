import { type KeyboardEvent, type PointerEvent, useEffect, useMemo, useRef, useState } from 'react'
import type { Approval, Column } from '../services/approvals'
import { COLUMN_DEFINITIONS } from '../services/columnDefinitions'
import { type GridState, cellText, filterValues, toggleStored } from '../services/grid'
import { FilterMenu } from './FilterMenu'
import { FilterIcon, SwitchIcon } from './icons'

const ROW_HEIGHT = 24
const MIN_WIDTH = 60

interface Props {
  columns: Column[]
  approvals: Approval[]
  /** The approvals the filters let through, in order. */
  visible: Approval[]
  state: GridState
  onState(state: GridState): void
  logicalNames: boolean
  ticked: Set<string>
  onTicked(ticked: Set<string>): void
  current: string | null
  onCurrent(id: string): void
  /** Said in place of rows when the query returned none. */
  emptyText: string
}

export function Grid({ columns, approvals, visible, state, onState, logicalNames, ticked, onTicked, current, onCurrent, emptyText }: Props) {
  const scroller = useRef<HTMLDivElement>(null)
  const [widths, setWidths] = useState<Record<string, number>>({})
  const [menu, setMenu] = useState<{ column: string; left: number; top: number } | null>(null)
  const [scroll, setScroll] = useState({ top: 0, height: 800 })
  const fitted = useMemo(() => Object.fromEntries(columns.map((column) => [column.name, fittedWidth(column, approvals)])), [columns, approvals])

  useEffect(() => {
    const element = scroller.current
    if (!element || typeof ResizeObserver === 'undefined') return
    const observer = new ResizeObserver(() => setScroll({ top: element.scrollTop, height: element.clientHeight }))
    observer.observe(element)
    return () => observer.disconnect()
  }, [])

  // Only the rows in view (and a few around them) are drawn, so thousands of approvals stay quick.
  const first = Math.max(0, Math.min(Math.floor(scroll.top / ROW_HEIGHT) - 10, visible.length - 1))
  const last = Math.min(visible.length, first + Math.ceil(scroll.height / ROW_HEIGHT) + 20)

  const tickable = visible.filter((approval) => approval.open)
  const tickedShown = tickable.filter((approval) => ticked.has(approval.id)).length

  function toggle(approval: Approval) {
    if (!approval.open) return
    const next = new Set(ticked)
    if (!next.delete(approval.id)) next.add(approval.id)
    onTicked(next)
  }

  function toggleAll() {
    const next = new Set(ticked)
    for (const { id } of tickable) {
      if (tickedShown === tickable.length) next.delete(id)
      else next.add(id)
    }
    onTicked(next)
  }

  function onKeyDown(event: KeyboardEvent) {
    if (event.target !== event.currentTarget) return // typing in the header's buttons or tick boxes
    const index = visible.findIndex((approval) => approval.id === current)
    const target = { ArrowDown: index + 1, ArrowUp: Math.max(0, index - 1), Home: 0, End: visible.length - 1 }[event.key]
    if (event.key === ' ' && index >= 0) toggle(visible[index])
    else if (target !== undefined && visible[target]) {
      onCurrent(visible[target].id)
      const element = scroller.current!
      const top = target * ROW_HEIGHT
      if (top < element.scrollTop) element.scrollTop = top
      else if (top + ROW_HEIGHT * 3 > element.scrollTop + element.clientHeight) element.scrollTop = top + ROW_HEIGHT * 3 - element.clientHeight
    } else return
    event.preventDefault()
  }

  function startResize(event: PointerEvent<HTMLElement>, column: string) {
    event.preventDefault()
    const handle = event.currentTarget
    const start = event.clientX - (widths[column] ?? fitted[column])
    handle.setPointerCapture(event.pointerId)
    handle.onpointermove = (move) => setWidths((now) => ({ ...now, [column]: Math.max(MIN_WIDTH, move.clientX - start) }))
    handle.onpointerup = handle.onpointercancel = () => { handle.onpointermove = null }
  }

  const sortBy = (column: string) =>
    onState({ ...state, sort: { column, descending: state.sort?.column === column && !state.sort.descending } })

  function setFilter(column: string, kept: string[] | null) {
    const { [column]: _, ...others } = state.filters
    onState({ ...state, filters: kept ? { ...others, [column]: kept } : others })
    setMenu(null)
  }

  return (
    <div className="grid" ref={scroller} tabIndex={0} onKeyDown={onKeyDown} aria-label="Approvals"
      onScroll={(event) => { setScroll({ top: event.currentTarget.scrollTop, height: event.currentTarget.clientHeight }); setMenu(null) }}>
      <table>
        <colgroup>
          <col style={{ width: 24 }} />
          <col style={{ width: 28 }} />
          {columns.map((column) => <col key={column.name} style={{ width: widths[column.name] ?? fitted[column.name] }} />)}
        </colgroup>
        <thead>
          <tr>
            <th />
            <th title="Tick approvals to act on several at once. Click here to tick or clear every row shown.">
              <input type="checkbox" aria-label="Tick every row shown" checked={tickedShown > 0 && tickedShown === tickable.length} disabled={tickable.length === 0}
                ref={(box) => { if (box) box.indeterminate = tickedShown > 0 && tickedShown < tickable.length }} onChange={toggleAll} />
            </th>
            {columns.map((column) => {
              const sorted = state.sort?.column === column.name ? state.sort : null
              const name = logicalNames ? column.name : column.caption
              return (
                <th key={column.name} title={headerTip(column)} aria-sort={sorted ? (sorted.descending ? 'descending' : 'ascending') : undefined}>
                  <div className="header">
                    <button className="name" onClick={() => sortBy(column.name)}>{name.split(/(?<=_)/).map((part, index) => <span key={index}>{part}<wbr /></span>)}</button>
                    {column.switchable && (
                      <button className={state.stored.includes(column.name) ? 'icon on' : 'icon'} aria-pressed={state.stored.includes(column.name)}
                        aria-label={`Show ${column.caption} as stored`} onClick={() => onState(toggleStored(approvals, state, column.name))}><SwitchIcon /></button>
                    )}
                    <button className={state.filters[column.name] ? 'icon on' : 'icon'} aria-label={`Filter ${column.caption}`} onClick={(event) => {
                      const cell = event.currentTarget.closest('th')!.getBoundingClientRect()
                      setMenu({ column: column.name, left: Math.max(0, Math.min(cell.left, window.innerWidth - 268)), top: Math.max(0, Math.min(cell.bottom, window.innerHeight - 304)) })
                    }}><FilterIcon /></button>
                    <span className="sort">{sorted && (sorted.descending ? '▾' : '▴')}</span>
                  </div>
                  <div className="resizer" onPointerDown={(event) => startResize(event, column.name)} />
                </th>
              )
            })}
          </tr>
        </thead>
        <tbody>
          {first > 0 && <tr style={{ height: first * ROW_HEIGHT }} />}
          {visible.slice(first, last).map((approval) => (
            <tr key={approval.id} className={approval.id === current ? 'current' : undefined} onClick={() => onCurrent(approval.id)}>
              <td className="marker">{approval.id === current && '▸'}</td>
              <td className="tick" onClick={(event) => event.stopPropagation()}>
                <input type="checkbox" aria-label={`Tick ${approval.title}`} checked={ticked.has(approval.id)} disabled={!approval.open} onChange={() => toggle(approval)}
                  title={approval.open ? undefined : 'This approval has finished.'} />
              </td>
              {columns.map((column) => {
                const text = cellText(approval, column.name, state)
                return <td key={column.name} title={text}>{text}</td>
              })}
            </tr>
          ))}
          {last < visible.length && <tr style={{ height: (visible.length - last) * ROW_HEIGHT }} />}
        </tbody>
      </table>
      {emptyText && <p className="none">{emptyText}</p>}
      {menu && (
        <FilterMenu {...menu} key={menu.column} values={filterValues(approvals, columns, state, menu.column)} kept={state.filters[menu.column] ?? null}
          onApply={(kept) => setFilter(menu.column, kept)} onClose={() => setMenu(null)} />
      )}
    </div>
  )
}

/** Wide enough for the header on one line and for most of the data, within reason. */
function fittedWidth(column: Column, approvals: Approval[]): number {
  const longest = approvals.reduce((most, approval) => Math.max(most, approval.cells[column.name].shown.length), 0)
  return Math.max(column.caption.length * 6.5 + (column.switchable ? 66 : 46), Math.min(320, longest * 6.3 + 12), MIN_WIDTH)
}

function headerTip(column: Column): string {
  const parts = [column.caption === column.name ? column.name : `${column.caption} (${column.name})`]
  if (COLUMN_DEFINITIONS[column.name]) parts.push(COLUMN_DEFINITIONS[column.name])
  if (column.switchable) parts.push('Click the ⇄ icon in this header to switch this column between friendly values and the values stored in Dataverse.')
  parts.push('Click the filter icon in this header to show only rows with the values you tick. Filters on different columns apply together.')
  return parts.join('\n\n')
}
