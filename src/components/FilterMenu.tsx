import { useEffect, useRef, useState } from 'react'

interface Props {
  left: number
  top: number
  values: string[]
  kept: string[] | null
  /** The values to keep, or null for no filter. */
  onApply(kept: string[] | null): void
  onClose(): void
}

const labelOf = (value: string) => value || '(Blanks)'

/** A column's filter: tick the values to keep. */
export function FilterMenu({ left, top, values, kept, onApply, onClose }: Props) {
  const menu = useRef<HTMLDivElement>(null)
  const [search, setSearch] = useState('')
  const [ticked, setTicked] = useState(() => new Set(kept ? values.filter((value) => kept.includes(value)) : values))
  const listed = values.filter((value) => labelOf(value).toLowerCase().includes(search.trim().toLowerCase()))
  const count = listed.filter((value) => ticked.has(value)).length

  useEffect(() => {
    const closeOutside = (event: MouseEvent) => { if (!menu.current?.contains(event.target as Node)) onClose() }
    document.addEventListener('mousedown', closeOutside)
    return () => document.removeEventListener('mousedown', closeOutside)
  }, [onClose])

  function set(changed: string[], tick: boolean) {
    const next = new Set(ticked)
    for (const value of changed) {
      if (tick) next.add(value)
      else next.delete(value)
    }
    setTicked(next)
  }

  return (
    <div className="filter-menu" ref={menu} role="dialog" aria-label="Filter" style={{ left, top }} onKeyDown={(event) => { if (event.key === 'Escape') onClose() }}>
      <input type="text" placeholder="Search values" autoFocus value={search} onChange={(event) => setSearch(event.target.value)} />
      <div className="list">
        <label>
          <input type="checkbox" checked={count > 0 && count === listed.length} ref={(box) => { if (box) box.indeterminate = count > 0 && count < listed.length }}
            onChange={() => set(listed, count < listed.length)} />
          (Select all)
        </label>
        {listed.map((value) => (
          <label key={value}>
            <input type="checkbox" checked={ticked.has(value)} onChange={(event) => set([value], event.target.checked)} />
            {labelOf(value)}
          </label>
        ))}
      </div>
      <div className="buttons">
        <button onClick={() => onApply(null)}>Clear filter</button>
        <button disabled={ticked.size === 0} onClick={() => onApply(ticked.size === values.length ? null : [...ticked])}>OK</button>
      </div>
    </div>
  )
}
