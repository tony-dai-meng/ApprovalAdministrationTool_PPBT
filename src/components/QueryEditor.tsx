import { type ReactNode, useEffect, useMemo, useRef } from 'react'
import { QUERY_END } from '../services/approvals'
import { describeProblem, validateFilter } from '../services/filterXml'

interface Props {
  queryStart: string
  tableColumns: Set<string> | null
  filter: string
  onFilter(filter: string): void
  onRun(): void
}

/** The query the grid runs. Only its <filter> can be edited; it is coloured and checked while typing. */
export function QueryEditor({ queryStart, tableColumns, filter, onFilter, onRun }: Props) {
  const colours = useRef<HTMLPreElement>(null)
  // The browser forgets its own undo steps when the grid's filters are written into the query, so keep them here.
  const history = useRef({ undo: [] as string[], redo: [] as string[], text: filter })
  useEffect(() => {
    const { current } = history
    if (filter === current.text) return
    current.undo.push(current.text)
    current.redo = []
    current.text = filter
  }, [filter])

  function step(from: string[], to: string[]) {
    const text = from.pop()
    if (text === undefined) return
    to.push(filter)
    history.current.text = text
    onFilter(text)
  }

  const problems = useMemo(() => validateFilter(filter, tableColumns), [filter, tableColumns])
  const error = problems.find((problem) => problem.isError)
  const status = problems.length > 0
    ? problems.slice(0, 3).map(describeProblem).join('\n') + (problems.length > 3 ? `\n…and ${problems.length - 3} more.` : '')
    : filter.trim() ? '✓ The filter is valid.' : '✓ No filter: every approval is returned.'

  return (
    <section className="query" aria-label="Query">
      <div>Query (FetchXML). Only the &lt;filter&gt; can be edited; the rest is fixed. Press Run (or Ctrl+Enter) to load the approvals it returns.</div>
      <pre className="code fixed start">{highlight(queryStart)}</pre>
      <div className="code editor">
        <pre ref={colours} aria-hidden="true">
          {filter.split('\n').length > 0 && error && <span className="error-line" style={{ top: `calc(${error.line - 1} * var(--code-line) + 3px)` }} />}
          {highlight(filter)}{'\n'}
        </pre>
        <textarea aria-label="Filter" spellCheck={false} wrap="off" value={filter} onChange={(event) => onFilter(event.target.value)}
          onScroll={(event) => { colours.current!.style.transform = `translate(${-event.currentTarget.scrollLeft}px, ${-event.currentTarget.scrollTop}px)` }}
          onKeyDown={(event) => {
            const { undo, redo } = history.current
            const key = event.key.toLowerCase()
            if (!event.ctrlKey || event.altKey) return
            if (key === 'enter') { if (!error) onRun() }
            else if (key === 'z' && !event.shiftKey) step(undo, redo)
            else if (key === 'y' || key === 'z') step(redo, undo)
            else return
            event.preventDefault()
          }} />
      </div>
      <pre className="code fixed">{highlight(QUERY_END)}</pre>
      <div className="run">
        <span role="status" className={error ? 'error' : problems.length > 0 ? 'warning' : 'valid'}>{status}</span>
        <button disabled={error !== undefined} onClick={onRun}>Run</button>
      </div>
    </section>
  )
}

/** XML with its comments, tags, attribute names and values coloured. */
function highlight(xml: string): ReactNode[] {
  const token = /(<!--[\s\S]*?(?:-->|$))|(<\/?)([\w\-.:]+)|(\/?>)|([\w\-.:]+)(\s*=\s*)("[^"]*"?|'[^']*'?)/g
  const parts: ReactNode[] = []
  let end = 0
  for (const match of xml.matchAll(token)) {
    const [, comment, open, name, close, attribute, equals, value] = match
    parts.push(xml.slice(end, match.index))
    const span = (kind: string, text: string) => <span key={`${match.index}${kind}`} className={`xml-${kind}`}>{text}</span>
    if (comment) parts.push(span('comment', comment))
    else if (open) parts.push(span('mark', open), span('name', name))
    else if (close) parts.push(span('mark', close))
    else parts.push(span('attribute', attribute), equals, span('value', value))
    end = match.index + match[0].length
  }
  parts.push(xml.slice(end))
  return parts
}
