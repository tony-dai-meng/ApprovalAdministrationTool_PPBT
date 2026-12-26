import { type PointerEvent, useCallback, useDeferredValue, useEffect, useMemo, useRef, useState } from 'react'
import { runBatch } from './batch'
import { ActionPanel } from './components/ActionPanel'
import { Grid } from './components/Grid'
import { Preview } from './components/Preview'
import { QueryEditor } from './components/QueryEditor'
import { CancelWindow, MessageWindow, type OpenDialog, ReassignWindow, RemindWindow, RespondWindow, useDialogs } from './components/dialogs'
import { RefreshIcon, SearchIcon } from './components/icons'
import type { Host } from './host'
import {
  type Action, type Batch, type PendingRequest, type Person, getAdmin, getEmails, getEnvironmentId, getOpenApprovals, getPendingRequests, getPeople,
} from './services/actions'
import { DEFAULT_FILTER, type LoadResult, loadApprovals } from './services/approvals'
import { messageOf } from './services/dataverse'
import { validateFilter, withGridFilters, withoutMarker } from './services/filterXml'
import { EMPTY_GRID, type GridState, gridFiltersAsFetchXml, visibleApprovals } from './services/grid'
import { DEFAULT_MESSAGE, DEFAULT_SUBJECT, draftLink, fillTemplate, receivedApprovalsLink } from './services/reminder'

const NO_APPROVALS: LoadResult = { columns: [], approvals: [], tableColumns: new Set(), queryStart: '' }

type Connection = { name: string; environment: string }
type Admin = Person & { isAdministrator: boolean }

export function App({ host }: { host: Host }) {
  const [loaded, setLoaded] = useState<LoadResult | null>(null)
  const [connection, setConnection] = useState<Connection | null>(null)
  const [admin, setAdmin] = useState<Admin | null>(null)
  const [busy, setBusy] = useState('')
  const [error, setError] = useState('')
  const [grid, setGrid] = useState<GridState>(EMPTY_GRID)
  const [ticked, setTicked] = useState<Set<string>>(new Set())
  const [current, setCurrent] = useState<string | null>(null)
  const [logicalNames, setLogicalNames] = useState(false)
  const [queryOpen, setQueryOpen] = useState(false)
  const [filter, setFilter] = useState(DEFAULT_FILTER) // in the editor
  const [split, setSplit] = useState(61)
  const ranFilter = useRef(DEFAULT_FILTER) // used by loads and Refresh: the last one run
  const loadNumber = useRef(0)
  const [dialog, openDialog] = useDialogs()

  const tell = useCallback((title: string, text: string) => openDialog<boolean>((close) => <MessageWindow title={title} text={text} close={close} />), [openDialog])
  const ask = useCallback(async (title: string, text: string, yes: string) =>
    (await openDialog<boolean>((close) => <MessageWindow title={title} text={text} yes={yes} close={close} />)) === true, [openDialog])

  const load = useCallback(async () => {
    const number = ++loadNumber.current
    setBusy('Loading approvals...')
    setError('')
    try {
      const connected = await host.connection()
      if (!connected) throw new Error('Connect to an environment in Power Platform ToolBox first.')
      const [result, who] = await Promise.all([loadApprovals(host.dataverse, ranFilter.current), getAdmin(host.dataverse)])
      if (number !== loadNumber.current) return // another load has started since
      const open = new Set(result.approvals.filter((approval) => approval.open).map((approval) => approval.id))
      setConnection(connected)
      setLoaded(result)
      setAdmin(who)
      setTicked((now) => new Set([...now].filter((id) => open.has(id))))
      setCurrent((now) => (result.approvals.some((approval) => approval.id === now) ? now : result.approvals[0]?.id ?? null))
    } catch (problem) {
      if (number !== loadNumber.current) return
      // Nothing from the last load stays, so it cannot be ticked or acted on.
      setLoaded(null)
      setTicked(new Set())
      setError(messageOf(problem))
    } finally {
      if (number === loadNumber.current) setBusy('')
    }
  }, [host])

  useEffect(() => {
    const applyTheme = () => host.theme().then((theme) => { document.documentElement.dataset.theme = theme })
    void applyTheme()
    void host.getSettings().then((settings) => {
      setLogicalNames(settings['ui.logicalNames'] ?? false)
      const saved = settings['query.filter']
      if (saved !== undefined && !validateFilter(saved, null).some((problem) => problem.isError)) {
        ranFilter.current = saved
        setFilter(saved)
      }
    }).finally(load)
    return host.onChange((what) => {
      if (what === 'settings') return void applyTheme()
      setTicked(new Set())
      void load()
    })
  }, [host, load])

  const { columns, approvals, tableColumns, queryStart } = loaded ?? NO_APPROVALS
  const state = useDeferredValue(grid)
  const visible = useMemo(() => visibleApprovals(approvals, columns, state), [approvals, columns, state])

  // Acts on the ticked approvals, or else the row selected; the preview shows the first of them.
  const tickedInOrder = [...visible, ...approvals.filter((approval) => !visible.includes(approval))].filter((approval) => ticked.has(approval.id))
  const selected = visible.find((approval) => approval.id === current) ?? null
  const chosen = tickedInOrder.length > 0 ? tickedInOrder : selected ? [selected] : []
  const preview = chosen[0] ?? null

  function changeGrid(next: GridState) {
    setGrid(next)
    if (next.filters !== grid.filters || next.search !== grid.search) setFilter((now) => withGridFilters(now, gridFiltersAsFetchXml(approvals, columns, next)))
  }

  function runQuery() {
    // The query now holds the grid's filters, so the grid must not apply them again.
    const query = withoutMarker(filter)
    ranFilter.current = query
    setFilter(query)
    setGrid((now) => ({ ...now, filters: {}, search: '' }))
    void host.setSetting('query.filter', query)
    void load()
  }

  async function resetSettings() {
    if (!(await ask('Reset settings', "Put back the default query, column names and reminder wording?", 'Reset'))) return
    await host.setSetting('ui.logicalNames', false)
    await host.setSetting('query.filter', DEFAULT_FILTER)
    await host.setSetting('reminder.subject', DEFAULT_SUBJECT)
    await host.setSetting('reminder.message', DEFAULT_MESSAGE)
    ranFilter.current = DEFAULT_FILTER
    setFilter(DEFAULT_FILTER)
    setLogicalNames(false)
    setGrid(EMPTY_GRID)
    void load()
  }

  async function onAction(action: Action) {
    const ids = chosen.filter((approval) => approval.open).map((approval) => approval.id)
    const title = action === 'Respond' ? 'Action' : action === 'Cancel' ? 'Cancel approval' : action
    setBusy('Checking the approvals...')
    try {
      const context: ActionContext = {
        host, openDialog, tell, ask, ids,
        title: (id) => approvals.find((approval) => approval.id === id)?.title ?? id,
        admin: admin!,
        environment: `${connection!.name} (${connection!.environment})`,
        progress: setBusy,
      }
      if (action === 'Remind') return await remind(context)
      const batch = await chooseBatch(action, context)
      if (!batch || !host.teams) return
      await runBatch(host.dataverse, host.teams, await getEnvironmentId(host.dataverse), batch, {
        progress: setBusy,
        tell: (...message) => { setBusy(''); return tell(...message) },
        ask: (...question) => { setBusy(''); return ask(...question) },
      })
      await load()
    } catch (problem) {
      setBusy('')
      await tell(title, messageOf(problem))
    } finally {
      setBusy('')
    }
  }

  function startSplit(event: PointerEvent<HTMLElement>) {
    const handle = event.currentTarget
    const area = handle.parentElement!.getBoundingClientRect()
    handle.setPointerCapture(event.pointerId)
    handle.onpointermove = (move) => setSplit(Math.min(85, Math.max(15, ((move.clientX - area.left) / area.width) * 100)))
    handle.onpointerup = handle.onpointercancel = () => { handle.onpointermove = null }
  }

  return (
    <div className="app">
      <div className="toolbar" role="toolbar" aria-label="Tools">
        <button title="Switch the column headers between friendly (display) names and logical names" onClick={() => {
          setLogicalNames(!logicalNames)
          void host.setSetting('ui.logicalNames', !logicalNames)
        }}>{logicalNames ? 'Show friendly names' : 'Show logical names'}</button>
        <button onClick={() => void resetSettings()}>Reset settings</button>
        <button aria-pressed={queryOpen} title="Show or hide the query panel, where you can edit the FetchXML filter used to load approvals" onClick={() => setQueryOpen(!queryOpen)}>Modify query</button>
        <button className="refresh" title="Refresh data" aria-label="Refresh" onClick={() => void load()}><RefreshIcon /></button>
      </div>
      <label className="search" title="Show only approvals that contain this text in any column">
        <SearchIcon />
        <input type="text" aria-label="Search all columns" value={grid.search} onChange={(event) => changeGrid({ ...grid, search: event.target.value })}
          onKeyDown={(event) => { if (event.key === 'Escape') changeGrid({ ...grid, search: '' }) }} />
      </label>
      {queryOpen && <QueryEditor queryStart={queryStart} tableColumns={loaded && tableColumns} filter={filter} onFilter={setFilter} onRun={runQuery} />}
      <div className="split" style={{ gridTemplateColumns: `minmax(0, ${split}fr) 5px minmax(0, ${100 - split}fr)` }}>
        {error ? <div className="grid failed"><p role="alert">{error}</p></div> : (
          <Grid columns={columns} approvals={approvals} visible={visible} state={state} onState={changeGrid} logicalNames={logicalNames}
            ticked={ticked} onTicked={setTicked} current={current} onCurrent={setCurrent} />
        )}
        <div className="splitter" onPointerDown={startSplit} />
        <div className="side">
          <Preview approval={preview} dataverse={host.dataverse} onOpenLink={(url) => void host.openLink(url)} />
          <ActionPanel enabled={!busy && chosen.some((approval) => approval.open)} custom={chosen.some((approval) => approval.custom)}
            isAdministrator={admin?.isAdministrator ?? true} canSignInToTeams={host.teams !== null} onAction={(action) => void onAction(action)} />
        </div>
      </div>
      {busy && !dialog && <div className="busy" role="status"><div>{busy}</div></div>}
      {dialog}
    </div>
  )
}

// ---------------------------------------------------------------- the windows each button opens

interface ActionContext {
  host: Host
  openDialog: OpenDialog
  tell(title: string, text: string): Promise<unknown>
  ask(title: string, text: string, yes: string): Promise<boolean>
  ids: string[]
  title(approvalId: string): string
  admin: Admin
  environment: string
  progress(text: string): void
}

/** "Budget", or 3 approvals. */
function quantity(titlesById: Map<string, string>): string {
  return titlesById.size === 1 ? `"${[...titlesById.values()][0]}"` : `${titlesById.size} approvals`
}

const approvalsOf = (requests: PendingRequest[]) => new Map(requests.map((request) => [request.approvalId, request.title]))

/** The chosen approvals' waiting requests, and which of the chosen were left out; null (having said so) if there are none. */
async function findRequests({ host, ids, title, tell }: ActionContext, name: string, purpose: string) {
  const requests = await getPendingRequests(host.dataverse, ids)
  const skipped = ids.filter((id) => !requests.some((request) => request.approvalId === id)).map((id) => `${title(id)} (not waiting on anyone)`)
  if (requests.length > 0) return { requests, skipped }
  await tell(name, `None of the chosen approvals is waiting on anyone, so there is ${purpose}.`)
  return null
}

/** Opens the action's window and returns what to do, or null if it was closed. */
async function chooseBatch(action: Exclude<Action, 'Remind'>, context: ActionContext): Promise<Batch | null> {
  const { host, openDialog, tell, ids, title, admin, environment } = context
  if (action === 'Cancel') {
    const approvals = await getOpenApprovals(host.dataverse, ids)
    if (approvals.length === 0) {
      await tell('Cancel approval', 'None of the chosen approvals is still open, so there is nothing to cancel.')
      return null
    }
    const skipped = ids.filter((id) => !approvals.some((approval) => approval.approvalId === id)).map((id) => `${title(id)} (already finished)`)
    const result = await openDialog<{ comment: string; ids: string[] }>((close) => (
      <CancelWindow title={`Cancel ${quantity(new Map(approvals.map((approval) => [approval.approvalId, approval.title])))}`} {...{ approvals, skipped, environment, close }} />
    ))
    return result && {
      action, comment: result.comment,
      items: approvals.filter((approval) => result.ids.includes(approval.approvalId)).map((target) => ({ target, label: target.title })),
    }
  }

  if (action === 'Reassign') {
    const found = await findRequests(context, 'Reassign', 'nothing to reassign')
    if (!found) return null
    const people = await getPeople(host.dataverse)
    const result = await openDialog<{ comment: string; newApprover: Person; requests: PendingRequest[] }>((close) => (
      <ReassignWindow title={`Reassign ${quantity(approvalsOf(found.requests))}`} {...{ ...found, people, environment, close }} />
    ))
    return result && {
      action, comment: result.comment, newApprover: result.newApprover,
      items: result.requests.map((target) => ({ target, label: `${target.title} (${target.approver.name})` })),
    }
  }

  const name = action === 'Respond' ? 'Action' : action
  const found = await findRequests(context, name, action === 'Respond' ? 'nothing to respond to' : `nothing to ${action.toLowerCase()}`)
  if (!found) return null
  const done = { Approve: 'Approved', Reject: 'Rejected', Respond: 'Answered' }[action]
  const comment = `${done} by ${admin.name} (administrator) on the approver's behalf, using PA Approval Admin Tool.`
  const heading = `${action === 'Respond' ? 'Respond to' : action} ${quantity(approvalsOf(found.requests))}`
  const result = await openDialog<{ comment: string; chosen: { request: PendingRequest; response: string }[] }>((close) => (
    <RespondWindow title={heading} {...{ ...found, action, comment, environment, close }} />
  ))
  return result && {
    action, comment: result.comment,
    items: result.chosen.map(({ request, response }) => ({
      target: request, response, label: `${request.title} (${request.approver.name}${action === 'Respond' || request.custom ? `: ${response}` : ''})`,
    })),
  }
}

/** Opens an Outlook draft for each approver picked. The admin sends them. */
async function remind(context: ActionContext): Promise<void> {
  const { host, openDialog, tell, ask, admin, environment, progress } = context
  const found = await findRequests(context, 'Remind', 'no one to remind')
  if (!found) return
  const people = found.requests.map((request) => request.approver.id)
  const [link, emails, settings] = await Promise.all([
    getEnvironmentId(host.dataverse).then(receivedApprovalsLink), getEmails(host.dataverse, people), host.getSettings(),
  ])
  const canEmail = (request: PendingRequest) => request.approver.id !== admin.id && Boolean(emails.get(request.approver.id))
  const requests = found.requests.filter(canEmail)
  const skipped = [...found.skipped, ...found.requests.filter((request) => !canEmail(request))
    .map((request) => `${request.title} (${request.approver.id === admin.id ? 'it is waiting on you' : `${request.approver.name} has no email address`})`)]
  if (requests.length === 0) return void (await tell('Remind', `There is no one to remind:\n${skipped.join('\n')}`))

  const fill = (request: PendingRequest, template: string) => fillTemplate(template, { approver: request.approver.name, title: request.title, sender: admin.name, link })
  const subject = settings['reminder.subject'] ?? DEFAULT_SUBJECT
  const message = settings['reminder.message'] ?? DEFAULT_MESSAGE
  const result = await openDialog<{ subject: string; message: string; requests: PendingRequest[] }>((close) => (
    <RemindWindow title={`Remind about ${quantity(approvalsOf(requests))}`} {...{ subject, message, requests, skipped, environment, fill, close }} />
  ))
  if (!result) return
  if ((result.subject !== subject.trim() || result.message !== message.trim())
    && (await ask('Remind', "You changed the reminder's wording. Make it your default for future reminders?", 'Yes'))) {
    await host.setSetting('reminder.subject', result.subject)
    await host.setSetting('reminder.message', result.message)
  }
  for (const request of result.requests) {
    progress(`Opening a draft to ${request.approver.name}...`)
    await host.openLink(draftLink(emails.get(request.approver.id)!, fill(request, result.subject), fill(request, result.message)))
  }
}
