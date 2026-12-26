import { type PointerEvent, useCallback, useDeferredValue, useEffect, useMemo, useRef, useState } from 'react'
import { refusal, resume, runBatch, unfinishedText, words } from './batch'
import { ActionPanel } from './components/ActionPanel'
import { Grid } from './components/Grid'
import { Preview } from './components/Preview'
import { QueryEditor } from './components/QueryEditor'
import { CancelWindow, MessageWindow, type OpenDialog, ReassignWindow, RemindWindow, RespondWindow, UnfinishedWindow, useDialogs } from './components/dialogs'
import { RefreshIcon, SearchIcon } from './components/icons'
import type { Connection, Host } from './host'
import {
  type ActingContext, type Action, type Batch, type PendingRequest, type Person, findUser, getAdmin, getEmails, getEnvironment, getOpenApprovals,
  getPendingRequests, getPeople, giveBackLeftover,
} from './services/actions'
import { DEFAULT_FILTER, type LoadResult, loadApprovals } from './services/approvals'
import { APPROVAL } from './services/columns'
import { messageOf } from './services/dataverse'
import { validateFilter, withGridFilters, withoutMarker } from './services/filterXml'
import { EMPTY_GRID, type GridState, gridFiltersAsFetchXml, visibleApprovals } from './services/grid'
import { Journal, unfinished } from './services/journal'
import { teamsApprovals } from './services/microsoft'
import { DEFAULT_MESSAGE, DEFAULT_SUBJECT, draftLink, fillTemplate, receivedApprovalsLink } from './services/reminder'
import { APPROVALS, GRAPH } from './services/signIn'
import { useSignIn } from './useSignIn'

const NO_APPROVALS: LoadResult = { columns: [], approvals: [], tableColumns: new Set(), queryStart: '' }

type Admin = Person & { isAdministrator: boolean }

export function App({ host }: { host: Host }) {
  const [loaded, setLoaded] = useState<LoadResult | null>(null)
  const [connection, setConnection] = useState<Connection | null>(null)
  const [admin, setAdmin] = useState<Admin | null>(null)
  const [accessProblem, setAccessProblem] = useState('')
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
  const offered = useRef('') // the environment whose unfinished actions have been offered
  const [dialog, openDialog, dismissDialog] = useDialogs()

  const tell = useCallback((title: string, text: string) => openDialog<boolean>((close) => <MessageWindow title={title} text={text} close={close} />), [openDialog])
  const ask = useCallback(async (title: string, text: string, yes: string) =>
    (await openDialog<boolean>((close) => <MessageWindow title={title} text={text} yes={yes} close={close} />)) === true, [openDialog])

  const { signIn, signOut, hidePhotos, photos } = useSignIn(host, openDialog, tell)

  const load = useCallback(async () => {
    const number = ++loadNumber.current
    setBusy('Loading approvals...')
    setError('')
    try {
      const connected = await host.connection()
      if (!connected) throw new Error('Connect to an environment in Power Platform ToolBox first.')
      const [result, who] = await Promise.all([loadApprovals(host.dataverse, ranFilter.current), getAdmin(host.dataverse).catch(messageOf)])
      if (number !== loadNumber.current) return // another load has started since
      const open = new Set(result.approvals.filter((approval) => approval.open).map((approval) => approval.id))
      setConnection(connected)
      setLoaded(result)
      setAdmin(typeof who === 'string' ? null : who)
      setAccessProblem(typeof who === 'string' ? who : '')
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
      // Another environment: nothing from the last one stays to be acted on.
      dismissDialog()
      hidePhotos()
      setLoaded(null)
      setTicked(new Set())
      offered.current = ''
      void load()
    })
  }, [host, load, dismissDialog, hidePhotos])

  const { columns, approvals, tableColumns, queryStart } = loaded ?? NO_APPROVALS
  const state = useDeferredValue(grid)
  const visible = useMemo(() => visibleApprovals(approvals, columns, state), [approvals, columns, state])

  // Acts on the ticked approvals, or else the row selected; the preview shows the first of them.
  const tickedInOrder = [...visible, ...approvals.filter((approval) => !visible.includes(approval))].filter((approval) => ticked.has(approval.id))
  const selected = visible.find((approval) => approval.id === current) ?? null
  const chosen = tickedInOrder.length > 0 ? tickedInOrder : selected ? [selected] : []
  const preview = chosen[0] ?? null

  const run = useCallback(async (batch: Batch, connected: Connection, refused: string[] = []) => {
    const { title, done } = words(batch)
    if (batch.items.length === 0) {
      if (batch.savedId) await new Journal(host, connected.url).removeBatch(batch.savedId)
      return void (refused.length > 0 && await tell(title, refusal(done, refused, 0)))
    }
    const { id: environmentId, tenantId } = await getEnvironment(host.dataverse)
    const account = await signIn(title, tenantId, batch.action === 'Remind' ? GRAPH : APPROVALS)
    if (!account?.user) return
    const context: ActingContext = {
      api: host.dataverse, account, environmentId,
      teams: teamsApprovals(account, await findUser(host.dataverse, account.user)),
      journal: new Journal(host, connected.url),
      async checkConnection() {
        if ((await host.connection())?.url !== connected.url) throw new Error('The tool has been switched to another environment, so this was stopped.')
      },
    }
    await runBatch(context, batch, { progress: setBusy, tell, ask }, refused)
    setBusy('')
    await load()
  }, [host, signIn, tell, ask, load])

  /** Rows an action that never finished left with the admin, then a batch cut short. Offered once for each connection. */
  const offerUnfinished = useCallback(async (connected: Connection) => {
    const journal = new Journal(host, connected.url)
    const rows = await journal.rows()
    if (rows.length > 0) {
      const title = 'Give back borrowed rows'
      const list = rows.slice(0, 10).map((row) =>
        `• ${row.title} (${row.table === APPROVAL ? 'the approval' : 'an approval request'}), from ${row.owner.name}, ${new Date(row.borrowedOn).toLocaleString()}`)
      if (rows.length > 10) list.push(`• and ${rows.length - 10} more`)
      const text = `An earlier action did not finish (the tool may have closed in the middle), so ${rows.length === 1 ? 'this row was' : 'these rows were'} left assigned to you:\n\n`
        + `${list.join('\n')}\n\nGive them back to their owners now? Rows someone else has taken since are left as they are.`
      if (await ask(title, text, 'Give back')) {
        setBusy('Giving rows back...')
        const results: string[] = []
        for (const row of rows) {
          try {
            results.push(`${row.title}: ${await giveBackLeftover(host.dataverse, row)}`)
            await journal.returned(row.id)
          } catch (problem) {
            results.push(`${row.title}: not given back (${messageOf(problem)})`)
          }
        }
        setBusy('')
        await tell(title, results.join('\n'))
        await load()
      }
    }

    const [batch] = await journal.batches()
    if (!batch) return
    const { title } = words(batch)
    const answer = await openDialog<'retry' | 'forget'>((close) =>
      <UnfinishedWindow title={title} text={unfinishedText(batch)} canRetry={unfinished(batch).length > 0} close={close} />)
    if (!answer) return
    if (answer === 'forget') return await journal.removeBatch(batch.id)
    const { batch: rest, refused } = await resume(host.dataverse, batch)
    await run(rest, connected, refused)
  }, [host, ask, tell, openDialog, load, run])

  useEffect(() => {
    if (!loaded || !connection || !admin?.isAdministrator || offered.current === connection.url) return
    offered.current = connection.url
    offerUnfinished(connection).catch((problem) => tell('Unfinished actions', messageOf(problem))).finally(() => setBusy(''))
  }, [loaded, connection, admin, offerUnfinished, tell])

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
    if (!(await ask('Reset settings', 'Put back the default query, column names, reminder wording and Microsoft sign-in?', 'Reset'))) return
    await host.setSetting('ui.logicalNames', false)
    await host.setSetting('query.filter', DEFAULT_FILTER)
    await host.setSetting('reminder.subject', DEFAULT_SUBJECT)
    await host.setSetting('reminder.message', DEFAULT_MESSAGE)
    await host.setSetting('signIn.clientId', '')
    signOut()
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
      const batch = action === 'Remind' ? await remind(context) : await chooseBatch(action, context)
      if (batch) await run(batch, connection!)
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
            ticked={ticked} onTicked={setTicked} current={current} onCurrent={setCurrent}
            emptyText={loaded && approvals.length === 0 ? 'No approvals match the query.' : ''} />
        )}
        <div className="splitter" onPointerDown={startSplit} />
        <div className="side">
          <Preview approval={preview} dataverse={host.dataverse} photos={photos} onOpenLink={(url) => void host.openLink(url)} />
          <ActionPanel enabled={!busy && admin !== null && chosen.some((approval) => approval.open)} custom={chosen.some((approval) => approval.custom)}
            reason={accessProblem ? `Could not check your security roles, so the actions are off: ${accessProblem}`
              : admin && !admin.isAdministrator ? 'You must be a System Administrator for this environment to use these functions.' : ''}
            onAction={(action) => void onAction(action)} />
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
      items: result.requests.filter((request) => request.approver.id !== result.newApprover.id).map((target) => ({ target, label: `${target.title} (${target.approver.name})` })),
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

/** Opens the reminder window. Returns the emails to send; or opens drafts of them and returns null. */
async function remind(context: ActionContext): Promise<Batch | null> {
  const { host, openDialog, tell, ask, admin, environment, progress } = context
  const found = await findRequests(context, 'Remind', 'no one to remind')
  if (!found) return null
  const { requests, skipped } = found
  const people = found.requests.map((request) => request.approver.id)
  const [link, emails, settings] = await Promise.all([
    getEnvironment(host.dataverse).then(({ id }) => receivedApprovalsLink(id)), getEmails(host.dataverse, people), host.getSettings(),
  ])

  const fill = (request: PendingRequest, template: string) => fillTemplate(template, { approver: request.approver.name, title: request.title, sender: admin.name, link })
  const subject = settings['reminder.subject'] ?? DEFAULT_SUBJECT
  const message = settings['reminder.message'] ?? DEFAULT_MESSAGE
  const result = await openDialog<{ subject: string; message: string; requests: PendingRequest[]; send: boolean }>((close) => (
    <RemindWindow title={`Remind about ${quantity(approvalsOf(requests))}`} {...{ subject, message, requests, skipped, environment, fill, close }} />
  ))
  if (!result) return null
  if ((result.subject !== subject.trim() || result.message !== message.trim())
    && (await ask('Remind', "You changed the reminder's wording. Make it your default for future reminders?", 'Yes'))) {
    await host.setSetting('reminder.subject', result.subject)
    await host.setSetting('reminder.message', result.message)
  }
  if (result.send) {
    return {
      action: 'Remind', comment: '', reminder: { subject: result.subject, message: result.message, sender: admin.name },
      items: result.requests.map((target) => ({ target, label: `${target.title} (${target.approver.name})` })),
    }
  }

  const without = result.requests.filter((request) => !emails.get(request.approver.id)).map((request) => `${request.title}: ${request.approver.name} has no email address.`)
  for (const request of result.requests) {
    if (!emails.get(request.approver.id)) continue
    progress(`Opening a draft to ${request.approver.name}...`)
    await host.openLink(draftLink(emails.get(request.approver.id)!, fill(request, result.subject), fill(request, result.message)))
  }
  if (without.length > 0) await tell('Remind', `No draft could be opened for:\n\n${without.join('\n')}`)
  return null
}
