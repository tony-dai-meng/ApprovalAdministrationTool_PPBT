import { beforeEach, describe, expect, it, vi } from 'vitest'
import { resume, runBatch, unfinishedText } from '../src/batch'
import { FakeAccount, fakeHost } from '../src/dev/fakeHost'
import type { FakeDataverse } from '../src/dev/fakeDataverse'
import { sampleDataverse } from '../src/dev/sampleData'
import { invokeHeadless } from '../src/headless'
import { Journal } from '../src/services/journal'
import { teamsApprovals } from '../src/services/microsoft'
import { type ActingContext, type Batch, act, getAdmin, getOpenApprovals, getPendingRequests, getPeople, giveBackLeftover, precheck, setWaitSeconds } from '../src/services/actions'

let dataverse: FakeDataverse
let account: FakeAccount
let on: ActingContext
const ADMIN = { id: 'admin', name: 'Avery Admin', email: 'admin@example.com' }
const ANA = { id: 'ana', name: 'Ana Sample', email: 'ana@example.com' }

beforeEach(() => {
  dataverse = sampleDataverse()
  account = new FakeAccount(dataverse)
  on = {
    api: dataverse, account, teams: teamsApprovals(account, ADMIN), environmentId: 'env', checkConnection: async () => {},
    journal: new Journal(fakeHost(new URLSearchParams(), dataverse), 'https://one.example.com'),
  }
  setWaitSeconds(0)
})

const request = async (approval: string, approver: string) => (await getPendingRequests(dataverse, [approval])).find((item) => item.approver.id === approver)!
const respond = async (approval: string, approver: string, response = 'Approve'): Promise<Batch> =>
  ({ action: 'Approve', comment: 'ok', items: [{ target: await request(approval, approver), label: approval, response }] })
const run = (batch: Batch) => act(on, batch, batch.items[0])
const ownerOf = (table: string, id: string) => dataverse.tables[table].find((row) => row[`${table}id`] === id)!._ownerid_value
const requestOwner = (id: string) => ownerOf('msdyn_flow_approvalrequest', id)

describe('who can act, and on what', () => {
  it('knows an administrator', async () => {
    expect((await getAdmin(dataverse)).isAdministrator).toBe(true)
    expect((await getAdmin(sampleDataverse({ administrator: false }))).isAdministrator).toBe(false)
  })
  it('finds only requests still to be answered', async () => {
    const found = await getPendingRequests(dataverse, ['a1', 'a2', 'a3', 'a5', 'a6'])
    expect(found.map((item) => item.id).sort()).toEqual(['a1-1-ana', 'a2-0-cleo', 'a2-0-sam', 'a3-0-cleo', 'a5-0-ben'])
    expect(found.find((item) => item.approvalId === 'a3')!.responseSummary).toBe('Ana Sample: responded Approve; Cleo Demo: waiting')
    expect(found.find((item) => item.approvalId === 'a5')).toMatchObject({ custom: true, choices: ['May', 'June'] })
  })
  it('offers people to reassign to', async () => { expect(await getPeople(dataverse)).toHaveLength(6) })
})

describe('acting', () => {
  it('approves as the admin and gives the request back', async () => {
    expect(await run(await respond('a2', 'sam'))).toBe('')
    expect(account.calls).toEqual([{ method: 'POST', path: '/api/UpdateApproval', body: { ApprovalId: 'a2', Properties: { Response: 'Approve', Comments: 'ok' }, FlowEnvironment: 'env' } }])
    expect(requestOwner('a2-0-sam')).toBe('sam')
  })

  it('undoes everything when Teams refuses, and says why', async () => {
    const batch: Batch = { action: 'Reassign', comment: '', newApprover: ANA, items: [{ target: await request('a4', 'sam'), label: 'a4' }] }
    dataverse.requestColumn = 'msdyn_x_allowreassignment'
    const row = dataverse.tables.msdyn_flow_approvalrequest.find((item) => item.msdyn_flow_approvalrequestid === 'a4-0-sam')!
    row.msdyn_x_allowreassignment = false
    on.teams.send = async () => {
      expect(row).toMatchObject({ msdyn_x_allowreassignment: true, _ownerid_value: 'admin' })
      expect(await on.journal.rows()).toMatchObject([{ id: 'a4-0-sam', owner: { id: 'sam' }, borrowerId: 'admin' }])
      throw new Error('Teams said no')
    }
    await expect(run(batch)).rejects.toThrow('Teams said no')
    expect(requestOwner('a4-0-sam')).toBe('sam')
    expect(dataverse.tables.msdyn_flow_approval.find((row) => row.msdyn_flow_approvalid === 'a4')!.msdyn_flow_approval_allowreassign).toBe(false)
    expect(row.msdyn_x_allowreassignment).toBe(false)
    expect(await on.journal.rows()).toEqual([])
  })

  it('warns, rather than fails, when the request cannot be given back', async () => {
    dataverse.failOn = (_table, _id, record) => String(record['ownerid@odata.bind']).includes('(sam)')
    expect(await run(await respond('a2', 'sam'))).toContain('could not be given back to Sam Example')
    expect(await on.journal.rows()).toHaveLength(1)
  })

  it('cancels, gives the approval back to its requester and attaches the comment', async () => {
    const [target] = await getOpenApprovals(dataverse, ['a2'])
    expect(await run({ action: 'Cancel', comment: 'Déjà vu', items: [{ target, label: 'a2' }] })).toBe('')
    expect(ownerOf('msdyn_flow_approval', 'a2')).toBe('rita')
    const note = dataverse.changes.find((change) => change.table === 'annotation')!.record
    expect(Buffer.from(String(note.documentbody), 'base64').toString('utf8')).toBe('Déjà vu')
  })
})

describe('checks before anything changes', () => {
  const problem = (batch: Batch) => precheck(dataverse, batch, batch.items[0], ADMIN)

  it('refuses a response the approval does not have', async () => { expect(await problem(await respond('a4', 'sam', 'Madrid'))).toContain('not one of its responses') })
  it('refuses a request answered meanwhile', async () => {
    const batch = await respond('a2', 'sam')
    dataverse.tables.msdyn_flow_approvalrequest.find((row) => row.msdyn_flow_approvalrequestid === 'a2-0-sam')!.statecode = 1
    expect(await problem(batch)).toContain('in the meantime')
  })
  it("refuses when the admin's own request could be answered instead", async () => {
    const batch = await respond('a2', 'sam')
    const row = dataverse.tables.msdyn_flow_approvalrequest.find((item) => item.msdyn_flow_approvalrequestid === 'a2-0-cleo')!
    row._ownerid_value = 'admin'
    expect(await problem(batch)).toContain('also an approver')
  })
  it('refuses to reassign to the admin, or to someone already in the steps', async () => {
    const reassign = async (newApprover: typeof ANA): Promise<Batch> =>
      ({ action: 'Reassign', comment: '', newApprover, items: [{ target: await request('a1', 'ana'), label: 'a1' }] })
    expect(await problem(await reassign(ADMIN))).toContain('the person doing the reassigning')
    expect(await problem(await reassign({ id: 'ben', name: 'Ben', email: '' }))).toContain('on step 3')
    expect(await problem(await reassign({ id: 'cleo', name: 'Cleo', email: '' }))).toBeNull()
    expect(dataverse.changes).toEqual([])
  })
})

describe('a batch', () => {
  const ui = (answer: boolean) => ({ progress: vi.fn(), tell: vi.fn(async () => {}), ask: vi.fn(async () => answer) })
  const mixed = async (): Promise<Batch> => ({ action: 'Approve', comment: '', items: [...(await respond('a2', 'sam')).items, ...(await respond('a4', 'sam')).items] })

  it('changes nothing when some cannot be done and the admin says no', async () => {
    const answers = ui(false)
    await runBatch(on, await mixed(), answers)
    expect(answers.ask).toHaveBeenCalledWith('Approve', expect.stringMatching(/^Nothing has been approved yet. 1 of 2 can't be:[\s\S]*Go ahead with the other one\?$/), 'Go ahead')
    expect(dataverse.changes).toEqual([])
    expect(account.calls).toEqual([])
  })
  it('does the rest when the admin says yes', async () => {
    const answers = ui(true)
    await runBatch(on, await mixed(), answers)
    expect(account.calls).toHaveLength(1)
    expect(answers.tell).toHaveBeenCalledWith('Approve', '1 of 1 approved.')
  })
  it('offers to retry what failed', async () => {
    const send = on.teams.send
    on.teams.send = async () => { on.teams.send = send; throw new Error('Busy') }
    const answers = ui(true)
    await runBatch(on, await respond('a2', 'sam'), answers)
    expect(answers.ask).toHaveBeenCalledWith('Approve', expect.stringContaining('Busy'), 'Try again')
    expect(answers.tell).toHaveBeenCalledWith('Approve', '1 of 1 approved.')
  })
})

describe('when the tool closes in the middle', () => {
  const quiet = () => ({ progress: vi.fn(), tell: vi.fn(async () => {}), ask: vi.fn(async () => true) })

  it('does not touch a row if it cannot be written to the journal first', async () => {
    on.journal.borrowed = async () => { throw new Error('Disk full') }
    await expect(run(await respond('a2', 'sam'))).rejects.toThrow('Disk full')
    expect(dataverse.changes).toEqual([])
    expect(account.calls).toEqual([])
  })

  it('stops, changing nothing, once switched to another environment', async () => {
    on.checkConnection = async () => { throw new Error('Switched') }
    await expect(run(await respond('a2', 'sam'))).rejects.toThrow('Switched')
    expect(dataverse.changes).toEqual([])
  })

  it('knows what was left, and finishes only that', async () => {
    const items = [...(await respond('a2', 'sam')).items, ...(await respond('a1', 'ana')).items, ...(await respond('a8', 'admin')).items]
    const send = on.teams.send
    let calls = 0
    // The second call never comes back: the tool has closed.
    on.teams.send = (...call) => (++calls === 2 ? new Promise(() => {}) : send(...call))
    void runBatch(on, { action: 'Approve', comment: '', items }, quiet())
    await vi.waitFor(() => expect(calls).toBe(2))

    const [saved] = await on.journal.batches()
    expect(saved.items.map((item) => item.state)).toEqual(['done', 'started', 'waiting'])
    expect(unfinishedText(saved)).toMatch(/✓ a2: approved\n\? a1: under way when it stopped, so it may have gone through\n• a8: not started[\s\S]*Try the 2 not done/)
    const [row] = await on.journal.rows()
    expect(row.id).toBe('a1-1-ana')
    expect(await giveBackLeftover(dataverse, row)).toBe('given back to Ana Sample')
    expect(await giveBackLeftover(dataverse, row)).toBe('already back with Ana Sample')
    expect(requestOwner('a1-1-ana')).toBe('ana')

    on.teams.send = send
    dataverse.tables.msdyn_flow_approval.find((item) => item.msdyn_flow_approvalid === 'a8')!.statecode = 1 // answered meanwhile
    const { batch, refused } = await resume(dataverse, saved)
    expect(batch.items.map((item) => item.label)).toEqual(['a1'])
    expect(refused).toEqual([expect.stringContaining('a8: it is no longer waiting')])
    const ui = quiet()
    await runBatch(on, batch, ui, refused)
    expect(ui.tell).toHaveBeenCalledWith('Approve', '1 of 1 approved.')
    expect(await on.journal.batches()).toEqual([])
  })

  it('leaves a row someone else has taken since', async () => {
    const row = { url: '', table: 'msdyn_flow_approvalrequest', id: 'a2-0-sam', title: '', owner: { id: 'ana', name: 'Ana', type: 'systemuser' }, borrowerId: 'admin', borrowedOn: '' }
    expect(await giveBackLeftover(dataverse, row)).toContain('left as it is')
    expect(dataverse.changes).toEqual([])
  })

  it('keeps each environment apart', async () => {
    const store = fakeHost(new URLSearchParams(), dataverse)
    const [one, two] = [new Journal(store, 'one'), new Journal(store, 'two')]
    const row = { table: 't', title: '', owner: { id: 'o', name: '', type: 'systemuser' }, borrowerId: 'b' }
    await Promise.all([one.borrowed({ ...row, id: '1' }), one.borrowed({ ...row, id: '2' })])
    await two.borrowed({ ...row, id: '3' })
    await one.returned('1')
    expect((await one.rows()).map((item) => item.id)).toEqual(['2'])
    expect((await two.rows()).map((item) => item.id)).toEqual(['3'])
  })
})

describe('reminding', () => {
  const reminder = { subject: '[Title]', message: 'Hi [First name]\n[Link]', sender: 'Avery' }
  const remind = async (approval: string, approver: string): Promise<Batch> =>
    ({ action: 'Remind', comment: '', reminder, items: [{ target: { ...(await request(approval, approver)), title: '<b>Laptop</b>' }, label: approval }] })

  it('emails the approver, with nothing in it read as HTML, and changes nothing', async () => {
    reminder.message = '[Title] for [First name]\n[Link]'
    await run(await remind('a2', 'sam'))
    expect(account.emails).toHaveLength(1)
    expect(account.emails[0].toRecipients[0].emailAddress.address).toBe('sam@example.com')
    expect(account.emails[0].body.content).toBe('&#60;b&#62;Laptop&#60;/b&#62; for Sam<br><a href="https://make.powerautomate.com/environments/env/approvals/received">https://make.powerautomate.com/environments/env/approvals/received</a>')
    expect(dataverse.changes).toEqual([])
  })
  it('refuses to remind yourself, or someone without an account', async () => {
    const problem = async (batch: Batch) => precheck(dataverse, batch, batch.items[0], ADMIN)
    expect(await problem(await remind('a8', 'admin'))).toContain('That approver is you')
    dataverse.tables.systemuser.find((user) => user.systemuserid === 'sam')!.azureactivedirectoryobjectid = null
    expect(await problem(await remind('a2', 'sam'))).toContain('no Microsoft Entra ID account')
  })
  it('never sends one again that was under way', async () => {
    const saved = { id: '1', url: '', startedOn: '2026-12-16T10:00:00Z', action: 'Remind' as const, comment: '', reminder,
      items: [{ approvalId: 'a2', requestId: 'a2-0-sam', label: 'a2', state: 'started' as const, result: '' }] }
    expect((await resume(dataverse, saved)).batch.items).toEqual([])
    expect(unfinishedText(saved)).toContain('nothing left in it')
  })
})

describe('the AI entry point', () => {
  it('lists open approvals, oldest first, without details, and changes nothing', async () => {
    vi.stubGlobal('dataverseAPI', dataverse)
    vi.stubGlobal('toolboxAPI', { connections: { getActiveConnection: async () => ({ name: 'Contoso' }) } })
    const call = (input: object) => invokeHeadless(input, { updateProgress: () => {} })
    const all = await call({})
    expect(all).toMatchObject({ environment: 'Contoso', matching: 6 })
    expect(all.approvals[0]).toMatchObject({ title: 'Q3 budget increase', waitingOn: 'Ana Sample', daysOpen: 12 })
    expect(JSON.stringify(all)).not.toContain('Licences')
    expect((await call({ openForDays: 5, person: 'sam example', top: 1 })).approvals.map((item) => item.id)).toEqual(['a4'])
    expect((await call({ openForDays: 'x', top: -3 })).approvals).toHaveLength(1)
    expect(dataverse.changes).toEqual([])
    vi.unstubAllGlobals()
  })
})
