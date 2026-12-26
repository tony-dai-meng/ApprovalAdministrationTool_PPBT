import { beforeEach, describe, expect, it, vi } from 'vitest'
import { runBatch } from '../src/batch'
import { fakeTeams } from '../src/dev/fakeHost'
import type { FakeDataverse } from '../src/dev/fakeDataverse'
import { sampleDataverse } from '../src/dev/sampleData'
import { invokeHeadless } from '../src/headless'
import { type Batch, act, getAdmin, getOpenApprovals, getPendingRequests, getPeople, precheck, setWaitSeconds } from '../src/services/actions'

let dataverse: FakeDataverse
let teams: ReturnType<typeof fakeTeams>
const ANA = { id: 'ana', name: 'Ana Sample', email: 'ana@example.com' }

beforeEach(() => {
  dataverse = sampleDataverse()
  teams = fakeTeams(dataverse)
  setWaitSeconds(0)
})

const request = async (approval: string, approver: string) => (await getPendingRequests(dataverse, [approval])).find((item) => item.approver.id === approver)!
const respond = async (approval: string, approver: string, response = 'Approve'): Promise<Batch> =>
  ({ action: 'Approve', comment: 'ok', items: [{ target: await request(approval, approver), label: approval, response }] })
const run = (batch: Batch) => act(dataverse, teams, batch, batch.items[0], 'env')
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
    expect(teams.calls).toEqual([{ path: '/api/UpdateApproval', body: { ApprovalId: 'a2', Properties: { Response: 'Approve', Comments: 'ok' }, FlowEnvironment: 'env' } }])
    expect(requestOwner('a2-0-sam')).toBe('sam')
  })

  it('undoes everything when Teams refuses, and says why', async () => {
    const batch: Batch = { action: 'Reassign', comment: '', newApprover: ANA, items: [{ target: await request('a4', 'sam'), label: 'a4' }] }
    teams.send = async () => { throw new Error('Teams said no') }
    await expect(run(batch)).rejects.toThrow('Teams said no')
    expect(requestOwner('a4-0-sam')).toBe('sam')
    expect(dataverse.tables.msdyn_flow_approval.find((row) => row.msdyn_flow_approvalid === 'a4')!.msdyn_flow_approval_allowreassign).toBe(false)
  })

  it('warns, rather than fails, when the request cannot be given back', async () => {
    dataverse.failOn = (_table, _id, record) => String(record['ownerid@odata.bind']).includes('(sam)')
    expect(await run(await respond('a2', 'sam'))).toContain('could not be given back to Sam Example')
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
  const problem = (batch: Batch) => precheck(dataverse, batch, batch.items[0], teams.user)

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
    expect(await problem(await reassign(teams.user))).toContain('the person doing the reassigning')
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
    await runBatch(dataverse, teams, 'env', await mixed(), answers)
    expect(answers.ask).toHaveBeenCalledWith('Approve', expect.stringMatching(/^Nothing has been approved yet. 1 of 2 can't be:[\s\S]*Go ahead with the other one\?$/), 'Go ahead')
    expect(dataverse.changes).toEqual([])
    expect(teams.calls).toEqual([])
  })
  it('does the rest when the admin says yes', async () => {
    const answers = ui(true)
    await runBatch(dataverse, teams, 'env', await mixed(), answers)
    expect(teams.calls).toHaveLength(1)
    expect(answers.tell).toHaveBeenCalledWith('Approve', '1 of 1 approved.')
  })
  it('offers to retry what failed', async () => {
    const send = teams.send
    teams.send = async () => { teams.send = send; throw new Error('Busy') }
    const answers = ui(true)
    await runBatch(dataverse, teams, 'env', await respond('a2', 'sam'), answers)
    expect(answers.ask).toHaveBeenCalledWith('Approve', expect.stringContaining('Busy'), 'Try again')
    expect(answers.tell).toHaveBeenCalledWith('Approve', '1 of 1 approved.')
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
