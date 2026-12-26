import { APPROVAL, CURRENT_STEP, MODEL_TYPE, REQUEST, RESPONSE, TITLE, waitsForEveryone } from './columns'
import {
  type DataverseApi, type Reference, type Row, attributes, condition, fetchAll, fetchByIds, fetchOne, lookup, messageOf, numberOf, textOf,
} from './dataverse'

/**
 * Looking up what can be acted on, and approving, rejecting, reassigning and cancelling through the (undocumented) Teams
 * Approvals API, as in the XrmToolBox version. That API only lets people act on rows they own, so the row is assigned to
 * the admin first and given back afterwards; if the call fails, every change made so far is undone.
 */

export type Action = 'Approve' | 'Reject' | 'Respond' | 'Reassign' | 'Cancel' | 'Remind'
export interface Person { id: string; name: string; email: string }

/** A signed-in way to call https://approvals.teams.microsoft.com. Power Platform ToolBox cannot provide one yet. */
export interface TeamsApprovals {
  user: Person
  send(method: 'POST' | 'DELETE', path: string, body?: unknown): Promise<void>
}

export interface PendingRequest {
  id: string
  approvalId: string
  title: string
  approver: Reference
  choices: string[]
  custom: boolean
  sequential: boolean
  /** Others in the approval's steps (user ID to 1-based step): Teams will not reassign to them. */
  othersInSteps: Map<string, number>
  /** For an approval that waits for everyone: who has answered, and how. */
  responseSummary: string
}

export interface OpenApproval { approvalId: string; title: string; owner: Reference }
export interface BatchItem { target: PendingRequest | OpenApproval; label: string; response?: string }
export interface Batch { action: Action; comment: string; newApprover?: Person; items: BatchItem[] }

const REQUEST_APPROVAL = `${REQUEST}_approval`
const REQUEST_STEP = `${REQUEST}_stepnumber`
const REQUEST_OPTIONS = `${REQUEST}_options`
const RESPONSE_APPROVAL = `${RESPONSE}_approval`
const RESPONSE_STEP = `${RESPONSE}_stepnumber`
const RESPONSE_VALUE = `${RESPONSE}_response`
const ALLOW_REASSIGN = 'msdyn_flow_approval_allowreassign'
const ALLOW_CANCEL = 'msdyn_flow_approval_allowcancel'
const SYSTEM_ADMINISTRATOR = '627090ff-40a3-4053-8790-584edc5be201' // the template every copy of the role is made from

const filter = (...conditions: string[]) => `<filter>${conditions.join('')}</filter>`

// ---------------------------------------------------------------- looking up

/** The signed-in user, and whether they hold System Administrator, directly or through a team. */
export async function getAdmin(api: DataverseApi): Promise<Person & { isAdministrator: boolean }> {
  const id = String((await api.execute({ operationName: 'WhoAmI', operationType: 'function' })).UserId)
  const member = filter(condition('systemuserid', id))
  const roles = (link: string) => fetchAll(api, 'role', attributes('roleid') + filter(condition('roletemplateid', SYSTEM_ADMINISTRATOR)) + link)
  const [user, direct, throughTeam] = await Promise.all([
    fetchOne(api, 'systemuser', id, ['fullname', 'internalemailaddress']),
    roles(`<link-entity name="systemuserroles" from="roleid" to="roleid">${member}</link-entity>`),
    roles('<link-entity name="teamroles" from="roleid" to="roleid">'
      + `<link-entity name="teammembership" from="teamid" to="teamid">${member}</link-entity></link-entity>`),
  ])
  return { ...toPerson(user), id, isAdministrator: direct.length + throughTeam.length > 0 }
}

export async function getEnvironmentId(api: DataverseApi): Promise<string> {
  const result = await api.execute({
    operationName: 'RetrieveCurrentOrganization',
    operationType: 'function',
    parameters: { AccessType: "Microsoft.Dynamics.CRM.EndpointAccessType'Default'" },
  })
  const id = (result.Detail as Row | undefined)?.EnvironmentId
  if (!id) throw new Error('Dataverse did not say which Power Platform environment this is.')
  return String(id)
}

/** The chosen approvals' requests still to be answered: active, on an open approval and on its current step. */
export async function getPendingRequests(api: DataverseApi, approvalIds: string[]): Promise<PendingRequest[]> {
  const open = condition('statecode', 0)
  const rows = await fetchByIds(api, REQUEST, approvalIds, (ids) =>
    attributes(REQUEST_APPROVAL, 'ownerid', REQUEST_OPTIONS, REQUEST_STEP) + filter(open, condition(REQUEST_APPROVAL, ids))
    + `<link-entity name="${APPROVAL}" from="${APPROVAL}id" to="${REQUEST_APPROVAL}" alias="approval">`
    + `${attributes(TITLE, CURRENT_STEP, MODEL_TYPE)}${filter(open)}</link-entity>`)
  const approvalOf = (row: Row) => lookup(row, REQUEST_APPROVAL)?.id ?? ''

  // Approvals that wait for everyone keep answered requests active, so their responses tell who has answered.
  const everyone = new Set(rows.filter((row) => waitsForEveryone(textOf(row, `approval.${MODEL_TYPE}`))).map(approvalOf))
  const responses = await fetchByIds(api, RESPONSE, [...everyone], (ids) =>
    attributes(RESPONSE_APPROVAL, RESPONSE_STEP, RESPONSE_VALUE, 'ownerid') + filter(condition(RESPONSE_APPROVAL, ids)))

  const result: PendingRequest[] = []
  const summaries = new Map<string, string[]>()
  for (const row of rows) {
    const approvalId = approvalOf(row)
    const approver = lookup(row, 'ownerid')
    const step = numberOf(row, REQUEST_STEP)
    if (!approvalId || !approver || step !== numberOf(row, `approval.${CURRENT_STEP}`)) continue
    if (everyone.has(approvalId)) {
      const answer = responses.find((response) => lookup(response, RESPONSE_APPROVAL)?.id === approvalId
        && numberOf(response, RESPONSE_STEP) === step && lookup(response, 'ownerid')?.id === approver.id)
      const line = `${approver.name}: ${answer ? `responded ${textOf(answer, RESPONSE_VALUE) || '(no value)'}` : 'waiting'}`
      summaries.set(approvalId, [...(summaries.get(approvalId) ?? []), line])
      if (answer) continue
    }

    const siblings = rows.filter((other) => approvalOf(other) === approvalId)
    const othersInSteps = new Map<string, number>()
    for (const other of siblings) {
      const owner = lookup(other, 'ownerid')
      const otherStep = numberOf(other, REQUEST_STEP) + 1
      if (owner && owner.id !== approver.id) othersInSteps.set(owner.id, Math.min(otherStep, othersInSteps.get(owner.id) ?? otherStep))
    }
    const choices = parseChoices(textOf(row, REQUEST_OPTIONS))
    result.push({
      id: textOf(row, `${REQUEST}id`),
      approvalId,
      approver,
      choices,
      othersInSteps,
      title: textOf(row, `approval.${TITLE}`) || approvalId,
      custom: choices.map((choice) => choice.toLowerCase()).sort().join() !== 'approve,reject',
      sequential: new Set(siblings.map((other) => numberOf(other, REQUEST_STEP))).size > 1,
      responseSummary: '',
    })
  }
  for (const request of result) request.responseSummary = summaries.get(request.approvalId)?.join('; ') ?? ''
  return result
}

/** The answers an approver can give, stored as a JSON list; Approve and Reject when there is none. */
export function parseChoices(options: string): string[] {
  try {
    const choices = (JSON.parse(options) as unknown[]).filter((choice): choice is string => typeof choice === 'string' && choice.trim() !== '')
    if (choices.length > 0) return choices
  } catch {
    // Missing or not a list: a basic approval.
  }
  return ['Approve', 'Reject']
}

export async function getOpenApprovals(api: DataverseApi, approvalIds: string[]): Promise<OpenApproval[]> {
  const rows = await fetchByIds(api, APPROVAL, approvalIds, (ids) =>
    attributes(TITLE, 'ownerid') + filter(condition('statecode', 0), condition(`${APPROVAL}id`, ids)))
  return rows.map((row) => {
    const approvalId = textOf(row, `${APPROVAL}id`)
    return { approvalId, title: textOf(row, TITLE) || approvalId, owner: lookup(row, 'ownerid')! }
  })
}

/** Who an approval can be reassigned to: enabled, interactive users with an Entra ID account and an email address. */
export async function getPeople(api: DataverseApi): Promise<Person[]> {
  const rows = await fetchAll(api, 'systemuser', `${attributes('fullname', 'internalemailaddress')}<order attribute="fullname" />${filter(
    condition('isdisabled', 0), condition('applicationid', null), condition('azureactivedirectoryobjectid', null, 'not-null'),
    condition('internalemailaddress', null, 'not-null'), condition('accessmode', ['0', '1', '2']))}`)
  return rows.map(toPerson)
}

/** Email addresses by user ID. */
export async function getEmails(api: DataverseApi, userIds: string[]): Promise<Map<string, string>> {
  const rows = await fetchByIds(api, 'systemuser', userIds, (ids) => attributes('internalemailaddress') + filter(condition('systemuserid', ids)))
  return new Map(rows.map((row) => [textOf(row, 'systemuserid'), textOf(row, 'internalemailaddress')]))
}

const toPerson = (row: Row): Person => ({ id: textOf(row, 'systemuserid'), name: textOf(row, 'fullname'), email: textOf(row, 'internalemailaddress') })

/** Why a request cannot be reassigned to someone, or null if it can. */
export function whyNotReassignTo(request: PendingRequest, userId: string): string | null {
  if (request.approver.id === userId) return 'already the approver'
  const step = request.othersInSteps.get(userId)
  return step === undefined ? null : request.sequential ? `already on step ${step}` : 'already an approver'
}

// ---------------------------------------------------------------- checks, before anything is changed

class Refusal extends Error {}

/** Why an item cannot be acted on now, or null. Changes nothing. */
export async function precheck(api: DataverseApi, batch: Batch, item: BatchItem, user: Person): Promise<string | null> {
  const { target, response } = item
  try {
    if (!('approver' in target)) {
      await checkOpen(await fetchOne(api, APPROVAL, target.approvalId, ['statecode']))
      return null
    }
    await checkStillWaiting(api, target)
    if (batch.newApprover) {
      if (batch.newApprover.id === user.id) throw new Refusal("Teams won't reassign an approval to the person doing the reassigning. Pick someone else.")
      await checkNotInSteps(api, target, batch.newApprover)
    } else {
      if (!target.choices.some((choice) => choice.toLowerCase() === response?.toLowerCase())) {
        throw new Refusal(`"${response}" is not one of its responses (${target.choices.join(', ')}).`)
      }
      await checkNotAlsoApprover(api, target, user)
    }
    return null
  } catch (error) {
    if (error instanceof Refusal) return error.message
    throw error
  }
}

function checkOpen(approval: Row) {
  if (numberOf(approval, 'statecode') !== 0) throw new Refusal('It has already finished (answered or cancelled) in the meantime.')
}

async function checkStillWaiting(api: DataverseApi, request: PendingRequest) {
  const [now, approval] = await Promise.all([
    fetchOne(api, REQUEST, request.id, ['ownerid', 'statecode', REQUEST_STEP]),
    fetchOne(api, APPROVAL, request.approvalId, ['statecode', CURRENT_STEP]),
  ])
  checkOpen(approval)
  if (numberOf(now, 'statecode') !== 0 || lookup(now, 'ownerid')?.id !== request.approver.id) {
    throw new Refusal('It was answered or reassigned by someone else in the meantime. Refresh and try again.')
  }
  if (numberOf(now, REQUEST_STEP) !== numberOf(approval, CURRENT_STEP)) {
    throw new Refusal('The approval has moved on to another step in the meantime. Refresh and try again.')
  }
}

const otherRequests = (api: DataverseApi, request: PendingRequest, userId: string) => fetchAll(api, REQUEST, attributes(REQUEST_STEP) + filter(
  condition('statecode', 0), condition(REQUEST_APPROVAL, request.approvalId), condition('ownerid', userId), condition(`${REQUEST}id`, request.id, 'ne')))

/** The API is told the approval but not the request, so it could not tell the admin's own request from this one. */
async function checkNotAlsoApprover(api: DataverseApi, request: PendingRequest, user: Person) {
  if (request.approver.id !== user.id && (await otherRequests(api, request, user.id)).length > 0) {
    throw new Refusal(`${user.name} is also an approver of this approval and has not answered yet, so Teams could not tell whose request this answers. `
      + `Answer or reassign ${user.name}'s own request first.`)
  }
}

async function checkNotInSteps(api: DataverseApi, request: PendingRequest, newApprover: Person) {
  const steps = (await otherRequests(api, request, newApprover.id)).map((row) => numberOf(row, REQUEST_STEP) + 1)
  if (steps.length === 0) return
  const where = request.sequential || steps.some((step) => step > 1) ? `on step ${Math.min(...steps)} of this approval` : 'an approver of this approval'
  throw new Refusal(`${newApprover.name} is already ${where}, and Teams won't reassign to someone already in its steps. Pick someone else.`)
}

// ---------------------------------------------------------------- acting

type Undo = () => Promise<void>
let waitSeconds = 20
/** For tests: how long to wait for Teams' change to appear in Dataverse. */
export const setWaitSeconds = (seconds: number) => { waitSeconds = seconds }

/** Checks and acts on one item. Returns a warning ('' if none); throws, with its changes undone, if it was not done. */
export async function act(api: DataverseApi, teams: TeamsApprovals, batch: Batch, item: BatchItem, environmentId: string): Promise<string> {
  const problem = await precheck(api, batch, item, teams.user)
  if (problem) throw new Error(problem)
  const { target } = item
  if (!('approver' in target)) return cancel(api, teams, target, batch.comment, environmentId)
  return batch.newApprover
    ? reassign(api, teams, target, batch.newApprover, batch.comment, environmentId)
    : respond(api, teams, target, item.response!, batch.comment, environmentId)
}

async function respond(api: DataverseApi, teams: TeamsApprovals, request: PendingRequest, response: string, comment: string, environmentId: string) {
  const recordOwner = await approvalOwner(api, request.approvalId)
  const countResponses = async () => (await fetchAll(api, RESPONSE, attributes('ownerid')
    + filter(condition(RESPONSE_APPROVAL, request.approvalId), condition('ownerid', teams.user.id)))).length
  const before = await countResponses()
  await undoable(async (undo) => {
    await takeOver(api, REQUEST, request.id, request.approver, teams.user, undo)
    await teams.send('POST', '/api/UpdateApproval', {
      ApprovalId: request.approvalId, Properties: { Response: response, Comments: comment }, FlowEnvironment: environmentId,
    })
  })
  const recorded = await waitUntil(async () => (await countResponses()) > before)
  return lines(
    recorded ? '' : 'Teams accepted it, but the response has not appeared in Dataverse yet. Refresh in a minute to check.',
    await giveBack(api, REQUEST, request.id, request.approver, teams.user, 'the request'),
    await keepRecordOwner(api, request.approvalId, recordOwner),
  )
}

async function reassign(api: DataverseApi, teams: TeamsApprovals, request: PendingRequest, newApprover: Person, comment: string, environmentId: string) {
  const recordOwner = await approvalOwner(api, request.approvalId)
  await undoable(async (undo) => {
    await switchOn(api, request.approvalId, ALLOW_REASSIGN, undo)
    await takeOver(api, REQUEST, request.id, request.approver, teams.user, undo)
    await teams.send('POST', '/api/reassignApproval', {
      AssignedTo: newApprover.email, ApprovalId: request.approvalId, ApprovalRequestId: request.id,
      Properties: { Response: '', Comments: comment }, FlowEnvironment: environmentId,
    })
  })
  return lines(
    await giveBack(api, REQUEST, request.id, request.approver, teams.user, 'the old request'),
    await keepRecordOwner(api, request.approvalId, recordOwner),
  )
}

async function cancel(api: DataverseApi, teams: TeamsApprovals, approval: OpenApproval, comment: string, environmentId: string) {
  const { approvalId, owner } = approval
  await undoable(async (undo) => {
    await switchOn(api, approvalId, ALLOW_CANCEL, undo)
    await takeOver(api, APPROVAL, approvalId, owner, teams.user, undo)
    await teams.send('DELETE', `/api/cancelApproval/${approvalId}?flowEnvironment=${encodeURIComponent(environmentId)}`)
  })
  const closed = await waitUntil(async () => numberOf(await fetchOne(api, APPROVAL, approvalId, ['statecode']), 'statecode') === 1)
  return lines(
    closed ? '' : 'Teams accepted it, but the approval is still open in Dataverse. Refresh in a minute to check.',
    await giveBack(api, APPROVAL, approvalId, owner, teams.user, 'the approval'),
    comment.trim() ? await attempt(() => attachComment(api, approvalId, comment), 'Done, but the comment could not be attached: ') : '',
  )
}

/** Attached as a text file: Teams shows a note without a file as "null.txt". */
const attachComment = (api: DataverseApi, approvalId: string, comment: string) => api.create('annotation', {
  [`objectid_${APPROVAL}@odata.bind`]: `/${APPROVAL}s(${approvalId})`,
  subject: 'Cancelled',
  notetext: comment,
  isdocument: true,
  filename: 'admin_comment.txt',
  mimetype: 'text/plain',
  documentbody: btoa(Array.from(new TextEncoder().encode(comment), (byte) => String.fromCharCode(byte)).join('')),
})

/** Runs the steps of an action; if one fails, undoes the earlier ones (latest first) and rethrows. */
async function undoable(steps: (undo: Undo[]) => Promise<void>) {
  const undo: Undo[] = []
  try {
    await steps(undo)
  } catch (error) {
    const problems: string[] = []
    for (const step of undo.reverse()) problems.push(await attempt(step, 'One of its changes could not be undone: '))
    throw new Error(lines(messageOf(error), ...problems))
  }
}

async function attempt(action: () => Promise<unknown>, prefix: string): Promise<string> {
  try {
    await action()
    return ''
  } catch (error) {
    return prefix + messageOf(error)
  }
}

const lines = (...texts: string[]) => texts.filter(Boolean).join('\n')

async function switchOn(api: DataverseApi, approvalId: string, column: string, undo: Undo[]) {
  if ((await fetchOne(api, APPROVAL, approvalId, [column]))[column] !== false) return
  await api.update(APPROVAL, approvalId, { [column]: true })
  undo.push(() => api.update(APPROVAL, approvalId, { [column]: false }))
}

const setOwner = (api: DataverseApi, table: string, id: string, owner: { id: string; type?: string }) =>
  api.update(table, id, { 'ownerid@odata.bind': `/${owner.type ?? 'systemuser'}s(${owner.id})` })

async function takeOver(api: DataverseApi, table: string, id: string, owner: Reference, user: Person, undo: Undo[]) {
  if (owner.id === user.id) return
  undo.push(() => setOwner(api, table, id, owner)) // before assigning: a call that fails may still have gone through
  await setOwner(api, table, id, { id: user.id })
}

async function giveBack(api: DataverseApi, table: string, id: string, owner: Reference, user: Person, what: string) {
  if (owner.id === user.id) return ''
  return attempt(() => setOwner(api, table, id, owner), `Done, but ${what} could not be given back to ${owner.name} (it is still owned by ${user.name}): `)
}

const approvalOwner = async (api: DataverseApi, approvalId: string) => lookup(await fetchOne(api, APPROVAL, approvalId, ['ownerid']), 'ownerid')

/** Puts the approval record's owner (who requested it) back if the action changed it. */
async function keepRecordOwner(api: DataverseApi, approvalId: string, owner: Reference | null) {
  if (!owner) return ''
  return attempt(async () => {
    if ((await approvalOwner(api, approvalId))?.id !== owner.id) await setOwner(api, APPROVAL, approvalId, owner)
  }, `Done, but could not make sure the approval is still owned by ${owner.name}: `)
}

/** Checks once a second. A failed check counts as "not yet": the action itself worked, so the row must still be given back. */
async function waitUntil(done: () => Promise<boolean>): Promise<boolean> {
  for (let second = 0; ; second++) {
    if (await done().catch(() => false)) return true
    if (second >= waitSeconds) return false
    await new Promise((resolve) => setTimeout(resolve, 1000))
  }
}
