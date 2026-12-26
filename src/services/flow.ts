import { APPROVAL, CURRENT_STEP, REQUEST, RESPONSE } from './columns'
import {
  type DataverseApi, type Reference, type Row, attributes, condition, fetchAll, fetchByIds, fetchOne, lookup, numberOf, textOf,
} from './dataverse'

export type FlowState = 'requester' | 'waiting' | 'approved' | 'rejected' | 'responded' | 'notstarted' | 'noresponse'
export interface FlowPerson { id: string; name: string; jobTitle: string; photo: string; state: FlowState; response: string }
export interface FlowStep { number: number; people: FlowPerson[] }
export interface ApprovalFlow { requester: FlowPerson | null; steps: FlowStep[]; currentStep: number | null }

const REASSIGNED = 192350000

/** Who requested an approval and who it goes to, step by step, with how each answered. */
export async function loadFlow(api: DataverseApi, approvalId: string): Promise<ApprovalFlow> {
  const requestStep = `${REQUEST}_stepnumber`
  const reassignedFrom = `${REQUEST}_reassignedfrom`
  const responseStep = `${RESPONSE}_stepnumber`
  const response = `${RESPONSE}_response`
  const oldestFirst = '<order attribute="createdon" />'
  const [approval, requests, responses] = await Promise.all([
    fetchOne(api, APPROVAL, approvalId, ['ownerid', 'statecode', CURRENT_STEP]),
    fetchAll(api, REQUEST, `${attributes('ownerid', 'statuscode', 'createdon', requestStep, reassignedFrom)}${oldestFirst}`
      + `<filter>${condition(`${REQUEST}_approval`, approvalId)}</filter>`),
    fetchAll(api, RESPONSE, `${attributes('ownerid', responseStep, response, 'createdon')}${oldestFirst}`
      + `<filter>${condition(`${RESPONSE}_approval`, approvalId)}</filter>`),
  ])

  const requester = lookup(approval, 'ownerid')
  const owners = [requester, ...requests.map((row) => lookup(row, 'ownerid'))].filter((owner): owner is Reference => owner?.type === 'systemuser')
  const userRows = await fetchByIds(api, 'systemuser', owners.map((owner) => owner.id), (ids) =>
    `${attributes('fullname', 'title', 'jobtitle', 'entityimage')}<filter>${condition('systemuserid', ids)}</filter>`)
  const users = new Map(userRows.map((row) => [textOf(row, 'systemuserid'), row]))
  const currentStep = numberOf(approval, 'statecode') === 0 ? numberOf(approval, CURRENT_STEP) : null

  // A reassigned request is replaced by the one made for the new approver.
  const replaced = new Set(requests.map((row) => lookup(row, reassignedFrom)?.id))
  const steps: FlowStep[] = []
  for (const row of requests) {
    const owner = lookup(row, 'ownerid')
    if (!owner || replaced.has(textOf(row, `${REQUEST}id`)) || numberOf(row, 'statuscode') === REASSIGNED) continue
    const number = numberOf(row, requestStep)
    let step = steps.find((item) => item.number === number)
    if (!step) steps.push(step = { number, people: [] })
    if (!step.people.some((person) => person.id === owner.id)) step.people.push(toPerson(owner, users))
  }
  steps.sort((a, b) => a.number - b.number)

  for (const { number, people } of steps) {
    const left = responses.filter((row) => numberOf(row, responseStep) === number)
    for (const person of people) {
      let index = left.findIndex((row) => lookup(row, 'ownerid')?.id === person.id)
      // A response given on someone's behalf is owned by whoever sent it: with one person on the step, it is theirs.
      if (index < 0 && people.length === 1 && left.length === 1) index = 0
      if (index >= 0) {
        person.response = textOf(left.splice(index, 1)[0], response)
        const value = person.response.toLowerCase()
        person.state = value === 'approve' ? 'approved' : value === 'reject' ? 'rejected' : 'responded'
      } else if (currentStep === null || number < currentStep) person.state = 'noresponse'
      else person.state = number === currentStep ? 'waiting' : 'notstarted'
    }
  }
  return { requester: requester && { ...toPerson(requester, users), state: 'requester' }, steps, currentStep }
}

function toPerson(owner: Reference, users: Map<string, Row>): FlowPerson {
  const user = users.get(owner.id) ?? {}
  return {
    id: owner.id,
    name: textOf(user, 'fullname') || owner.name,
    jobTitle: textOf(user, 'title') || textOf(user, 'jobtitle'),
    photo: textOf(user, 'entityimage'),
    state: 'waiting',
    response: '',
  }
}

/** Up to two initials: of the first and last word of the name. */
export function initials(name: string): string {
  const words = name.split(/[\s.\-_]+/).filter((word) => /^[\p{L}\p{N}]/u.test(word))
  const used = words.length > 1 ? [words[0], words[words.length - 1]] : words
  return used.map((word) => [...word][0]).join('').toUpperCase() || '?'
}
