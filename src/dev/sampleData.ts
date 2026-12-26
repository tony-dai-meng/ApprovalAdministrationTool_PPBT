import type { Row } from '../services/dataverse'
import { FakeDataverse, setOwner } from './fakeDataverse'

/** Made-up approvals of every kind, for tests and browser previews. */

const FORMATTED = '@OData.Community.Display.V1.FormattedValue'
const STATUS: Record<number, string> = { 192350000: 'Created', 192350001: 'Pending', 192350004: 'Completed', 192350006: 'Canceled' }

const USERS: [string, string, string][] = [
  ['admin', 'Avery Admin', 'Platform Administrator'],
  ['rita', 'Rita Requester', 'Project Manager'],
  ['sam', 'Sam Example', 'HR Manager'],
  ['ana', 'Ana Sample', 'Marketing Assistant'],
  ['ben', 'Ben Placeholder', 'Designer'],
  ['cleo', 'Cleo Demo', 'Finance Lead'],
]

export const CAPTIONS: Record<string, string> = {
  msdyn_flow_approval_title: 'Title',
  ownerid: 'Owner',
  msdyn_flow_approval_allowcancel: 'Allow Cancel',
  msdyn_flow_approval_allowreassign: 'Allow Reassign',
  msdyn_flow_approval_modeltype: 'Approval Model Type',
  msdyn_flow_approval_itemlink: 'Item Link',
  msdyn_flow_approval_itemlinkdescription: 'Item Link Description',
  msdyn_flow_approval_requesttype: 'Request Type',
  msdyn_flow_approval_priority: 'Priority',
  msdyn_flow_approval_sendemail: 'Send Email',
  msdyn_flow_approval_source: 'Source',
  currentstage: 'Current Stage',
  statuscode: 'Status Reason',
  msdyn_flow_approval_result: 'Result',
  msdyn_flow_approval_details: 'Details',
  createdon: 'Created On',
  statecode: 'Status',
}

interface Sample {
  id: string
  title: string
  model: 'basic' | 'awaitall' | 'action' | 'awaitallaction' | 'sequential'
  /** The people on each step. */
  steps: string[][]
  step?: number
  status?: number
  choices?: string[]
  /** Who answered: [person, step, answer, comment]. */
  answers?: [string, number, string, string?][]
  /** Requests passed on: [who had it, step, who it went to]. */
  reassigned?: [string, number, string][]
  details?: string
  daysAgo: number
}

const SAMPLES: Sample[] = [
  {
    id: 'a1', title: 'Q3 budget increase', model: 'sequential', steps: [['sam'], ['ana'], ['ben']], step: 1, daysAgo: 12, answers: [['sam', 0, 'Approve', 'Fine by me & "HR" <b>now</b>.\nCheck the training dates with Ben first.']],
    reassigned: [['cleo', 1, 'ana']],
    details: 'Please approve the **budget** for Q3.\n\n| Item | Cost |\n| --- | --- |\n| Licences | $4,200 |\n| Training | $1,800 |\n\n[See the plan](https://example.com/plan)',
  },
  { id: 'a2', title: 'New laptop for Ben', model: 'basic', steps: [['cleo', 'sam']], daysAgo: 3, details: 'A **laptop** for the design team.' },
  { id: 'a3', title: 'Publish the press release', model: 'awaitall', steps: [['ana', 'cleo']], daysAgo: 5, answers: [['ana', 0, 'Approve']] },
  { id: 'a4', title: 'Team offsite location', model: 'action', steps: [['sam']], daysAgo: 8, choices: ['Lisbon', 'Porto', 'Stay home'] },
  { id: 'a5', title: 'Pick a launch date', model: 'awaitallaction', steps: [['ana', 'ben']], daysAgo: 2, choices: ['May', 'June'], answers: [['ana', 0, 'June']] },
  { id: 'a6', title: 'Travel request: Oslo', model: 'basic', steps: [['cleo']], status: 192350004, daysAgo: 30, answers: [['cleo', 0, 'Approve']] },
  { id: 'a7', title: 'Old vendor contract', model: 'basic', steps: [['ben']], status: 192350006, daysAgo: 44 },
  { id: 'a8', title: 'Expense report 1042', model: 'basic', steps: [['admin']], daysAgo: 1 },
]

export function sampleDataverse(options: { administrator?: boolean } = {}): FakeDataverse {
  const users: Row[] = USERS.map(([id, fullname, title]) => ({
    systemuserid: id, fullname, title, internalemailaddress: `${id}@example.com`, isdisabled: false, accessmode: 0, azureactivedirectoryobjectid: `entra-${id}`,
  }))
  const approvals: Row[] = []
  const requests: Row[] = []
  const responses: Row[] = []
  for (const sample of SAMPLES) {
    const status = sample.status ?? 192350001
    const finished = status >= 192350004
    const createdon = new Date(Date.now() - sample.daysAgo * 86_400_000).toISOString()
    const approval: Row = {
      msdyn_flow_approvalid: sample.id,
      msdyn_flow_approval_title: sample.title,
      msdyn_flow_approval_details: sample.details ?? '',
      msdyn_flow_approval_modeltype: `msdyn_flow_${sample.model}approvalmodel`,
      msdyn_flow_approval_currentstepnumber: sample.step ?? 0,
      msdyn_flow_approval_result: finished ? sample.answers?.[0][2] ?? null : null,
      statecode: finished ? 1 : 0,
      createdon,
    }
    const choice = (column: string, value: unknown, label: string) => { approval[column] = value; approval[column + FORMATTED] = label }
    choice('statuscode', status, STATUS[status])
    choice('msdyn_flow_approval_allowcancel', false, 'No')
    choice('msdyn_flow_approval_allowreassign', sample.model === 'basic', sample.model === 'basic' ? 'Yes' : 'No')
    choice('msdyn_flow_approval_sendemail', true, 'Yes')
    choice('msdyn_flow_approval_priority', 192350002, 'Medium')
    choice('msdyn_flow_approval_requesttype', 192350000, 'Basic')
    setOwner(approval, 'ownerid', 'rita', users)
    approvals.push(approval)

    sample.steps.forEach((people, step) => people.forEach((person) => {
      const request: Row = {
        msdyn_flow_approvalrequestid: `${sample.id}-${step}-${person}`,
        _msdyn_flow_approvalrequest_approval_value: sample.id,
        msdyn_flow_approvalrequest_stepnumber: step,
        msdyn_flow_approvalrequest_options: JSON.stringify(sample.choices ?? ['Approve', 'Reject']),
        statecode: 0,
        statuscode: 1,
        createdon,
      }
      setOwner(request, 'ownerid', person, users)
      requests.push(request)
    }))
    for (const [person, step, to] of sample.reassigned ?? []) {
      const request = requests.find((row) => row.msdyn_flow_approvalrequestid === `${sample.id}-${step}-${to}`)!
      const earlier: Row = { ...request, msdyn_flow_approvalrequestid: `${sample.id}-${step}-${person}`, statecode: 1, statuscode: 192350000 }
      setOwner(earlier, 'ownerid', person, users)
      request._msdyn_flow_approvalrequest_reassignedfrom_value = earlier.msdyn_flow_approvalrequestid
      requests.push(earlier)
    }
    for (const [person, step, answer, comment] of sample.answers ?? []) addResponse(responses, users, sample.id, step, person, answer, comment)
  }
  return new FakeDataverse({
    systemuser: users,
    msdyn_flow_approval: approvals,
    msdyn_flow_approvalrequest: requests,
    msdyn_flow_approvalresponse: responses,
    role: [{ roleid: 'role1', roletemplateid: '627090ff-40a3-4053-8790-584edc5be201' }],
    systemuserroles: options.administrator === false ? [] : [{ roleid: 'role1', systemuserid: 'admin' }],
  }, 'admin', CAPTIONS)
}

export function addResponse(responses: Row[], users: Row[], approvalId: string, step: number, person: string, answer: string, comment = '') {
  const response: Row = {
    _msdyn_flow_approvalresponse_approval_value: approvalId,
    msdyn_flow_approvalresponse_stepnumber: step,
    msdyn_flow_approvalresponse_response: answer,
    msdyn_flow_approvalresponse_comments: comment,
  }
  setOwner(response, 'ownerid', person, users)
  responses.push(response)
}
