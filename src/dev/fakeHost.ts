import type { Host, Settings } from '../host'
import { type Account, APPROVALS, SignInError } from '../services/signIn'
import type { FakeDataverse } from './fakeDataverse'
import { addResponse, sampleDataverse } from './sampleData'

/**
 * Stands in for Power Platform ToolBox with made-up data. In the browser (npm run dev), the address can say what to show:
 * ?signedin (already signed in to Microsoft), ?blocked (Entra refuses the Teams sign-in), ?leftover (an action was cut
 * short), ?dark, ?notadmin.
 */
export function fakeHost(options = new URLSearchParams(location.search), dataverse = sampleDataverse({ administrator: !options.has('notadmin') })) {
  const settings: Partial<Settings> = {}
  const accounts: Record<string, FakeAccount> = {}
  if (options.has('leftover')) addLeftovers(settings, dataverse)
  const host: Host = {
    dataverse,
    connection: async () => ({ name: 'Sample data', environment: 'Dev', url: 'https://sample.example.com' }),
    account: (_tenantId, clientId) => accounts[clientId] ??= new FakeAccount(dataverse, options.has('signedin'), options.has('blocked') && clientId === ''),
    copy: async () => {},
    openLink: async (url) => { window.open(url, '_blank', 'noopener') },
    theme: async () => (options.has('dark') ? 'dark' : 'light'),
    onChange: () => () => {},
    getSettings: async () => structuredClone(settings),
    setSetting: async (key, value) => { settings[key] = structuredClone(value) },
  }
  return Object.assign(host, { accounts })
}

/**
 * A Microsoft account whose calls do to the fake Dataverse what the Teams Approvals API does to the real one, with its
 * rule that only a row's owner can act on it. Emails sent through "Graph" are kept.
 */
export class FakeAccount implements Account {
  user = { objectId: 'entra-admin', userName: 'admin@example.com' }
  calls: { method: string; path: string; body?: unknown }[] = []
  emails: { subject: string; body: { content: string }; toRecipients: { emailAddress: { address: string } }[] }[] = []
  /** How long the person takes to enter the code. */
  static signInTime = 4000

  constructor(private readonly dataverse: FakeDataverse, private signedIn = true, private readonly blocked = false) {}

  canCall = async () => this.signedIn

  async signIn() {
    if (this.blocked) throw new SignInError('AADSTS65002: Consent between first party application and first party resource must be configured via preauthorization.')
    const done = new Promise<void>((resolve) => { setTimeout(resolve, FakeAccount.signInTime) }).then(() => { this.signedIn = true })
    return { code: 'SAMPLE123', url: 'https://login.microsoft.com/device', done, cancel: () => {} }
  }

  async call(resource: string, method: string, path: string, body?: unknown): Promise<Response> {
    this.calls.push({ method, path, body })
    const reply = (status: number, content: unknown = {}) => new Response(status === 202 ? null : JSON.stringify(content), { status })
    if (resource === APPROVALS) return this.approvals(path, body as ApprovalsBody | undefined) ? reply(200) : reply(403, 'You do not own it.')
    if (path.endsWith('/photos/96x96/$value')) return reply(404)
    if (path === '/v1.0/me/sendMail') {
      this.emails.push((body as { message: FakeAccount['emails'][number] }).message)
      return reply(202)
    }
    const objectId = /^\/v1\.0\/users\/([^?]+)/.exec(path)![1]
    return reply(200, { mail: this.dataverse.tables.systemuser.find((row) => row.azureactivedirectoryobjectid === objectId)?.internalemailaddress })
  }

  private approvals(path: string, body?: ApprovalsBody): boolean {
    const { tables } = this.dataverse
    const cancelling = path.startsWith('/api/cancelApproval')
    const approvalId = body?.ApprovalId ?? /cancelApproval\/([^?]+)/.exec(path)![1]
    const approval = tables.msdyn_flow_approval.find((row) => row.msdyn_flow_approvalid === approvalId)!
    const step = approval.msdyn_flow_approval_currentstepnumber as number
    const ownsRequest = tables.msdyn_flow_approvalrequest.some((row) => row._msdyn_flow_approvalrequest_approval_value === approvalId
      && row.msdyn_flow_approvalrequest_stepnumber === step && row._ownerid_value === 'admin')
    if (cancelling ? approval._ownerid_value !== 'admin' : !ownsRequest) return false
    if (path === '/api/reassignApproval') return true
    if (!cancelling) addResponse(tables.msdyn_flow_approvalresponse, tables.systemuser, approvalId, step, 'admin', body!.Properties.Response, body!.Properties.Comments)
    approval.statecode = 1
    approval.statuscode = cancelling ? 192350006 : 192350004
    approval['statuscode@OData.Community.Display.V1.FormattedValue'] = cancelling ? 'Canceled' : 'Completed'
    return true
  }
}

interface ApprovalsBody { ApprovalId: string; Properties: { Response: string; Comments: string } }

/** As if the tool had closed while approving the second of two approvals, with its request still assigned to the admin. */
function addLeftovers(settings: Partial<Settings>, dataverse: FakeDataverse) {
  const url = 'https://sample.example.com'
  const startedOn = new Date(Date.now() - 3_600_000).toISOString()
  void dataverse.update('msdyn_flow_approvalrequest', 'a2-0-sam', { 'ownerid@odata.bind': '/systemusers(admin)' })
  const sam = { id: 'sam', name: 'Sam Example', type: 'systemuser' }
  settings['journal.rows'] = [{ url, table: 'msdyn_flow_approvalrequest', id: 'a2-0-sam', title: 'New laptop for Ben', owner: sam, borrowerId: 'admin', borrowedOn: startedOn }]
  settings['journal.batches'] = [{
    id: '1', url, startedOn, action: 'Approve', comment: 'Approved by an administrator.',
    items: [
      { approvalId: 'a6', requestId: 'a6-0-cleo', label: 'Travel request: Oslo (Cleo Demo)', response: 'Approve', state: 'done', result: '' },
      { approvalId: 'a2', requestId: 'a2-0-sam', label: 'New laptop for Ben (Sam Example)', response: 'Approve', state: 'started', result: '' },
      { approvalId: 'a1', requestId: 'a1-1-ana', label: 'Q3 budget increase (Ana Sample)', response: 'Approve', state: 'waiting', result: '' },
    ],
  }]
}
