import type { Host, Settings } from '../host'
import type { TeamsApprovals } from '../services/actions'
import type { FakeDataverse } from './fakeDataverse'
import { addResponse, sampleDataverse } from './sampleData'

/**
 * Stands in for Power Platform ToolBox with made-up data. In the browser (npm run dev), the address can say what to show:
 * ?teams (with the actions that need a Teams sign-in working), ?dark, ?notadmin.
 */
export function fakeHost(options = new URLSearchParams(location.search), dataverse = sampleDataverse({ administrator: !options.has('notadmin') })): Host {
  const settings: Partial<Settings> = {}
  return {
    dataverse,
    teams: options.has('teams') ? fakeTeams(dataverse) : null,
    connection: async () => ({ name: 'Sample data', environment: 'Dev' }),
    openLink: async (url) => { window.open(url, '_blank', 'noopener') },
    theme: async () => (options.has('dark') ? 'dark' : 'light'),
    onChange: () => () => {},
    getSettings: async () => settings,
    setSetting: async (key, value) => { settings[key] = value },
  }
}

/** Does to the fake Dataverse what the Teams Approvals API does to the real one, with its rule that only a row's owner can act on it. */
export function fakeTeams(dataverse: FakeDataverse): TeamsApprovals & { calls: { path: string; body?: unknown }[] } {
  const user = { id: 'admin', name: 'Avery Admin', email: 'admin@example.com' }
  const calls: { path: string; body?: unknown }[] = []
  return {
    user,
    calls,
    async send(_method, path, body) {
      calls.push({ path, body })
      const { tables } = dataverse
      const data = body as { ApprovalId: string; Properties: { Response: string } } | undefined
      const approvalId = data?.ApprovalId ?? /cancelApproval\/([^?]+)/.exec(path)![1]
      const approval = tables.msdyn_flow_approval.find((row) => row.msdyn_flow_approvalid === approvalId)!
      const step = approval.msdyn_flow_approval_currentstepnumber as number
      const request = tables.msdyn_flow_approvalrequest.find((row) => row._msdyn_flow_approvalrequest_approval_value === approvalId
        && row.msdyn_flow_approvalrequest_stepnumber === step && row._ownerid_value === user.id)
      if (path.startsWith('/api/cancelApproval') ? approval._ownerid_value !== user.id : !request) throw new Error('The Teams Approvals API refused it (403): you do not own it.')
      if (path === '/api/reassignApproval') return
      if (path === '/api/UpdateApproval') addResponse(tables.msdyn_flow_approvalresponse, tables.systemuser, approvalId, step, user.id, data!.Properties.Response)
      const cancelled = path.startsWith('/api/cancelApproval')
      approval.statecode = 1
      approval.statuscode = cancelled ? 192350006 : 192350004
      approval['statuscode@OData.Community.Display.V1.FormattedValue'] = cancelled ? 'Canceled' : 'Completed'
    },
  }
}
