export const APPROVAL = 'msdyn_flow_approval'
export const REQUEST = 'msdyn_flow_approvalrequest'
export const RESPONSE = 'msdyn_flow_approvalresponse'

export const TITLE = 'msdyn_flow_approval_title'
export const MODEL_TYPE = 'msdyn_flow_approval_modeltype'
export const CURRENT_STEP = 'msdyn_flow_approval_currentstepnumber'
export const DETAILS = 'msdyn_flow_approval_details'

/** Calculated: who the approval is waiting on (owners of its active requests). */
export const CURRENTLY_WITH = 'currentlywith'

/** The columns shown, in order. Those the environment does not have are left out. */
export const COLUMNS = [
  TITLE,
  'ownerid',
  CURRENTLY_WITH,
  'msdyn_flow_approval_allowcancel',
  'msdyn_flow_approval_allowreassign',
  MODEL_TYPE,
  'msdyn_flow_approval_itemlink',
  'msdyn_flow_approval_itemlinkdescription',
  'msdyn_flow_approval_requesttype',
  'msdyn_flow_approval_priority',
  'msdyn_flow_approval_sendemail',
  'msdyn_flow_approval_source',
  'currentstage',
  'statuscode',
  'msdyn_flow_approval_result',
]

/** Columns whose stored value (an ID, a choice's number, a table name) is not readable: they get a switch to show it. */
export const SWITCHABLE = new Set([
  'ownerid', CURRENTLY_WITH, MODEL_TYPE, 'msdyn_flow_approval_requesttype', 'msdyn_flow_approval_priority', 'currentstage', 'statuscode',
])

export const LOOKUPS = new Set(['ownerid', 'currentstage'])

/** Microsoft does not document these values; the names are inferred from the approval types a flow offers. */
export const MODEL_TYPE_NAMES: Record<string, string> = {
  msdyn_flow_basicapprovalmodel: 'Approve/Reject – First to respond',
  msdyn_flow_awaitallapprovalmodel: 'Approve/Reject – Everyone must approve',
  msdyn_flow_actionapprovalmodel: 'Custom responses – Wait for one response',
  msdyn_flow_awaitallactionapprovalmodel: 'Custom responses – Wait for all responses',
  msdyn_flow_sequentialapprovalmodel: 'Sequential approval',
}

export const CUSTOM_WAIT_FOR_ALL = 'msdyn_flow_awaitallactionapprovalmodel'
export const isEveryoneMustApprove = (modelType: string) => modelType.toLowerCase() === 'msdyn_flow_awaitallapprovalmodel'
export const isCustomWaitForAll = (modelType: string) => modelType.toLowerCase() === CUSTOM_WAIT_FOR_ALL
export const waitsForEveryone = (modelType: string) => isEveryoneMustApprove(modelType) || isCustomWaitForAll(modelType)
export const hasCustomResponses = (modelType: string) => isCustomWaitForAll(modelType) || modelType.toLowerCase() === 'msdyn_flow_actionapprovalmodel'

/** Completed, Expired, Canceled, Abandoned: there is nothing left to act on. */
export const FINISHED_STATUSES = new Set(['192350004', '192350005', '192350006', '192350007'])
