import {
  type ActingContext, type Batch, type BatchItem, type PendingRequest, act, getOpenApprovals, getPendingRequests, precheck,
} from './services/actions'
import { type DataverseApi, messageOf } from './services/dataverse'
import { type ItemState, type SavedBatch, unfinished } from './services/journal'

/** What running a batch shows along the way. */
export interface BatchUi {
  progress(text: string): void
  tell(title: string, text: string): Promise<unknown>
  /** Asks yes or no. */
  ask(title: string, text: string, yes: string): Promise<boolean>
}

type Wording = Pick<Batch, 'action' | 'newApprover'> & { items: { response?: string }[] }

/** The window title and the words for doing it ("Approving") and having done it ("approved"). */
export function words({ action, newApprover, items }: Wording): { title: string; doing: string; done: string } {
  if (action === 'Reassign') return { title: 'Reassign', doing: 'Reassigning', done: `reassigned to ${newApprover?.name}` }
  if (action === 'Cancel') return { title: 'Cancel approval', doing: 'Cancelling', done: 'cancelled' }
  if (action === 'Remind') return { title: 'Remind', doing: 'Reminding', done: 'reminded' }
  if (action === 'Respond' || items.some((item) => item.response !== action)) return { title: action === 'Respond' ? 'Action' : action, doing: 'Responding', done: 'answered' }
  return action === 'Approve' ? { title: 'Approve', doing: 'Approving', done: 'approved' } : { title: 'Reject', doing: 'Rejecting', done: 'rejected' }
}

export function refusal(done: string, cannot: string[], can: number): string {
  const heading = can > 0 ? `${cannot.length} of ${cannot.length + can} can't be:` : cannot.length === 1 ? "It can't be:" : 'None of them can be:'
  const question = can > 0 ? [`Go ahead with the other ${can === 1 ? 'one' : can}?`] : []
  return [`Nothing has been ${done} yet. ${heading}`, ...cannot, ...question].join('\n\n')
}

/**
 * Checks every item before changing anything, and asks whether to go ahead if some cannot be done. Then does them one at
 * a time, says what happened, and offers to try the failed ones again (checked again first). The batch is in the journal
 * while it runs, so one cut short can be finished later.
 *
 * @param refused Ones already found unable to be done, shown with the others.
 */
export async function runBatch(on: ActingContext, batch: Batch, ui: BatchUi, refused: string[] = []): Promise<void> {
  const { title, doing, done } = words(batch)
  let items = batch.items
  let cannot = [...refused]
  do {
    const ready: BatchItem[] = []
    for (const [index, item] of items.entries()) {
      ui.progress(`Checking ${index + 1} of ${items.length}: ${item.label}`)
      const problem = await precheck(on.api, batch, item, on.teams.user)
      if (problem) cannot.push(`${item.label}: ${problem}`)
      else ready.push(item)
    }
    if (cannot.length > 0) {
      const text = refusal(done, cannot, ready.length)
      if (ready.length === 0) {
        if (batch.savedId) await on.journal.removeBatch(batch.savedId)
        return void (await ui.tell(title, text))
      }
      if (!(await ui.ask(title, text, 'Go ahead'))) return
    }
    cannot = []

    const saved = toSaved(batch, ready, on.journal.url)
    const mark = (index: number, state: ItemState, result = '') => {
      Object.assign(saved.items[index], { state, result })
      return on.journal.saveBatch(saved)
    }
    await on.journal.saveBatch(saved)
    for (const [index, item] of ready.entries()) {
      ui.progress(`${doing} ${index + 1} of ${ready.length}: ${item.label}`)
      await mark(index, 'started')
      let result: [ItemState, string]
      try {
        result = ['done', await act(on, batch, item)]
      } catch (error) {
        result = ['failed', messageOf(error)]
      }
      console.info(`${title}: ${item.label}: ${result[0] === 'done' ? '' : 'not '}${done}${result[1] && ` (${result[1]})`}`)
      await mark(index, ...result)
    }
    await on.journal.removeBatch(saved.id)

    const failed = ready.filter((_, index) => saved.items[index].state === 'failed')
    const outcomes = (state: ItemState) => saved.items.filter((item) => item.state === state && item.result).map((item) => `${item.label}: ${item.result}`)
    const warnings = outcomes('done')
    const text = [`${ready.length - failed.length} of ${ready.length} ${done}.`]
    if (failed.length > 0) text.push(`Not ${done}:`, ...outcomes('failed'))
    if (warnings.length > 0) text.push('Warnings:', ...warnings)
    if (failed.length === 0) return void (await ui.tell(title, text.join('\n\n')))
    text.push(`Try the ${failed.length === 1 ? 'one' : failed.length} not ${done} again? ${failed.length === 1 ? 'It is' : 'Each is'} checked again first.`)
    if (!(await ui.ask(title, text.join('\n\n'), 'Try again'))) return
    items = failed
  } while (items.length > 0)
}

function toSaved({ savedId, action, comment, newApprover, reminder }: Batch, items: BatchItem[], url: string): SavedBatch {
  return {
    id: savedId ?? `${Date.now()}-${Math.random()}`, url, startedOn: new Date().toISOString(), action, comment, newApprover, reminder,
    items: items.map(({ target, label, response }) => ({
      approvalId: target.approvalId, requestId: 'approver' in target ? target.id : '', label, response, state: 'waiting', result: '',
    })),
  }
}

// ---------------------------------------------------------------- a batch cut short

/** What a batch cut short had done, and the question whether to do the rest. */
export function unfinishedText(batch: SavedBatch): string {
  const { title, done } = words(batch)
  const rest = unfinished(batch).length
  const line = ({ label, state, result }: SavedBatch['items'][number]) => {
    if (state === 'done') return `✓ ${label}: ${done}`
    if (state === 'failed') return `✗ ${label}: failed (${result})`
    if (state === 'waiting') return `• ${label}: not started`
    return `? ${label}: under way when it stopped, so it may have ${batch.action === 'Remind' ? 'been sent and is not sent again' : 'gone through'}`
  }
  const { length } = batch.items
  return [
    `An action did not finish (the tool may have closed in the middle): ${title} on ${length} approval${length === 1 ? '' : 's'}, `
      + `started ${new Date(batch.startedOn).toLocaleString()}.`,
    [...batch.items.slice(0, 15).map(line), ...(length > 15 ? [`• and ${length - 15} more`] : [])].join('\n'),
    rest === 0 ? 'There is nothing left in it to try again.'
      : `Try the ${rest === 1 ? 'one' : rest} not done again? Each is checked first, so one that went through after all is not done twice.`,
  ].join('\n\n')
}

/** What is left of a batch cut short, looked up afresh, and why the others cannot be done any more. */
export async function resume(api: DataverseApi, saved: SavedBatch): Promise<{ batch: Batch; refused: string[] }> {
  const rest = unfinished(saved)
  const ids = rest.map((item) => item.approvalId)
  const cancels = saved.action === 'Cancel'
  const targets = cancels ? await getOpenApprovals(api, ids) : await getPendingRequests(api, ids)
  const items: BatchItem[] = []
  const refused: string[] = []
  for (const item of rest) {
    const target = targets.find((found) => (cancels ? found.approvalId === item.approvalId : (found as PendingRequest).id === item.requestId))
    if (target) items.push({ target, label: item.label, response: item.response })
    else refused.push(`${item.label}: ${cancels ? 'it has already finished.' : 'it is no longer waiting on that approver (done, or answered or reassigned by someone else).'}`)
  }
  const { action, comment, newApprover, reminder } = saved
  return { batch: { savedId: saved.id, action, comment, newApprover, reminder, items }, refused }
}
