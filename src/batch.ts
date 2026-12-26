import { type Batch, type BatchItem, type TeamsApprovals, act, precheck } from './services/actions'
import { type DataverseApi, messageOf } from './services/dataverse'

/** What running a batch shows along the way. */
export interface BatchUi {
  progress(text: string): void
  tell(title: string, text: string): Promise<unknown>
  /** Asks yes or no. */
  ask(title: string, text: string, yes: string): Promise<boolean>
}

/** The window title and the words for doing it ("Approving") and having done it ("approved"). */
export function words({ action, newApprover, items }: Batch): { title: string; doing: string; done: string } {
  if (action === 'Reassign') return { title: 'Reassign', doing: 'Reassigning', done: `reassigned to ${newApprover?.name}` }
  if (action === 'Cancel') return { title: 'Cancel approval', doing: 'Cancelling', done: 'cancelled' }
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
 * a time, says what happened, and offers to try the failed ones again (checked again first).
 */
export async function runBatch(api: DataverseApi, teams: TeamsApprovals, environmentId: string, batch: Batch, ui: BatchUi): Promise<void> {
  const { title, doing, done } = words(batch)
  let items = batch.items
  while (items.length > 0) {
    const cannot: string[] = []
    const ready: BatchItem[] = []
    for (const [index, item] of items.entries()) {
      ui.progress(`Checking ${index + 1} of ${items.length}: ${item.label}`)
      const problem = await precheck(api, batch, item, teams.user)
      if (problem) cannot.push(`${item.label}: ${problem}`)
      else ready.push(item)
    }
    if (cannot.length > 0) {
      const text = refusal(done, cannot, ready.length)
      if (ready.length === 0) return void (await ui.tell(title, text))
      if (!(await ui.ask(title, text, 'Go ahead'))) return
    }

    const failed: { item: BatchItem; reason: string }[] = []
    const warnings: string[] = []
    for (const [index, item] of ready.entries()) {
      ui.progress(`${doing} ${index + 1} of ${ready.length}: ${item.label}`)
      try {
        const warning = await act(api, teams, batch, item, environmentId)
        if (warning) warnings.push(`${item.label}: ${warning}`)
      } catch (error) {
        failed.push({ item, reason: messageOf(error) })
      }
    }

    const text = [`${ready.length - failed.length} of ${ready.length} ${done}.`]
    if (failed.length > 0) text.push(`Not ${done}:`, ...failed.map(({ item, reason }) => `${item.label}: ${reason}`))
    if (warnings.length > 0) text.push('Warnings:', ...warnings)
    if (failed.length === 0) return void (await ui.tell(title, text.join('\n\n')))
    text.push(`Try the ${failed.length === 1 ? 'one' : failed.length} not ${done} again? ${failed.length === 1 ? 'It is' : 'Each is'} checked again first.`)
    if (!(await ui.ask(title, text.join('\n\n'), 'Try again'))) return
    items = failed.map(({ item }) => item)
  }
}
