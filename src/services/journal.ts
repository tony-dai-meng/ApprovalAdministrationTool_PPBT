import type { Action, Person } from './actions'
import type { Reference } from './dataverse'

/**
 * What an action has under way, saved as it happens, so that if the tool closes in the middle nothing is left behind
 * unnoticed: rows still assigned to the admin can be given back, and a batch cut short can be finished.
 */

/** A row assigned to the admin for an action and not yet given back. */
export interface BorrowedRow {
  url: string
  table: string
  id: string
  title: string
  owner: Reference
  borrowerId: string
  borrowedOn: string
}

export type ItemState = 'waiting' | 'started' | 'done' | 'failed'
export interface SavedItem { approvalId: string; requestId: string; label: string; response?: string; state: ItemState; result: string }

/** An action on several approvals, with everything needed to do the rest later. */
export interface SavedBatch {
  id: string
  url: string
  startedOn: string
  action: Action
  comment: string
  newApprover?: Person
  reminder?: Reminder
  items: SavedItem[]
}

/** A reminder's subject and message (templates with placeholders), and the name for [Sender]. */
export interface Reminder { subject: string; message: string; sender: string }

export interface JournalData { 'journal.rows': BorrowedRow[]; 'journal.batches': SavedBatch[] }

export interface JournalStore {
  getSettings(): Promise<Partial<JournalData>>
  setSetting<K extends keyof JournalData>(key: K, value: JournalData[K]): Promise<void>
}

export class Journal {
  private queue: Promise<unknown> = Promise.resolve()

  /** @param url The environment this journal is for; those of other environments are kept but never returned. */
  constructor(private readonly store: JournalStore, readonly url: string) {}

  rows(): Promise<BorrowedRow[]> { return this.read('journal.rows') }
  batches(): Promise<SavedBatch[]> { return this.read('journal.batches') }

  borrowed(row: Omit<BorrowedRow, 'url' | 'borrowedOn'>): Promise<void> {
    return this.change('journal.rows', (rows) =>
      [...rows.filter((saved) => saved.id !== row.id), { ...row, url: this.url, borrowedOn: new Date().toISOString() }])
  }

  returned(id: string): Promise<void> {
    return this.change('journal.rows', (rows) => rows.filter((saved) => saved.id !== id))
  }

  saveBatch(batch: SavedBatch): Promise<void> {
    return this.change('journal.batches', (batches) => [...batches.filter((saved) => saved.id !== batch.id), batch])
  }

  removeBatch(id: string): Promise<void> {
    return this.change('journal.batches', (batches) => batches.filter((saved) => saved.id !== id))
  }

  private async read<K extends keyof JournalData>(key: K): Promise<JournalData[K]> {
    await this.queue
    const saved = ((await this.store.getSettings())[key] ?? []) as { url: string }[]
    return saved.filter((item) => item.url === this.url) as JournalData[K]
  }

  /** Reads, changes and saves, one change at a time. Rejects if it could not be saved, so the action can stop. */
  private change<K extends keyof JournalData>(key: K, edit: (saved: JournalData[K]) => JournalData[K]): Promise<void> {
    const change = this.queue.then(async () => {
      const saved = (await this.store.getSettings())[key] ?? ([] as unknown as JournalData[K])
      await this.store.setSetting(key, edit(saved))
    })
    this.queue = change.catch(() => {})
    return change
  }
}

/** The items of a batch cut short still to do: not done, and (for a reminder) not perhaps sent already. */
export const unfinished = (batch: SavedBatch) =>
  batch.items.filter((item) => item.state !== 'done' && !(item.state === 'started' && batch.action === 'Remind'))
