import { type ReactNode, useCallback, useEffect, useRef, useState } from 'react'
import { type Action, type PendingRequest, type Person, whyNotReassignTo } from '../services/actions'
import { DEFAULT_MESSAGE, DEFAULT_SUBJECT, PLACEHOLDERS } from '../services/reminder'

/** Shows one window at a time; `open` resolves with what its content closes with (null if dismissed). */
export function useDialogs() {
  const [content, setContent] = useState<ReactNode>(null)
  const open = useCallback(<T,>(render: (close: (result: T | null) => void) => ReactNode) => new Promise<T | null>((resolve) => {
    setContent(render((result) => { setContent(null); resolve(result) }))
  }), [])
  return [content, open] as const
}

export type OpenDialog = ReturnType<typeof useDialogs>[1]

function Window({ title, onClose, children }: { title: string; onClose(): void; children: ReactNode }) {
  const dialog = useRef<HTMLDialogElement>(null)
  useEffect(() => { if (!dialog.current?.open) dialog.current?.showModal() }, [])
  return (
    <dialog ref={dialog} aria-label={title} onCancel={(event) => { event.preventDefault(); onClose() }}>
      <header>{title}<button aria-label="Close window" onClick={onClose}>✕</button></header>
      <div className="body">{children}</div>
    </dialog>
  )
}

export const MessageWindow = ({ title, text, yes, close }: { title: string; text: string; yes?: string; close(result: boolean | null): void }) => (
  <Window title={title} onClose={() => close(null)}>
    <p className="message">{text}</p>
    <div className="buttons">
      {yes && <button onClick={() => close(true)}>{yes}</button>}
      <button autoFocus onClick={() => close(null)}>{yes ? 'No' : 'OK'}</button>
    </div>
  </Window>
)

const requestLabel = (request: PendingRequest) => `${request.title}  —  ${request.approver.name}`

/** Which are ticked to start with: those that are the only request of their approval. With several, the admin chooses. */
const onlyRequests = (requests: PendingRequest[]) =>
  new Set(requests.filter((request) => requests.filter((other) => other.approvalId === request.approvalId).length === 1).map((request) => request.id))

function TickList({ items, ticked, onTicked }: { items: { id: string; label: string }[]; ticked: Set<string>; onTicked(ticked: Set<string>): void }) {
  return (
    <div className="list">
      {items.map(({ id, label }) => (
        <label key={id}>
          <input type="checkbox" checked={ticked.has(id)} onChange={(event) => {
            const next = new Set(ticked)
            if (event.target.checked) next.add(id)
            else next.delete(id)
            onTicked(next)
          }} />
          {label}
        </label>
      ))}
    </div>
  )
}

function Notes({ requests, skipped, environment }: { requests: PendingRequest[]; skipped: string[]; environment: string }) {
  const summaries = new Map(requests.filter((request) => request.responseSummary).map((request) => [request.title, request.responseSummary]))
  return (
    <>
      {[...summaries].map(([title, summary]) => <p className="note" key={title}>Everyone must respond to "{title}": {summary}.</p>)}
      {skipped.length > 0 && <p className="note">Skipped: {skipped.join('; ')}</p>}
      <p className="note">Environment: {environment}</p>
    </>
  )
}

interface RespondProps {
  title: string
  /** Approve and Reject send that answer, except where an approval has its own; Respond always asks which. */
  action: Extract<Action, 'Approve' | 'Reject' | 'Respond'>
  requests: PendingRequest[]
  skipped: string[]
  comment: string
  environment: string
  close(result: { comment: string; chosen: { request: PendingRequest; response: string }[] } | null): void
}

export function RespondWindow({ title, action, requests, skipped, comment: firstComment, environment, close }: RespondProps) {
  const asks = (request: PendingRequest) => action === 'Respond' || request.custom
  const [comment, setComment] = useState(firstComment)
  const [ticked, setTicked] = useState(() => onlyRequests(requests))
  const [answers, setAnswers] = useState<Record<string, string>>(() => Object.fromEntries(requests.map((request) =>
    [request.id, asks(request) ? request.choices.find((choice) => choice.toLowerCase() === action.toLowerCase()) ?? '' : action])))
  const chosen = requests.filter((request) => ticked.has(request.id)).map((request) => ({ request, response: answers[request.id] }))
  const ready = chosen.length > 0 && chosen.every(({ response }) => response)
  const picked = [...new Set(chosen.map(({ response }) => response))]
  const button = action !== 'Respond' ? action : !ready ? 'Respond' : picked.length === 1 ? picked[0] : 'Send responses'
  return (
    <Window title={title} onClose={() => close(null)}>
      <label className="title" htmlFor="comment">Comment</label>
      <textarea id="comment" rows={4} value={comment} onChange={(event) => setComment(event.target.value)} />
      <div className="title">{action} for</div>
      <TickList items={requests.map((request) => ({ id: request.id, label: requestLabel(request) }))} ticked={ticked} onTicked={setTicked} />
      {requests.some(asks) && <div className="title">{action === 'Respond' ? 'Response' : 'Response (custom responses)'}</div>}
      {requests.filter(asks).map((request) => (
        <label className="response" key={request.id}>
          <span>{requestLabel(request)}</span>
          <select value={answers[request.id]} onChange={(event) => setAnswers({ ...answers, [request.id]: event.target.value })}>
            <option value="" disabled>Pick a response</option>
            {request.choices.map((choice) => <option key={choice}>{choice}</option>)}
          </select>
        </label>
      ))}
      <p className="note">The response is sent from your own sign-in, in place of the approver's. It cannot be undone.</p>
      <Notes requests={requests} skipped={skipped} environment={environment} />
      <div className="buttons">
        <button disabled={!ready} onClick={() => close({ comment, chosen })}>{button}</button>
        <button onClick={() => close(null)}>Close</button>
      </div>
    </Window>
  )
}

interface CancelProps {
  title: string
  approvals: { approvalId: string; title: string }[]
  skipped: string[]
  environment: string
  close(result: { comment: string; ids: string[] } | null): void
}

export function CancelWindow({ title, approvals, skipped, environment, close }: CancelProps) {
  const [comment, setComment] = useState('')
  const [ticked, setTicked] = useState(() => new Set(approvals.map((approval) => approval.approvalId)))
  return (
    <Window title={title} onClose={() => close(null)}>
      <label className="title" htmlFor="comment">Comment</label>
      <textarea id="comment" rows={4} value={comment} onChange={(event) => setComment(event.target.value)} />
      <div className="title">Approvals to cancel</div>
      <TickList items={approvals.map((approval) => ({ id: approval.approvalId, label: approval.title }))} ticked={ticked} onTicked={setTicked} />
      <p className="note">Cancels for every approver and cannot be undone. Your comment is attached to the approval as admin_comment.txt.</p>
      <Notes requests={[]} skipped={skipped} environment={environment} />
      <div className="buttons">
        <button disabled={ticked.size === 0} onClick={() => close({ comment, ids: [...ticked] })}>Cancel approval</button>
        <button onClick={() => close(null)}>Close</button>
      </div>
    </Window>
  )
}

interface ReassignProps {
  title: string
  requests: PendingRequest[]
  people: Person[]
  skipped: string[]
  environment: string
  close(result: { comment: string; newApprover: Person; requests: PendingRequest[] } | null): void
}

export function ReassignWindow({ title, requests, people, skipped, environment, close }: ReassignProps) {
  const [comment, setComment] = useState('')
  const [search, setSearch] = useState('')
  const [personId, setPersonId] = useState('')
  const [ticked, setTicked] = useState(() => onlyRequests(requests))
  const chosen = requests.filter((request) => ticked.has(request.id))
  const person = people.find((item) => item.id === personId)
  const refused = (id: string) => chosen.length > 0 && chosen.every((request) => whyNotReassignTo(request, id)) ? whyNotReassignTo(chosen[0], id) : null
  const found = people.filter(({ name, email }) => `${name} ${email}`.toLowerCase().includes(search.trim().toLowerCase())).slice(0, 100)
  const severalApprovers = ticked.size < requests.length || onlyRequests(requests).size < requests.length
  return (
    <Window title={title} onClose={() => close(null)}>
      <label className="title" htmlFor="comment">Comment</label>
      <textarea id="comment" rows={4} value={comment} onChange={(event) => setComment(event.target.value)} />
      <label className="title" htmlFor="person">Reassign to</label>
      <input id="person" type="text" placeholder="Type a name or email" value={search} onChange={(event) => setSearch(event.target.value)} />
      <select aria-label="People" size={7} value={personId} onChange={(event) => setPersonId(event.target.value)}>
        {found.map(({ id, name, email }) => {
          const reason = refused(id)
          return <option key={id} value={id} disabled={reason !== null}>{name}  &lt;{email}&gt;{reason && ` (${reason})`}</option>
        })}
      </select>
      {severalApprovers && (
        <>
          <div className="title">Approvers to replace</div>
          <TickList items={requests.map((request) => ({ id: request.id, label: requestLabel(request) }))} ticked={ticked} onTicked={setTicked} />
        </>
      )}
      <Notes requests={requests} skipped={skipped} environment={environment} />
      <div className="buttons">
        <button disabled={!person || chosen.length === 0 || refused(person.id) !== null} onClick={() => close({ comment, newApprover: person!, requests: chosen })}>Reassign</button>
        <button onClick={() => close(null)}>Close</button>
      </div>
    </Window>
  )
}

interface RemindProps {
  title: string
  subject: string
  message: string
  requests: PendingRequest[]
  skipped: string[]
  environment: string
  fill(request: PendingRequest, template: string): string
  close(result: { subject: string; message: string; requests: PendingRequest[] } | null): void
}

export function RemindWindow({ title, subject: firstSubject, message: firstMessage, requests, skipped, environment, fill, close }: RemindProps) {
  const [subject, setSubject] = useState(firstSubject)
  const [message, setMessage] = useState(firstMessage)
  const [ticked, setTicked] = useState(() => new Set(requests.map((request) => request.id)))
  const lastBox = useRef<HTMLInputElement | HTMLTextAreaElement | null>(null)
  const messageBox = useRef<HTMLTextAreaElement>(null)
  const chosen = requests.filter((request) => ticked.has(request.id))

  function insert(placeholder: string) {
    const box = lastBox.current ?? messageBox.current!
    box.setRangeText(placeholder, box.selectionStart ?? 0, box.selectionEnd ?? 0, 'end')
    if (box === messageBox.current) setMessage(box.value)
    else setSubject(box.value)
    box.focus()
  }

  return (
    <Window title={title} onClose={() => close(null)}>
      <label className="title" htmlFor="subject">Subject</label>
      <input id="subject" type="text" value={subject} onFocus={(event) => { lastBox.current = event.target }} onChange={(event) => setSubject(event.target.value)} />
      <label className="title" htmlFor="message">Message</label>
      <textarea id="message" rows={8} ref={messageBox} value={message} onFocus={(event) => { lastBox.current = event.target }} onChange={(event) => setMessage(event.target.value)} />
      <div className="insert">
        Insert:
        {PLACEHOLDERS.map((placeholder) => <button key={placeholder} onClick={() => insert(placeholder)}>{placeholder}</button>)}
        <button className="link" onClick={() => { setSubject(DEFAULT_SUBJECT); setMessage(DEFAULT_MESSAGE) }}>Reset to the tool's default wording</button>
      </div>
      <p className="note">Placeholders in square brackets are filled in for each approver. [Link] opens the approvals they have received.</p>
      <div className="title">Preview</div>
      <pre className="email">{chosen.length === 0 ? '(Tick an approver to see the preview.)' : `Subject: ${fill(chosen[0], subject)}\n\n${fill(chosen[0], message)}`}</pre>
      <div className="title">Remind</div>
      <TickList items={requests.map((request) => ({ id: request.id, label: requestLabel(request) }))} ticked={ticked} onTicked={setTicked} />
      <p className="note">Opens an email draft for each approver in Outlook on the web. Nothing is sent until you press Send there, and nothing in the approval changes.</p>
      <Notes requests={requests} skipped={skipped} environment={environment} />
      <div className="buttons">
        <button disabled={chosen.length === 0 || !subject.trim() || !message.trim()} onClick={() => close({ subject: subject.trim(), message: message.trim(), requests: chosen })}>
          {chosen.length > 1 ? `Open ${chosen.length} drafts` : 'Open draft'}
        </button>
        <button onClick={() => close(null)}>Close</button>
      </div>
    </Window>
  )
}
