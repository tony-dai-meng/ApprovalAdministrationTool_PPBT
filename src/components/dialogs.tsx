import { Fragment, type ReactNode, useCallback, useEffect, useRef, useState } from 'react'
import { type Action, type PendingRequest, type Person, whyNotReassignTo } from '../services/actions'
import type { Host } from '../host'
import type { SignInCode } from '../services/signIn'
import { DEFAULT_MESSAGE, DEFAULT_SUBJECT, PLACEHOLDERS } from '../services/reminder'

/** Shows one window at a time; `open` resolves with what its content closes with (null if dismissed). `dismiss` closes it. */
export function useDialogs() {
  const [content, setContent] = useState<ReactNode>(null)
  const current = useRef<() => void>(() => {})
  const dismiss = useCallback(() => current.current(), [])
  const open = useCallback(<T,>(render: (close: (result: T | null) => void) => ReactNode) => {
    dismiss()
    return new Promise<T | null>((resolve) => {
      let closed = false
      const close = (result: T | null) => {
        if (closed) return
        closed = true
        current.current = () => {}
        setContent(null)
        resolve(result)
      }
      current.current = () => close(null)
      setContent(<Fragment key={Math.random()}>{render(close)}</Fragment>)
    })
  }, [dismiss])
  return [content, open, dismiss] as const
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

/** Asks the person to enter a code on Microsoft's page, and waits until they have. Closes with true, or what went wrong. */
export function SignInWindow({ title, code, host, close }: { title: string; code: SignInCode; host: Host; close(result: true | Error | null): void }) {
  const finish = useRef(close)
  const [copied, setCopied] = useState(false)
  useEffect(() => {
    code.done.then(() => finish.current(true), (error: Error) => finish.current(error))
    return code.cancel
  }, [code])
  return (
    <Window title={`${title}: sign in to Microsoft`} onClose={() => close(null)}>
      <p className="message">This needs one more sign-in, because your Dataverse connection only works for Dataverse. Use your own account, in this environment's tenant.</p>
      <div className="title">1. Copy this code</div>
      <div className="code-row">
        <output aria-label="Sign-in code">{code.code}</output>
        <button onClick={() => void host.copy(code.code).then(() => setCopied(true))}>{copied ? 'Copied' : 'Copy'}</button>
      </div>
      <div className="title">2. Enter it on Microsoft's page</div>
      <div><button className="plain" onClick={() => void host.openLink(code.url)}>Open {code.url.replace('https://', '')}</button></div>
      <p className="note">Microsoft's page names the app you are signing in to: Microsoft Teams, unless you use your own app registration. Only enter a
        code you asked for yourself. The sign-in is forgotten when you close this tool.</p>
      <p className="note" role="status">Waiting for you to sign in...</p>
      <div className="buttons"><button onClick={() => close(null)}>Cancel</button></div>
    </Window>
  )
}

/** Asks for an app registration's client ID; empty goes back to Microsoft's Teams sign-in. */
export function ClientIdWindow({ clientId, problem, close }: { clientId: string; problem: string; close(result: string | null): void }) {
  const [value, setValue] = useState(clientId)
  const valid = value.trim() === '' ? clientId !== '' : /^[0-9a-f]{8}(-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i.test(value.trim())
  return (
    <Window title="Microsoft sign-in" onClose={() => close(null)}>
      <p className="message problem">{problem}</p>
      <p className="note">In an Entra ID app registration in your tenant:</p>
      <ol>
        <li>Authentication: set "Allow public client flows" to Yes.</li>
        <li>API permissions: add the Approvals API's delegated permission, and Microsoft Graph's Mail.Send and User.ReadBasic.All for reminders. Grant admin consent if required.</li>
      </ol>
      <label className="title" htmlFor="client-id">Application (client) ID</label>
      <input id="client-id" type="text" value={value} onChange={(event) => setValue(event.target.value)} />
      <p className="note">If your organisation blocks signing in with a code, your own app registration will not help: ask your Entra administrator.
        {clientId && " Leave this empty to go back to Microsoft's Teams sign-in."}</p>
      <div className="buttons">
        <button disabled={!valid} onClick={() => close(value.trim())}>OK</button>
        <button onClick={() => close(null)}>Cancel</button>
      </div>
    </Window>
  )
}

/** Asks whether to finish a batch cut short: yes, no (forget it) or later. */
export const UnfinishedWindow = ({ title, text, canRetry, close }: { title: string; text: string; canRetry: boolean; close(result: 'retry' | 'forget' | null): void }) => (
  <Window title={title} onClose={() => close(null)}>
    <p className="message">{text}</p>
    <div className="buttons">
      {canRetry && <button onClick={() => close('retry')}>Try again</button>}
      <button onClick={() => close('forget')}>{canRetry ? 'Forget it' : 'OK'}</button>
      {canRetry && <button autoFocus onClick={() => close(null)}>Ask me next time</button>}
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
  /** Why none of the ticked requests can go to someone, or null if at least one can. */
  const refused = (id: string) => {
    const reasons = new Set(chosen.map((request) => whyNotReassignTo(request, id)))
    return reasons.size === 0 || reasons.has(null) ? null : reasons.size === 1 ? [...reasons][0] : 'already in these approvals'
  }
  const leftOut = person ? [...new Set(chosen.filter((request) => whyNotReassignTo(request, person.id)).map((request) => request.title))] : []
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
      {found.length === 0 && <p className="note">No one in this environment matches "{search.trim()}".</p>}
      {person && refused(person.id) && <p className="note">{person.name} is {refused(person.id)}. Pick someone else.</p>}
      {person && !refused(person.id) && leftOut.length > 0 && <p className="note">Will not be reassigned ({person.name} is already in them): {leftOut.join(', ')}.</p>}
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
  /** `send`: email them now, rather than open drafts to send by hand. */
  close(result: { subject: string; message: string; requests: PendingRequest[]; send: boolean } | null): void
}

export function RemindWindow({ title, subject: firstSubject, message: firstMessage, requests, skipped, environment, fill, close }: RemindProps) {
  const [subject, setSubject] = useState(firstSubject)
  const [message, setMessage] = useState(firstMessage)
  const [ticked, setTicked] = useState(() => new Set(requests.map((request) => request.id)))
  const lastBox = useRef<HTMLInputElement | HTMLTextAreaElement | null>(null)
  const messageBox = useRef<HTMLTextAreaElement>(null)
  const chosen = requests.filter((request) => ticked.has(request.id))
  const ready = chosen.length > 0 && subject.trim() !== '' && message.trim() !== ''
  const finish = (send: boolean) => close({ subject: subject.trim(), message: message.trim(), requests: chosen, send })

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
      <p className="note">Each approver gets an email from your mailbox. Nothing in the approval changes. Or open drafts in Outlook on the web, to check and send yourself.</p>
      <Notes requests={requests} skipped={skipped} environment={environment} />
      <div className="buttons">
        <button disabled={!ready} onClick={() => finish(true)}>{chosen.length > 1 ? `Send ${chosen.length} reminders` : 'Send reminder'}</button>
        <button disabled={!ready} onClick={() => finish(false)}>{chosen.length > 1 ? 'Open drafts' : 'Open draft'}</button>
        <button onClick={() => close(null)}>Close</button>
      </div>
    </Window>
  )
}
