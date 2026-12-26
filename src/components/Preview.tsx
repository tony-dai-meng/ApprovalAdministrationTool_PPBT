import { type CSSProperties, Fragment, useEffect, useId, useState } from 'react'
import Markdown from 'react-markdown'
import remarkGfm from 'remark-gfm'
import type { Approval } from '../services/approvals'
import { CURRENTLY_WITH } from '../services/columns'
import { type DataverseApi, messageOf } from '../services/dataverse'
import { type ProfilePhotos, imageSource } from '../services/microsoft'
import { type ApprovalFlow, type FlowPerson, everyone, initials, loadFlow } from '../services/flow'

interface Props { approval: Approval | null; dataverse: DataverseApi; photos: ProfilePhotos | null; onOpenLink(url: string): void }

/** An approval's title, who it goes to, and its details. The details are Markdown; HTML in them is shown as text. */
export function Preview({ approval, dataverse, photos, onOpenLink }: Props) {
  if (!approval) return <div className="preview"><p className="empty">Select an approval to see its details.</p></div>
  const shown = (column: string) => approval.cells[column]?.shown
  const subtitle = [shown('ownerid') && `Requested by ${shown('ownerid')}`, shown('statuscode'), shown(CURRENTLY_WITH) && `With ${shown(CURRENTLY_WITH)}`]
  return (
    <div className="preview">
      <h1>{approval.title}</h1>
      <p className="meta">{subtitle.filter(Boolean).join('  ·  ')}</p>
      <Flow approval={approval} dataverse={dataverse} photos={photos} />
      <hr />
      {approval.details.trim() ? (
        <Markdown remarkPlugins={[remarkGfm]} components={{
          a: ({ href, children }) => (/^https?:/i.test(href ?? '')
            ? <a href={href} title={href} onClick={(event) => { event.preventDefault(); onOpenLink(href!) }}>{children}</a>
            : <>{children}</>),
        }}>{approval.details}</Markdown>
      ) : <p className="empty">This approval has no details.</p>}
    </div>
  )
}

/** Left to right: who requested it, then each step with who it went to and how they answered. */
function Flow({ approval, dataverse, photos }: Pick<Props, 'dataverse' | 'photos'> & { approval: Approval }) {
  const [microsoftPhotos, setMicrosoftPhotos] = useState<Record<string, string>>({})
  const [loaded, setLoaded] = useState<{ approval: Approval; flow?: ApprovalFlow; error?: string } | null>(null)
  useEffect(() => {
    let wanted = true
    loadFlow(dataverse, approval.id).then((flow) => ({ flow }), (error) => ({ error: messageOf(error) }))
      .then((result) => { if (wanted) setLoaded({ approval, ...result }) })
    return () => { wanted = false }
  }, [approval, dataverse])

  // Microsoft 365 photos come in once someone has signed in; until then, those in Dataverse or initials.
  const flow = loaded?.flow
  useEffect(() => {
    if (!flow || !photos) return
    let wanted = true
    const ids = [...new Set(everyone(flow).map((person) => person.objectId).filter(Boolean))]
    void Promise.all(ids.map(async (id) => [id, await photos.find(id)])).then((found) => { if (wanted) setMicrosoftPhotos(Object.fromEntries(found)) })
    return () => { wanted = false }
  }, [flow, photos])

  if (loaded?.approval !== approval) return <div className="flow" />
  if (!loaded.flow) return <p className="empty">Could not load who this approval went to: {loaded.error}</p>
  const { requester, steps, currentStep } = loaded.flow
  return (
    <div className="flow">
      {requester && <Stage heading="Requested by" people={[requester]} photos={microsoftPhotos} />}
      {steps.map((step, index) => (
        <Fragment key={step.number}>
          {(requester || index > 0) && <div className={currentStep !== null && step.number > currentStep ? 'line later' : 'line'} />}
          <Stage heading={steps.length > 1 ? `Step ${step.number + 1}` : 'Approvers'} people={step.people} photos={microsoftPhotos} />
        </Fragment>
      ))}
    </div>
  )
}

const Stage = ({ heading, people, photos }: { heading: string; people: FlowPerson[]; photos: Record<string, string> }) => (
  <div className="stage">
    <div className="heading">{heading}</div>
    {people.map((person) => (
      <Fragment key={person.id}>
        {[...person.reassignedFrom, person].map((holder, index) => (
          <Fragment key={index}>
            {index > 0 && <div className="down" />}
            <Person person={holder} photo={photos[holder.objectId] || (holder.photo && imageSource(holder.photo))} isFirst={index === 0} />
          </Fragment>
        ))}
      </Fragment>
    ))}
  </div>
)

/** @param isFirst Whether nobody is stacked above them, so they keep the space that lines circles up across steps. */
const Person = ({ person, photo, isFirst }: { person: FlowPerson; photo: string; isFirst: boolean }) => (
  <div className={`person ${person.state}`}>
    {(isFirst || person.state === 'waiting') && <div className="cue">{person.state === 'waiting' && <>Currently with<br /><span>▼</span></>}</div>}
    <div className="ring">
      <div className="circle">
        {photo ? <img alt="" src={photo} /> : <div style={{ background: colourOf(person.name) }}>{initials(person.name)}</div>}
      </div>
      {person.state === 'approved' && <div className="badge">✓</div>}
      {person.state === 'rejected' && <div className="badge">✕</div>}
      {person.comment && <Comment by={person.name} text={person.comment} />}
    </div>
    <div className="name">{person.name}</div>
    <div className="job">{person.jobTitle}</div>
    <div className="state">{stateText(person)}</div>
  </div>
)

/** A speech bubble that shows the comment while the mouse is over it (or the comment itself), or it has the focus. */
function Comment({ by, text }: { by: string; text: string }) {
  const id = useId()
  const [place, setPlace] = useState<CSSProperties | null>(null)

  /** Beside the bubble, on whichever side has more room. Placed in the window, as the chart would cut it off. */
  function show(bubble: HTMLElement) {
    const { left, top, bottom } = bubble.getBoundingClientRect()
    const below = window.innerHeight - bottom
    setPlace({
      left: Math.max(8, Math.min(left, window.innerWidth - 328)),
      ...(below >= top ? { top: bottom, maxHeight: below - 8 } : { bottom: window.innerHeight - top, maxHeight: top - 8 }),
    })
  }

  const hide = () => setPlace(null)
  useEffect(() => {
    if (!place) return
    // Scrolling anything but the comment itself moves the bubble away from it.
    const onScroll = (event: Event) => { if ((event.target as HTMLElement).id !== id) hide() }
    window.addEventListener('scroll', onScroll, true)
    window.addEventListener('resize', hide)
    return () => { window.removeEventListener('scroll', onScroll, true); window.removeEventListener('resize', hide) }
  }, [place, id])

  return (
    <div className="bubble" onMouseLeave={hide}>
      <button aria-label={`Comment by ${by}`} aria-describedby={place ? id : undefined} onMouseEnter={(event) => show(event.currentTarget)}
        onFocus={(event) => show(event.currentTarget)} onBlur={hide} onKeyDown={(event) => { if (event.key === 'Escape') hide() }}>…</button>
      {place && <div id={id} role="tooltip" style={place}><strong>{by} commented:</strong>{'\n'}{text}</div>}
    </div>
  )
}

function stateText({ state, response }: FlowPerson): string {
  switch (state) {
    case 'waiting': return 'Waiting for response'
    case 'approved': return 'Approved'
    case 'rejected': return 'Rejected'
    case 'responded': return `Responded: ${response}`
    case 'notstarted': return 'Not started'
    case 'noresponse': return 'No response'
    case 'reassigned': return 'Reassigned'
    case 'requester': return ''
  }
}

const COLOURS = ['#0f6cbd', '#8764b8', '#038387', '#ca5010', '#4f6bed', '#c239b3', '#498205', '#986f0b']

/** The same colour for the same name every time. */
const colourOf = (name: string) => COLOURS[[...name].reduce((hash, letter) => (hash * 31 + letter.codePointAt(0)!) % 1_000_003, 0) % COLOURS.length]

