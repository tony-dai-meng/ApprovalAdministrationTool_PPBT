import { Fragment, useEffect, useState } from 'react'
import Markdown from 'react-markdown'
import remarkGfm from 'remark-gfm'
import type { Approval } from '../services/approvals'
import { CURRENTLY_WITH } from '../services/columns'
import { type DataverseApi, messageOf } from '../services/dataverse'
import { type ApprovalFlow, type FlowPerson, initials, loadFlow } from '../services/flow'

interface Props { approval: Approval | null; dataverse: DataverseApi; onOpenLink(url: string): void }

/** An approval's title, who it goes to, and its details. The details are Markdown; HTML in them is shown as text. */
export function Preview({ approval, dataverse, onOpenLink }: Props) {
  if (!approval) return <div className="preview"><p className="empty">Select an approval to see its details.</p></div>
  const shown = (column: string) => approval.cells[column]?.shown
  const subtitle = [shown('ownerid') && `Requested by ${shown('ownerid')}`, shown('statuscode'), shown(CURRENTLY_WITH) && `With ${shown(CURRENTLY_WITH)}`]
  return (
    <div className="preview">
      <h1>{approval.title}</h1>
      <p className="meta">{subtitle.filter(Boolean).join('  ·  ')}</p>
      <Flow approval={approval} dataverse={dataverse} />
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
function Flow({ approval, dataverse }: { approval: Approval; dataverse: DataverseApi }) {
  const [loaded, setLoaded] = useState<{ approval: Approval; flow?: ApprovalFlow; error?: string } | null>(null)
  useEffect(() => {
    let wanted = true
    loadFlow(dataverse, approval.id).then((flow) => ({ flow }), (error) => ({ error: messageOf(error) }))
      .then((result) => { if (wanted) setLoaded({ approval, ...result }) })
    return () => { wanted = false }
  }, [approval, dataverse])

  if (loaded?.approval !== approval) return <div className="flow" />
  if (!loaded.flow) return <p className="empty">Could not load who this approval went to: {loaded.error}</p>
  const { requester, steps, currentStep } = loaded.flow
  return (
    <div className="flow">
      {requester && <Stage heading="Requested by" people={[requester]} />}
      {steps.map((step, index) => (
        <Fragment key={step.number}>
          {(requester || index > 0) && <div className={currentStep !== null && step.number > currentStep ? 'line later' : 'line'} />}
          <Stage heading={steps.length > 1 ? `Step ${step.number + 1}` : 'Approvers'} people={step.people} />
        </Fragment>
      ))}
    </div>
  )
}

const Stage = ({ heading, people }: { heading: string; people: FlowPerson[] }) => (
  <div className="stage">
    <div className="heading">{heading}</div>
    {people.map((person) => (
      <div key={person.id} className={`person ${person.state}`}>
        <div className="cue">{person.state === 'waiting' && <>Currently with<br /><span>▼</span></>}</div>
        <div className="ring">
          <div className="circle">
            {person.photo ? <img alt="" src={imageSource(person.photo)} /> : <div style={{ background: colourOf(person.name) }}>{initials(person.name)}</div>}
          </div>
          {person.state === 'approved' && <div className="badge">✓</div>}
          {person.state === 'rejected' && <div className="badge">✕</div>}
        </div>
        <div className="name">{person.name}</div>
        <div className="job">{person.jobTitle}</div>
        <div className="state">{stateText(person)}</div>
      </div>
    ))}
  </div>
)

function stateText({ state, response }: FlowPerson): string {
  switch (state) {
    case 'waiting': return 'Waiting for response'
    case 'approved': return 'Approved'
    case 'rejected': return 'Rejected'
    case 'responded': return `Responded: ${response}`
    case 'notstarted': return 'Not started'
    case 'noresponse': return 'No response'
    case 'requester': return ''
  }
}

const COLOURS = ['#0f6cbd', '#8764b8', '#038387', '#ca5010', '#4f6bed', '#c239b3', '#498205', '#986f0b']

/** The same colour for the same name every time. */
const colourOf = (name: string) => COLOURS[[...name].reduce((hash, letter) => (hash * 31 + letter.codePointAt(0)!) % 1_000_003, 0) % COLOURS.length]

const imageSource = (base64: string) =>
  `data:image/${base64.startsWith('iVBOR') ? 'png' : base64.startsWith('R0lGOD') ? 'gif' : 'jpeg'};base64,${base64}`
