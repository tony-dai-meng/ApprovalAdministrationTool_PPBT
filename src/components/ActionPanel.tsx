import type { Action } from '../services/actions'

interface Props {
  /** Whether there is an open approval to act on. */
  enabled: boolean
  /** Whether a chosen approval has custom responses: Approve and Reject mean nothing for it, so one Action button replaces them. */
  custom: boolean
  isAdministrator: boolean
  canSignInToTeams: boolean
  onAction(action: Action): void
}

const BUTTONS: { action: Action; text: string; tone: string }[] = [
  { action: 'Reject', text: 'Reject', tone: 'danger' },
  { action: 'Reassign', text: 'Reassign', tone: 'brand' },
  { action: 'Approve', text: 'Approve', tone: 'success' },
  { action: 'Respond', text: 'Action', tone: 'brand' },
  { action: 'Cancel', text: 'Cancel', tone: 'warning' },
  { action: 'Remind', text: 'Remind', tone: 'brand' },
]

export function ActionPanel({ enabled, custom, isAdministrator, canSignInToTeams, onAction }: Props) {
  const hidden: Action[] = custom ? ['Approve', 'Reject'] : ['Respond']
  const reason = !isAdministrator ? 'You must be a System Administrator for this environment to use these functions.'
    : !canSignInToTeams ? "Only Remind works here for now: the others need a Microsoft Teams sign-in, which Power Platform ToolBox can't give tools yet."
      : ''
  return (
    <div className="actions">
      <div className="buttons">
        {BUTTONS.filter(({ action }) => !hidden.includes(action)).map(({ action, text, tone }) => (
          <button key={action} className={`fluent ${tone}`} disabled={!enabled || !isAdministrator || (action !== 'Remind' && !canSignInToTeams)}
            onClick={() => onAction(action)}>{text}</button>
        ))}
      </div>
      {reason && <div className="reason">{reason}</div>}
    </div>
  )
}
