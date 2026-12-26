export const DEFAULT_SUBJECT = 'Reminder: [Title] is waiting on your response'
export const DEFAULT_MESSAGE = `Hi [First name],

The approval "[Title]" is still waiting on your response. You can respond here: [Link]
(or in the Approvals app in Teams).

Thank you,
[Sender]`

export const PLACEHOLDERS = ['[First name]', '[Approver]', '[Title]', '[Link]', '[Sender]']

export interface ReminderValues { approver: string; title: string; sender: string; link: string }

/** The page in Power Automate listing the approvals the signed-in person has received. */
export const receivedApprovalsLink = (environmentId: string) =>
  `https://make.powerautomate.com/environments/${encodeURIComponent(environmentId)}/approvals/received`

/** The template with its placeholders (any case) filled in. Text that was filled in is never filled in again. */
export function fillTemplate(template: string, { approver, title, sender, link }: ReminderValues): string {
  const name = approver.trim() || 'there'
  const values: Record<string, string> = {
    'first name': name.split(' ')[0],
    approver: name,
    title: title || '(untitled)',
    sender: sender || 'an administrator',
    link,
  }
  return template.replace(/\[(First name|Approver|Title|Link|Sender)\]/gi, (_, key: string) => values[key.toLowerCase()])
}

/** As {@link fillTemplate}, as HTML for an email: line breaks kept, [Link] clickable, and nothing filled in read as HTML. */
export function fillTemplateAsHtml(template: string, values: ReminderValues): string {
  const link = escapeHtml(values.link)
  return fillTemplate(escapeHtml(template), {
    approver: escapeHtml(values.approver), title: escapeHtml(values.title), sender: escapeHtml(values.sender), link: `<a href="${link}">${link}</a>`,
  }).replace(/\n/g, '<br>')
}

const escapeHtml = (text: string) => text.replace(/[&<>"']/g, (letter) => `&#${letter.charCodeAt(0)};`)

/** Outlook on the web's new-message page, filled in and ready to send. */
export const draftLink = (to: string, subject: string, body: string) =>
  `https://outlook.office.com/mail/deeplink/compose?to=${encodeURIComponent(to)}`
  + `&subject=${encodeURIComponent(subject.replace(/\s+/g, ' '))}&body=${encodeURIComponent(body)}`
