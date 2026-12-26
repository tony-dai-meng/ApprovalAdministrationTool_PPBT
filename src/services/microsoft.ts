import type { Person, TeamsApprovals } from './actions'
import { type Account, APPROVALS, GRAPH } from './signIn'

/** The Teams Approvals API and Microsoft Graph, called as the person signed in. */

/** The (undocumented) API Teams itself uses, so flows carry on and every card stays in step. */
export function teamsApprovals(account: Account, user: Person): TeamsApprovals {
  return {
    user,
    async send(method, path, body) {
      const response = await account.call(APPROVALS, method, path, body)
      if (response.ok) return
      const details = await response.text()
      if (details.includes('ApprovalRequestReassignmentUserCurrentlyInSteps')) {
        throw new Error("The person picked is already an approver of this approval, and Teams won't reassign to someone already in its steps. Pick someone else.")
      }
      throw new Error(`The Teams Approvals API refused it (${response.status} ${response.statusText}).${details.trim() && `\n${details}`}`)
    },
  }
}

/** Emails someone (by their Entra object ID) from the admin's own mailbox. */
export async function sendEmail(account: Account, toObjectId: string, subject: string, html: string): Promise<void> {
  const reply = await graph(account, 'GET', `/v1.0/users/${encodeURIComponent(toObjectId)}?$select=mail,userPrincipalName`, "approver's email address")
  const user = (await reply.json()) as { mail?: string | null; userPrincipalName?: string | null }
  const address = user.mail || user.userPrincipalName
  if (!address) throw new Error('The approver has no email address, so nothing was sent.')
  await graph(account, 'POST', '/v1.0/me/sendMail', 'email', {
    message: { subject: subject.replace(/\s+/g, ' '), body: { contentType: 'HTML', content: html }, toRecipients: [{ emailAddress: { address } }] },
    saveToSentItems: true,
  })
}

async function graph(account: Account, method: string, path: string, what: string, body?: unknown): Promise<Response> {
  const response = await account.call(GRAPH, method, path, body)
  if (response.ok) return response
  const reason = await response.json().then((reply: { error?: { message?: string } }) => reply.error?.message, () => undefined)
  throw new Error('Microsoft Graph refused the reminder, so nothing was sent. Your sign-in may not be allowed to send email (Mail.Send) '
    + `or to read the approver's email address.\n${what}: ${response.status} ${response.statusText}${reason ? ` (${reason.slice(0, 160)})` : ''}`)
}

/**
 * People's Microsoft 365 profile photos, each read once. Someone without one, or whose photo cannot be read, has none.
 * Never asks anyone to sign in: without a sign-in there are no photos.
 */
export class ProfilePhotos {
  private readonly photos = new Map<string, Promise<string>>()

  constructor(private readonly account: Account) {}

  /** The photo as a data: address, or ''. */
  find(objectId: string): Promise<string> {
    let photo = this.photos.get(objectId)
    if (!photo) this.photos.set(objectId, photo = this.read(objectId).catch(() => ''))
    return photo
  }

  private async read(objectId: string): Promise<string> {
    if (!(await this.account.canCall(GRAPH))) return ''
    const response = await this.account.call(GRAPH, 'GET', `/v1.0/users/${encodeURIComponent(objectId)}/photos/96x96/$value`)
    if (!response.ok) return ''
    const bytes = new Uint8Array(await response.arrayBuffer())
    return imageSource(btoa(Array.from(bytes, (byte) => String.fromCharCode(byte)).join('')))
  }
}

export const imageSource = (base64: string) =>
  `data:image/${base64.startsWith('iVBOR') ? 'png' : base64.startsWith('R0lGOD') ? 'gif' : 'jpeg'};base64,${base64}`
