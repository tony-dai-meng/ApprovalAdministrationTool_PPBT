/**
 * Signing in to Microsoft for what the Dataverse connection cannot do: the Teams Approvals API and Microsoft Graph. The
 * person enters a code on Microsoft's own page (the OAuth device code flow), so this tool never sees their password. The
 * sign-in is kept in memory only: Power Platform ToolBox saves tools' settings as plain text.
 *
 * It signs in as Microsoft's Teams client, as the XrmToolBox version does, so most tenants need no set-up. That is
 * unofficial and a tenant can block it: an app registration's client ID can be used instead.
 */

export const APPROVALS = 'https://approvals.teams.microsoft.com'
export const GRAPH = 'https://graph.microsoft.com'
const TEAMS_CLIENT = '1fec8e78-bce4-4aaf-ab1b-5451cc387264'

export interface SignedInUser { objectId: string; userName: string }

export interface SignInCode {
  code: string
  url: string
  /** Resolves once the person has signed in; rejects with a {@link SignInError} if they did not. */
  done: Promise<void>
  cancel(): void
}

export interface Account {
  user: SignedInUser | null
  /** Whether it can call the service without the person signing in (again). */
  canCall(resource: string): Promise<boolean>
  signIn(resource: string): Promise<SignInCode>
  call(resource: string, method: string, path: string, body?: unknown): Promise<Response>
}

export class SignInError extends Error {
  /** Whether Entra refused the app rather than the person, so another app registration may help. */
  readonly isAppProblem: boolean

  constructor(message: string) {
    super(message)
    this.isAppProblem = APP_PROBLEMS.some((code) => message.includes(code))
  }
}

/**
 * App not found, redirect address, public client flows off, tenant, app not pre-authorised, permission not on the app,
 * blocked by Conditional Access, no reply address.
 */
const APP_PROBLEMS = ['AADSTS700016', 'AADSTS50011', 'AADSTS7000218', 'AADSTS90002', 'AADSTS65002', 'AADSTS650057', 'AADSTS53003', 'AADSTS500113']

interface TokenReply {
  access_token: string
  refresh_token?: string
  id_token?: string
  expires_in: number
  error?: string
  error_description?: string
}

export class MicrosoftAccount implements Account {
  user: SignedInUser | null = null
  private refreshToken = ''
  private readonly tokens = new Map<string, { value: string; expires: number }>()
  private readonly clientId: string

  constructor(private readonly tenantId: string, clientId: string) {
    this.clientId = clientId || TEAMS_CLIENT
  }

  async canCall(resource: string): Promise<boolean> {
    return (await this.token(resource)) !== null
  }

  async signIn(resource: string): Promise<SignInCode> {
    const reply = await this.post('devicecode', { scope: scopeFor(resource) })
    if (reply.error) throw new SignInError(firstLine(reply.error_description ?? reply.error))
    const { device_code: deviceCode, user_code: code, verification_uri: url, interval } = reply as unknown as
      { device_code: string; user_code: string; verification_uri: string; interval?: number }
    let cancelled = false
    return { code, url, done: this.waitFor(resource, deviceCode, interval ?? 5, () => cancelled), cancel: () => { cancelled = true } }
  }

  async call(resource: string, method: string, path: string, body?: unknown): Promise<Response> {
    const token = await this.token(resource)
    if (!token) throw new Error('Your Microsoft sign-in has expired. Try again to sign in.')
    return reach(resource + path, {
      method,
      credentials: 'omit',
      headers: {
        Accept: 'application/json',
        Authorization: `Bearer ${token}`,
        ...(body === undefined ? {} : { 'Content-Type': 'application/json' }),
        ...(resource === APPROVALS ? { 'x-ms-client-request-id': newGuid() } : {}), // it refuses calls without one
      },
      body: body === undefined ? undefined : JSON.stringify(body),
    })
  }

  /** Asks Entra every few seconds until the person has finished on Microsoft's page. */
  private async waitFor(resource: string, deviceCode: string, seconds: number, cancelled: () => boolean): Promise<void> {
    for (;;) {
      await new Promise((resolve) => setTimeout(resolve, seconds * 1000))
      if (cancelled()) throw new SignInError('Cancelled.')
      const reply = await this.post('token', { grant_type: 'urn:ietf:params:oauth:grant-type:device_code', device_code: deviceCode })
      if (cancelled()) throw new SignInError('Cancelled.')
      if (!reply.error) return this.keep(resource, reply)
      if (reply.error === 'slow_down') seconds += 5
      else if (reply.error === 'expired_token') throw new SignInError('The code has expired. Try again to get a new one.')
      else if (reply.error !== 'authorization_pending') throw new SignInError(firstLine(reply.error_description ?? reply.error))
    }
  }

  /** A token for the service, from memory or with the saved sign-in; null if the person has to sign in. */
  private async token(resource: string): Promise<string | null> {
    const known = this.tokens.get(resource)
    if (known && known.expires > Date.now()) return known.value
    if (!this.refreshToken) return null
    const reply = await this.post('token', { grant_type: 'refresh_token', refresh_token: this.refreshToken, scope: scopeFor(resource) })
    if (reply.error) return null
    this.keep(resource, reply)
    return reply.access_token
  }

  private keep(resource: string, reply: TokenReply): void {
    const user = reply.id_token ? userOf(reply.id_token) : this.user
    if (user?.objectId !== this.user?.objectId) this.tokens.clear() // someone else has signed in
    this.user = user
    if (reply.refresh_token) this.refreshToken = reply.refresh_token
    this.tokens.set(resource, { value: reply.access_token, expires: Date.now() + (reply.expires_in - 300) * 1000 })
  }

  private async post(endpoint: string, values: Record<string, string>): Promise<TokenReply> {
    const response = await reach(`https://login.microsoftonline.com/${encodeURIComponent(this.tenantId)}/oauth2/v2.0/${endpoint}`, {
      method: 'POST',
      credentials: 'omit',
      body: new URLSearchParams({ client_id: this.clientId, ...values }),
    })
    return response.json() as Promise<TokenReply>
  }
}

/** fetch, with a network failure (or the tool's permission for the site refused) explained. */
async function reach(url: string, options: RequestInit): Promise<Response> {
  try {
    return await fetch(url, options)
  } catch {
    throw new Error(`Could not reach ${new URL(url).host}. Check your network, and that this tool's permissions in Power Platform ToolBox allow it.`)
  }
}

const scopeFor = (resource: string) => `${resource}/.default openid profile offline_access`
const firstLine = (text: string) => text.split(/[\r\n]/)[0]

/** Who signed in, as the ID token says (it came straight from Entra, so its signature need not be checked). */
function userOf(idToken: string): SignedInUser {
  const bytes = Uint8Array.from(atob(idToken.split('.')[1].replace(/-/g, '+').replace(/_/g, '/')), (letter) => letter.charCodeAt(0))
  const claims = JSON.parse(new TextDecoder().decode(bytes)) as { oid?: string; preferred_username?: string }
  return { objectId: claims.oid ?? '', userName: claims.preferred_username ?? '' }
}

/** crypto.randomUUID is only there on secure pages, which a tool's page may not be. */
function newGuid(): string {
  const hex = Array.from(crypto.getRandomValues(new Uint8Array(16)), (byte) => byte.toString(16).padStart(2, '0')).join('')
  return `${hex.slice(0, 8)}-${hex.slice(8, 12)}-4${hex.slice(13, 16)}-a${hex.slice(17, 20)}-${hex.slice(20)}`
}
