import { afterEach, beforeEach, describe, expect, it, vi } from 'vitest'
import { ProfilePhotos, teamsApprovals } from '../src/services/microsoft'
import { APPROVALS, GRAPH, MicrosoftAccount } from '../src/services/signIn'

const calls: { url: string; values: URLSearchParams; headers: Record<string, string> }[] = []
let replies: ((url: string, values: URLSearchParams) => unknown)[]

const idToken = (claims: object) => `x.${Buffer.from(JSON.stringify(claims)).toString('base64url')}.x`
const token = (value: string, user = 'me') => ({
  access_token: value, refresh_token: `refresh-${value}`, expires_in: 3600, id_token: idToken({ oid: user, preferred_username: 'zoë@example.com' }),
})
const CODE = { device_code: 'device', user_code: 'ABCD', verification_uri: 'https://login.microsoft.com/device', interval: 5 }

beforeEach(() => {
  vi.useFakeTimers()
  calls.length = 0
  replies = []
  vi.stubGlobal('fetch', vi.fn(async (url: string, options: RequestInit) => {
    const values = options.body instanceof URLSearchParams ? options.body : new URLSearchParams()
    calls.push({ url, values, headers: (options.headers ?? {}) as Record<string, string> })
    const reply = replies.shift()!(url, values)
    return reply instanceof Response ? reply : Response.json(reply)
  }))
})
afterEach(() => { vi.useRealTimers(); vi.unstubAllGlobals() })

async function signedIn(account = new MicrosoftAccount('tenant', '')) {
  replies.push(() => CODE, () => ({ error: 'authorization_pending' }), () => token('one'))
  const code = await account.signIn(APPROVALS)
  await vi.advanceTimersByTimeAsync(10_000)
  await code.done
  return account
}

describe('signing in', () => {
  it('waits for the person, in the right tenant, and knows who they are', async () => {
    const account = await signedIn()
    expect(calls[0].url).toBe('https://login.microsoftonline.com/tenant/oauth2/v2.0/devicecode')
    expect(calls[0].values.get('scope')).toBe('https://approvals.teams.microsoft.com/.default openid profile offline_access')
    expect(account.user).toEqual({ objectId: 'me', userName: 'zoë@example.com' })
    expect(calls).toHaveLength(3)
  })

  it('uses the sign-in for another service without asking, and only sends each token to its own', async () => {
    const account = await signedIn()
    replies.push((_, values) => { expect(values.get('refresh_token')).toBe('refresh-one'); return token('two') }, () => new Response(), () => new Response())
    expect(await account.canCall(GRAPH)).toBe(true)
    await account.call(GRAPH, 'GET', '/v1.0/me')
    await account.call(APPROVALS, 'POST', '/api/x', {})
    expect(calls.slice(-2).map((call) => [call.url, call.headers.Authorization])).toEqual([
      ['https://graph.microsoft.com/v1.0/me', 'Bearer two'], ['https://approvals.teams.microsoft.com/api/x', 'Bearer one']])
    expect(calls.at(-1)!.headers['x-ms-client-request-id']).toMatch(/^[0-9a-f]{8}-[0-9a-f]{4}-4[0-9a-f]{3}-a[0-9a-f]{3}-[0-9a-f]{12}$/)
  })

  it('renews a token before it runs out, and asks again when it cannot', async () => {
    const account = await signedIn()
    vi.advanceTimersByTime(56 * 60_000)
    replies.push(() => token('new'), () => ({ error: 'invalid_grant' }))
    expect(await account.canCall(APPROVALS)).toBe(true)
    vi.advanceTimersByTime(56 * 60_000)
    expect(await account.canCall(APPROVALS)).toBe(false)
  })

  it.each([
    ['AADSTS65002: not preauthorized.\r\nTrace ID: 1', true, 'AADSTS65002: not preauthorized.'],
    ['AADSTS50105: not assigned', false, 'AADSTS50105: not assigned'],
  ])('explains %s', async (description, isAppProblem, message) => {
    const account = new MicrosoftAccount('tenant', 'my-app')
    replies.push(() => ({ error: 'unauthorized_client', error_description: description }))
    await expect(account.signIn(APPROVALS)).rejects.toMatchObject({ isAppProblem, message })
    expect(calls[0].values.get('client_id')).toBe('my-app')
  })

  it('stops asking once cancelled', async () => {
    replies.push(() => CODE)
    const code = await new MicrosoftAccount('tenant', '').signIn(APPROVALS)
    const failed = expect(code.done).rejects.toThrow('Cancelled')
    code.cancel()
    await vi.advanceTimersByTimeAsync(60_000)
    await failed
    expect(calls).toHaveLength(1)
  })

  it('says which site could not be reached', async () => {
    replies.push(() => { throw new TypeError('Failed to fetch') })
    await expect(new MicrosoftAccount('tenant', '').signIn(APPROVALS)).rejects.toThrow('Could not reach login.microsoftonline.com')
  })
})

describe('calling Microsoft', () => {
  it('explains what Teams refused', async () => {
    const teams = teamsApprovals(await signedIn(), { id: '', name: '', email: '' })
    replies.push(() => new Response('{"code":"ApprovalRequestReassignmentUserCurrentlyInSteps"}', { status: 400 }), () => new Response('Why', { status: 403, statusText: 'Forbidden' }))
    await expect(teams.send('POST', '/api/x', {})).rejects.toThrow("Teams won't reassign")
    await expect(teams.send('POST', '/api/x', {})).rejects.toThrow('refused it (403 Forbidden).\nWhy')
  })

  it('reads each photo once, and never asks for a sign-in for them', async () => {
    const photos = new ProfilePhotos(await signedIn())
    replies.push(() => token('graph'), () => new Response(new Uint8Array([137, 80, 78, 71, 13, 10])))
    expect(await photos.find('a')).toBe('data:image/png;base64,iVBORw0K')
    const { length } = calls
    await photos.find('a')
    expect(calls).toHaveLength(length)
    expect(await new ProfilePhotos(new MicrosoftAccount('tenant', '')).find('a')).toBe('')
    expect(calls).toHaveLength(length)
  })
})
