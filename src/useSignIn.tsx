import { useCallback, useRef, useState } from 'react'
import { ClientIdWindow, type OpenDialog, SignInWindow } from './components/dialogs'
import type { Host } from './host'
import { messageOf } from './services/dataverse'
import { ProfilePhotos } from './services/microsoft'
import { type Account, SignInError } from './services/signIn'

/** The admin's Microsoft sign-in, asked for when an action first needs it and kept while the tool is open. */
export function useSignIn(host: Host, openDialog: OpenDialog, tell: (title: string, text: string) => Promise<unknown>) {
  const accounts = useRef(new Map<string, Account>())
  const [photos, setPhotos] = useState<ProfilePhotos | null>(null)

  /** The account, signed in and able to call the service; null if the person gave up or was refused (and told so). */
  const signIn = useCallback(async (title: string, tenantId: string, resource: string): Promise<Account | null> => {
    for (;;) {
      const clientId = (await host.getSettings())['signIn.clientId'] ?? ''
      const key = `${tenantId}|${clientId}`
      const account = accounts.current.get(key) ?? host.account(tenantId, clientId)
      accounts.current.set(key, account)
      if (await account.canCall(resource)) {
        setPhotos((now) => now ?? new ProfilePhotos(account))
        return account
      }

      let problem: unknown
      try {
        const code = await account.signIn(resource)
        const result = await openDialog<true | Error>((close) => <SignInWindow title={title} code={code} host={host} close={close} />)
        if (result === null) return null
        if (result === true) {
          setPhotos(new ProfilePhotos(account)) // again after a second sign-in: it may be allowed more
          continue
        }
        problem = result
      } catch (error) {
        problem = error
      }

      if (!(problem instanceof SignInError && problem.isAppProblem)) {
        await tell(title, `Microsoft did not sign you in:\n\n${messageOf(problem)}`)
        return null
      }
      const intro = clientId ? 'Entra ID rejected the app registration:' : "Entra ID would not let Microsoft's Teams sign-in do this, so it needs your own app registration:"
      const next = await openDialog<string>((close) => <ClientIdWindow clientId={clientId} problem={`${intro}\n${messageOf(problem)}`} close={close} />)
      if (next === null) return null
      await host.setSetting('signIn.clientId', next)
    }
  }, [host, openDialog, tell])

  const hidePhotos = useCallback(() => setPhotos(null), [])
  const signOut = useCallback(() => { accounts.current.clear(); setPhotos(null) }, [])
  return { signIn, signOut, hidePhotos, photos }
}
