import type { DataverseApi } from './services/dataverse'
import type { JournalData } from './services/journal'
import { type Account, MicrosoftAccount } from './services/signIn'

/** What the tool needs from the app it runs in. */
export interface Host {
  dataverse: DataverseApi
  connection(): Promise<Connection | null>
  /** A Microsoft account to sign in with, in the tenant. Without a client ID, it signs in as Microsoft's Teams client. */
  account(tenantId: string, clientId: string): Account
  copy(text: string): Promise<void>
  openLink(url: string): Promise<void>
  theme(): Promise<'light' | 'dark'>
  /** Calls back when the connection or the app's settings (such as its theme) change. */
  onChange(callback: (what: 'connection' | 'settings') => void): () => void
  getSettings(): Promise<Partial<Settings>>
  setSetting<K extends keyof Settings>(key: K, value: Settings[K]): Promise<void>
}

export interface Connection { name: string; environment: string; url: string }

export interface Settings extends JournalData {
  'ui.logicalNames': boolean
  'signIn.clientId': string
  'query.filter': string
  'reminder.subject': string
  'reminder.message': string
}

/** The host: Power Platform ToolBox, made-up data while developing in a browser, or null in a browser otherwise. */
export async function findHost(): Promise<Host | null> {
  if (window.toolboxAPI) return toolBoxHost()
  return import.meta.env.DEV ? (await import('./dev/fakeHost')).fakeHost() : null
}

function toolBoxHost(): Host {
  const toolbox = window.toolboxAPI
  return {
    dataverse: window.dataverseAPI,
    connection: () => toolbox.connections.getActiveConnection(),
    account: (tenantId, clientId) => new MicrosoftAccount(tenantId, clientId),
    copy: (text) => toolbox.utils.copyToClipboard(text),
    openLink: (url) => toolbox.utils.openInConnectionBrowser(url),
    theme: () => toolbox.utils.getCurrentTheme(),
    onChange(callback) {
      const listener = (_: unknown, payload: ToolBoxAPI.ToolBoxEventPayload) => {
        if (payload.event === 'connection:updated') callback('connection')
        else if (payload.event === 'settings:updated') callback('settings')
      }
      toolbox.events.on(listener)
      return () => toolbox.events.off(listener)
    },
    getSettings: () => toolbox.settings.getAll(),
    setSetting: (key, value) => toolbox.settings.set(key, value),
  }
}
