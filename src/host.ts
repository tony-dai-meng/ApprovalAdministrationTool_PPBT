import type { TeamsApprovals } from './services/actions'
import type { DataverseApi } from './services/dataverse'

/** What the tool needs from the app it runs in. */
export interface Host {
  dataverse: DataverseApi
  /** Null where the app cannot sign in to the Teams Approvals API: the actions that need it are then off. */
  teams: TeamsApprovals | null
  connection(): Promise<{ name: string; environment: string } | null>
  openLink(url: string): Promise<void>
  theme(): Promise<'light' | 'dark'>
  /** Calls back when the connection or the app's settings (such as its theme) change. */
  onChange(callback: (what: 'connection' | 'settings') => void): () => void
  getSettings(): Promise<Partial<Settings>>
  setSetting<K extends keyof Settings>(key: K, value: Settings[K]): Promise<void>
}

export interface Settings {
  'ui.logicalNames': boolean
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
    teams: null,
    connection: () => toolbox.connections.getActiveConnection(),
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
