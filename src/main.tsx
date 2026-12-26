import { createRoot } from 'react-dom/client'
import { App } from './App'
import { findHost } from './host'
import './styles.css'

void findHost().then((host) => {
  createRoot(document.getElementById('root')!).render(
    host ? <App host={host} /> : <p className="outside">This tool runs inside Power Platform ToolBox.</p>,
  )
})
