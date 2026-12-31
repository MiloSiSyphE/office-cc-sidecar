import { createRoot } from 'react-dom/client'
import './styles.css'
import App from './App'
import './theme.css'

// The terminal owns a real subprocess for this mount's lifetime.
createRoot(document.getElementById('root')!).render(<App />)
