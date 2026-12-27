import { createRoot } from 'react-dom/client'
import { App } from './ui/App'
import './style.css'

const office = !!document.querySelector('meta[name="slidecount-host"]')
if (office) document.documentElement.classList.add('office')
createRoot(document.getElementById('root')!).render(<App office={office} />)
