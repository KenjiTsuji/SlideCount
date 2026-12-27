import { useEffect, useRef, useState } from 'react'
import {
  AlertCircle,
  ArrowUpRight,
  Check,
  CheckCircle2,
  CircleHelp,
  Download,
  FileUp,
  FolderOpen,
  LayoutList,
  LoaderCircle,
  LockKeyhole,
  Monitor,
  Presentation,
  RefreshCw,
  RotateCcw,
  Settings2,
  Trash2,
  X,
} from 'lucide-react'
import mark from '../../office/mark.svg?inline'
import { hasMissingBoundary, paginate, type Plan } from '../model'
import { SlideList, Undo } from './SlideList'
import { SettingsPanel } from './Settings'
import { Dialog, Help } from './Dialog'
import { useEditor } from './useEditor'
import { hosted, repository } from './files'

type Overlay = 'install' | 'help' | 'remove' | 'reload' | 'open' | null

function Totals({ plan }: { plan: Plan }) {
  return (
    <div className="totals">
      <span>
        {plan.pages.length} {plan.pages.length === 1 ? 'slide' : 'slides'}
      </span>
      <span>
        {plan.main} main {plan.main === 1 ? 'page' : 'pages'}
      </span>
      {plan.boundary >= 0 && (
        <span>
          {plan.appendix} appendix {plan.appendix === 1 ? 'page' : 'pages'}
        </span>
      )}
    </div>
  )
}
export function App({ office }: { office: boolean }) {
  const [compact, setCompact] = useState(() => office || window.innerWidth <= 840)
  useEffect(() => {
    if (office) return
    const resize = () => setCompact(window.innerWidth <= 840)
    resize()
    window.addEventListener('resize', resize)
    return () => window.removeEventListener('resize', resize)
  }, [office])
  const editor = useEditor(office)
  const { state, busy, notice, error, dirty, auto, paused } = editor
  const [overlay, setOverlay] = useState<Overlay>(null)
  const [panel, setPanel] = useState(false)
  const [drag, setDrag] = useState(false)
  const picker = useRef<HTMLInputElement>(null)
  const pending = useRef<File | undefined>(undefined)
  const deck = state?.draft
  const plan = deck ? paginate(deck) : null
  const missing = !!deck && hasMissingBoundary(deck)
  const hasNumbers = !!deck?.slides.some((s) => s.footers.length)
  const existing = !!deck?.slides.some((s) => s.nativeNumber)
  const page = plan?.pages.find((p) => p.slide.id === state?.active) ?? plan?.pages[0]
  const close = () => setOverlay(null)
  const reload = () => {
    if (dirty) setOverlay('reload')
    else void editor.reload()
  }
  const open = (file?: File) => {
    if (busy) return
    pending.current = file
    if (dirty && !state?.sample) setOverlay('open')
    else {
      void editor.open(file)
      setPanel(false)
    }
  }
  const remove = () => setOverlay('remove')
  const apply = () => void editor.commit()
  useEffect(() => {
    if (office || !dirty || state?.sample) return
    const alert = (e: BeforeUnloadEvent) => {
      e.preventDefault()
      e.returnValue = true
    }
    window.addEventListener('beforeunload', alert)
    return () => window.removeEventListener('beforeunload', alert)
  }, [office, dirty, state?.sample])
  useEffect(() => {
    if (office) return
    const keys = (e: KeyboardEvent) => {
      if (
        overlay ||
        busy ||
        e.target instanceof HTMLInputElement ||
        e.target instanceof HTMLSelectElement ||
        !(e.ctrlKey || e.metaKey)
      )
        return
      if (e.key.toLowerCase() === 'z') {
        e.preventDefault()
        editor.step(e.shiftKey)
      }
      if (e.key.toLowerCase() === 'y') {
        e.preventDefault()
        editor.step(true)
      }
    }
    document.addEventListener('keydown', keys)
    return () => document.removeEventListener('keydown', keys)
  }, [office, busy, overlay, editor])

  return (
    <div
      className={
        'application ' +
        (office ? 'pane' : 'standalone') +
        (compact ? ' compact' : '') +
        (panel ? ' settings-view' : ' slides-view')
      }
      onDragOver={(e) => {
        if (!office && e.dataTransfer.types.includes('Files')) {
          e.preventDefault()
          setDrag(true)
        }
      }}
      onDragLeave={(e) => {
        if (!e.currentTarget.contains(e.relatedTarget as Node | null)) setDrag(false)
      }}
      onDrop={(e) => {
        e.preventDefault()
        setDrag(false)
        const f = e.dataTransfer.files[0]
        if (f && !office) open(f)
      }}
    >
      <header className="top">
        <div className="wrap top-inner">
          <div className="brand">
            <img alt="" src={mark} />
            SlideCount
          </div>
          {!office && <span className="tagline">Page numbers for PowerPoint</span>}
          <nav aria-label="Application">
            {office && (
              <button
                className="icon"
                title="Reload presentation"
                aria-label="Reload presentation"
                disabled={!!busy}
                onClick={reload}
              >
                <RefreshCw />
              </button>
            )}
            <button
              className="link help"
              aria-label="Help"
              title="Help"
              onClick={() => setOverlay('help')}
            >
              <CircleHelp />
              <span>Help</span>
            </button>
            {!office && (
              <button
                className="button install"
                aria-label="PowerPoint add-in"
                onClick={() => setOverlay('install')}
              >
                <Monitor />
                <span className="install-title">PowerPoint add-in</span>
                <span className="short-install" aria-hidden="true">
                  Add-in
                </span>
                <ArrowUpRight />
              </button>
            )}
          </nav>
        </div>
      </header>
      <main className="wrap" aria-busy={!!busy}>
        {!office && state && plan && (
          <div className="filebar">
            <div className="file-icon">
              <Presentation />
            </div>
            <div className="file-copy">
              <div className="filename">
                <h1 title={state.file!.name} dir="auto">
                  {state.file!.name}
                </h1>
                {state.sample && <span className="sample">Sample</span>}
              </div>
              <Totals plan={plan} />
            </div>
            <div className="file-actions">
              <input
                type="file"
                hidden
                ref={picker}
                aria-label="PowerPoint file"
                accept=".pptx"
                onChange={(e) => {
                  const f = e.target.files?.[0]
                  e.target.value = ''
                  if (f) open(f)
                }}
              />
              <button className="button" onClick={() => picker.current?.click()} disabled={!!busy}>
                <FolderOpen />
                Open .pptx
              </button>
              <button className="button primary" onClick={apply} disabled={!!busy || missing}>
                <Download />
                Save a copy
              </button>
            </div>
          </div>
        )}
        {office && plan && (
          <div className="pane-summary">
            <Totals plan={plan} />
          </div>
        )}
        {error && (
          <div className="alert" role="alert">
            <AlertCircle />
            <span>
              {error}{' '}
              {office && state && (
                <button className="link" disabled={!!busy} onClick={reload}>
                  Reload
                </button>
              )}
            </span>
            <button className="icon" aria-label="Dismiss error" onClick={editor.clearError}>
              <X />
            </button>
          </div>
        )}
        {missing && (
          <div className="alert" role="alert">
            <AlertCircle />
            <span>
              The first appendix slide was deleted. Choose a new start in Settings or{' '}
              <button className="link" onClick={() => editor.settings({ appendix: null })}>
                clear the appendix
              </button>
              .
            </span>
          </div>
        )}
        {existing && (
          <div className="alert warn">
            <AlertCircle />
            PowerPoint slide numbers are already present. Switch them off in PowerPoint to avoid
            duplicates.
          </div>
        )}
        {plan && !plan.numbered && (
          <div className="alert warn">
            <AlertCircle />
            Every slide is skipped. Applying these rules will leave no page numbers.
          </div>
        )}
        {!state && office && (
          <div className="empty">
            {busy ? (
              <>
                <LoaderCircle className="spin" />
                <h2>{busy}</h2>
              </>
            ) : (
              <>
                <button className="button" onClick={reload}>
                  <RefreshCw />
                  Try again
                </button>
                <a className="link" href={hosted} rel="noreferrer" target="_blank">
                  Open browser editor
                  <ArrowUpRight />
                </a>
              </>
            )}
          </div>
        )}
        {state && plan && page && (
          <>
            <div className="tabs" role="group" aria-label="Editor view">
              <button aria-pressed={!panel} onClick={() => setPanel(false)}>
                <LayoutList />
                Slides
              </button>
              <button aria-pressed={panel} onClick={() => setPanel(true)}>
                <Settings2 />
                Settings
              </button>
              <Undo editor={editor} />
            </div>
            <fieldset className="workspace" disabled={!!busy}>
              <legend className="sr">Edit page numbers</legend>
              <SlideList editor={editor} plan={plan} page={page} office={office} />
              <SettingsPanel editor={editor} plan={plan} page={page} office={office} />
            </fieldset>
            {!office && (
              <footer className="web-foot">
                <span>
                  <LockKeyhole />
                  Files stay on this device
                </span>
                <div>
                  {!state.sample && (
                    <button className="link" onClick={() => open()}>
                      <RotateCcw />
                      Load sample
                    </button>
                  )}
                  {hasNumbers && (
                    <button className="link danger" disabled={!!busy || missing} onClick={remove}>
                      <Trash2 />
                      Remove numbers
                    </button>
                  )}
                  <a className="link" href={repository} rel="noreferrer" target="_blank">
                    GitHub
                    <ArrowUpRight />
                  </a>
                </div>
              </footer>
            )}
            {office && (
              <footer className="pane-foot">
                <div className="pane-meta">
                  <span className={auto ? 'live' : ''}>
                    <i />
                    {dirty
                      ? 'Unapplied changes'
                      : paused
                        ? 'Updates paused'
                        : auto
                          ? 'Auto-update on'
                          : deck?.enabled
                            ? 'Manual updates'
                            : 'Ready to apply'}
                  </span>
                  {hasNumbers && (
                    <button className="link danger" disabled={!!busy || missing} onClick={remove}>
                      Remove numbers
                    </button>
                  )}
                </div>
                <button className="button primary" onClick={apply} disabled={!!busy || missing}>
                  {busy ? (
                    <>
                      <LoaderCircle className="spin" />
                      {busy}
                    </>
                  ) : (
                    <>
                      <Check />
                      {deck?.enabled ? 'Update numbers' : 'Apply numbers'}
                    </>
                  )}
                </button>
              </footer>
            )}
          </>
        )}
      </main>
      {(notice || (!office && busy)) && (
        <div className="toast" role="status">
          {busy ? <LoaderCircle className="spin" /> : <CheckCircle2 />}
          <span>{busy || notice}</span>
          {!busy && (
            <button className="icon" aria-label="Dismiss" onClick={editor.clearNotice}>
              <X />
            </button>
          )}
        </div>
      )}
      {drag && (
        <div className="drop">
          <FileUp />
          Drop a .pptx to open
        </div>
      )}
      {(overlay === 'help' || overlay === 'install') && (
        <Help office={office} install={overlay === 'install'} close={close} />
      )}
      {overlay === 'remove' && (
        <Dialog title="Remove page numbers?" close={close}>
          <p>
            {office
              ? 'Remove all SlideCount numbers from the open presentation.'
              : 'Download a copy without SlideCount numbers. Your original file will stay unchanged.'}{' '}
            Your groups, exclusions and appendix settings will be saved.
          </p>
          <div className="modal-actions">
            <button className="button" onClick={close}>
              Cancel
            </button>
            <button
              className="button destructive"
              onClick={() => {
                close()
                void editor.commit(false)
              }}
            >
              {office ? 'Remove numbers' : 'Save without numbers'}
            </button>
          </div>
        </Dialog>
      )}
      {(overlay === 'reload' || overlay === 'open') && (
        <Dialog title="Discard pending changes?" close={close}>
          <p>
            {overlay === 'reload'
              ? 'Reloading will restore the rules from the open presentation.'
              : 'Opening another file will discard the changes you have not saved.'}
          </p>
          <div className="modal-actions">
            <button className="button" onClick={close}>
              Cancel
            </button>
            <button
              className="button primary"
              onClick={() => {
                close()
                if (overlay === 'reload') void editor.reload()
                else {
                  void editor.open(pending.current)
                  setPanel(false)
                }
              }}
            >
              {overlay === 'reload' ? 'Reload' : 'Discard and open'}
            </button>
          </div>
        </Dialog>
      )}
    </div>
  )
}
