import { useEffect, useRef, type ReactNode } from 'react'
import { ArrowUpRight, Download, X } from 'lucide-react'
import { hosted, repository } from './files'

interface DialogProps {
  title: string
  close: () => void
  children: ReactNode
}
export function Dialog({ title, close, children }: DialogProps) {
  const modal = useRef<HTMLDialogElement>(null)
  useEffect(() => {
    const dialog = modal.current!
    if (typeof dialog.showModal === 'function') dialog.showModal()
    else dialog.setAttribute('open', '')
    return () => dialog.close?.()
  }, [])
  return (
    <dialog
      ref={modal}
      aria-labelledby="dialog-title"
      onCancel={close}
      onClick={(e) => {
        if (e.currentTarget === e.target) close()
      }}
    >
      <div className="modal-content">
        <header>
          <h2 id="dialog-title">{title}</h2>
          <button className="icon" title="Close" aria-label="Close" onClick={close}>
            <X />
          </button>
        </header>
        {children}
      </div>
    </dialog>
  )
}

export function Help({
  office,
  install,
  close,
}: {
  office: boolean
  install: boolean
  close: () => void
}) {
  return (
    <Dialog title={install ? 'Get the PowerPoint add-in' : 'How to use SlideCount'} close={close}>
      {install ? (
        <>
          <p>
            For current PowerPoint on Windows and Mac. The ZIP includes a manifest, setup scripts
            and an example deck.
          </p>
          <ol>
            <li>Extract the ZIP and quit PowerPoint.</li>
            <li>
              Review <strong>Install-Windows.cmd</strong> or <strong>Install-Mac.command</strong>{' '}
              and run it if your device allows personal add-ins.
            </li>
            <li>
              Start PowerPoint. Choose <strong>Home → Add-ins → SlideCount</strong> the first time,
              then use <strong>Home → SlideCount</strong>.
            </li>
          </ol>
          <p>
            The pane needs internet access and permission to read and write the open presentation.
            Install only if you trust the hosting site.
          </p>
          <div className="modal-actions">
            <a
              className="link"
              href={repository + '/blob/main/docs/INSTALL.md'}
              target="_blank"
              rel="noreferrer"
            >
              Installation guide
              <ArrowUpRight />
            </a>
            <a className="button primary" href={hosted + 'SlideCount-Addin.zip'} download>
              <Download />
              Download ZIP
            </a>
          </div>
        </>
      ) : (
        <>
          <p>
            {office
              ? 'Select slide thumbnails in PowerPoint or check slides in this pane.'
              : 'Choose Open .pptx or drop a PowerPoint file anywhere. To try the sample, check the boxes alongside slides 2 and 3 and choose Ungroup.'}
          </p>
          <ul>
            <li>
              <strong>Group</strong> gives all selected slides a single page number. Use Shift to
              select a range. Choose <strong>Ungroup</strong> to separate them.
            </li>
            <li>
              <strong>Exclude</strong> skips a slide without hiding it. Choose{' '}
              <strong>Include</strong> to restore it. Hidden slides are skipped by default.
            </li>
            <li>
              Choose <strong>Appendix starts at</strong> in the numbering settings. The appendix
              gets its own count, starting at A1. Set this to <strong>None</strong> to reunite the
              counts.
            </li>
            <li>
              {office
                ? 'Choose Apply numbers, then save in PowerPoint. Automatic updates run while this pane is open and has no pending edits. Reopen it after making changes with the pane closed.'
                : 'Choose Save a copy to download the numbered presentation. Reopen that copy to keep editing the groups and settings.'}
            </li>
          </ul>
          <p>
            SlideCount only replaces its own page numbers. If PowerPoint’s built-in numbers are on,
            turn them off under Insert → Slide Number.
          </p>
          <div className="modal-actions">
            <a className="link" href={repository} target="_blank" rel="noreferrer">
              GitHub
              <ArrowUpRight />
            </a>
            <button className="button primary" onClick={close}>
              Got it
            </button>
          </div>
        </>
      )}
    </Dialog>
  )
}
