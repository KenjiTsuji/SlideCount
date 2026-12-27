import { Fragment, useEffect, useRef, type MouseEvent } from 'react'
import {
  Ban,
  Bookmark,
  BookmarkMinus,
  CheckCircle2,
  EyeOff,
  Link2,
  Link2Off,
  MousePointer2,
  Presentation,
  Redo2,
  Undo2,
} from 'lucide-react'
import type { Page, Plan } from '../model'
import { thumbnail } from './files'
import type { Editor } from './useEditor'

function Status({ page }: { page: Page }) {
  return (
    <span className="badges">
      {page.groupNumber > 0 && (
        <span className="badge group" title={'Group ' + page.groupNumber}>
          <Link2 />
          <span>Group </span>
          {page.groupNumber}
        </span>
      )}
      {page.slide.hidden && (
        <span className="badge hidden">
          <EyeOff />
          Hidden
        </span>
      )}
      {page.slide.excluded && (
        <span className="badge hidden">
          <Ban />
          Excluded
        </span>
      )}
      {page.reason === 'Cover' && !page.slide.excluded && (
        <span className="badge hidden">Cover</span>
      )}
    </span>
  )
}
function Undo({ editor }: { editor: Editor }) {
  const s = editor.state!
  return (
    <div className="history">
      <button
        className="icon"
        title="Undo"
        aria-label="Undo"
        disabled={!s.past.length}
        onClick={() => editor.step()}
      >
        <Undo2 />
      </button>
      <button
        className="icon"
        title="Redo"
        aria-label="Redo"
        disabled={!s.future.length}
        onClick={() => editor.step(true)}
      >
        <Redo2 />
      </button>
    </div>
  )
}
export { Undo }
export function SlideList({
  editor,
  plan,
  office,
  page,
}: {
  editor: Editor
  plan: Plan
  office: boolean
  page: Page
}) {
  const { draft, selected, active, sample } = editor.state!
  const selectedIds = new Set(selected)
  const items = draft.slides.filter((s) => selectedIds.has(s.id))
  const included = items.length > 0 && items.every((s) => s.excluded)
  const all = selected.length === plan.pages.length
  const some = selected.length > 0
  const anchor = items.length === 1 ? items[0]! : page.slide
  const isStart = anchor.id === draft.settings.appendix
  const position = draft.slides.findIndex((s) => s.id === anchor.id) + 1
  const startText = isStart ? 'Clear appendix' : 'Start appendix at slide ' + position
  const list = useRef<HTMLDivElement>(null)
  const selectAll = useRef<HTMLInputElement>(null)
  useEffect(() => {
    if (selectAll.current) selectAll.current.indeterminate = some && !all
  }, [some, all])
  useEffect(() => {
    if (!office || !list.current) return
    const row = list.current.querySelector<HTMLElement>('.active')
    if (row && row.offsetParent) row.scrollIntoView({ block: 'nearest' })
  }, [active, office])
  function click(id: string, e: MouseEvent) {
    if (e.metaKey || e.ctrlKey || e.shiftKey) editor.toggle(id, e.shiftKey)
    else editor.focus(id)
  }
  const twoSections =
    plan.pages.some((p) => selectedIds.has(p.slide.id) && p.appendix) &&
    plan.pages.some((p) => selectedIds.has(p.slide.id) && !p.appendix)
  return (
    <section className="slides card" aria-label="Slides">
      <div className="list-head">
        <h2>Slides{some && <span className="selection-count">{selected.length} selected</span>}</h2>
        {office && (
          <button
            className="link small"
            title="Read the selected slide thumbnails in PowerPoint"
            onClick={() => void editor.readSelection(true)}
          >
            <MousePointer2 />
            Use selection
          </button>
        )}
        {!office && <Undo editor={editor} />}
      </div>
      <div className="toolbar">
        <button
          className="tool"
          disabled={items.length < 2}
          onClick={() => editor.rules('group')}
          title="Count the checked slides as one page"
        >
          <Link2 />
          Group
        </button>
        <button
          className="tool"
          disabled={!items.some((s) => s.group)}
          onClick={() => editor.rules('ungroup')}
          title="Give the checked slides individual numbers"
        >
          <Link2Off />
          Ungroup
        </button>
        <button
          className="tool"
          disabled={!some}
          onClick={() => editor.rules(included ? 'include' : 'exclude')}
          title={
            included ? 'Restore these slides to the count' : 'Leave these slides out of the count'
          }
        >
          {included ? (
            <>
              <CheckCircle2 />
              Include
            </>
          ) : (
            <>
              <Ban />
              Exclude
            </>
          )}
        </button>
        <button
          className="tool boundary-button"
          onClick={() => editor.settings({ appendix: isStart ? null : anchor.id })}
          title={startText}
          aria-label={startText}
        >
          {isStart ? <BookmarkMinus /> : <Bookmark />}
          <span>{isStart ? 'Clear appendix' : 'Start appendix'}</span>
        </button>
      </div>
      {twoSections && (
        <p className="helper group-hint">
          Groups count once in each section. Main and appendix pages have separate totals.
        </p>
      )}
      <div className="slide-grid labels">
        <input
          ref={selectAll}
          className="check"
          type="checkbox"
          aria-label="Select all slides"
          title="Select all slides"
          checked={all}
          onChange={() => editor.selectAll(!all)}
        />
        <span className="index">#</span>
        <span className="heading">Slide</span>
        <span className="num">Page</span>
      </div>
      <div className="rows" ref={list} role="list">
        {plan.pages.map((p) => {
          const { slide: s, index: i, groupNumber: g } = p
          const isActive = active === s.id
          const checked = selectedIds.has(s.id)
          const grouped = g !== 0
          const joinPrev = grouped && plan.pages[i - 1]?.groupNumber === g && plan.boundary !== i
          const joinNext =
            grouped && plan.pages[i + 1]?.groupNumber === g && plan.boundary !== i + 1
          return (
            <Fragment key={s.id}>
              {plan.boundary === i && (
                <div className="boundary">
                  <Bookmark />
                  Appendix{' '}
                  <span>
                    {plan.appendix} {plan.appendix === 1 ? 'page' : 'pages'}
                  </span>
                </div>
              )}
              <div
                role="listitem"
                className={[
                  'slide-grid',
                  'row',
                  isActive ? 'active' : '',
                  checked ? 'selected' : '',
                  p.appendix ? 'appendix' : '',
                  p.reason ? 'skipped' : '',
                  grouped ? 'grouped' : '',
                  joinPrev ? 'join-prev' : '',
                  joinNext ? 'join-next' : '',
                ].join(' ')}
                data-slide={i + 1}
              >
                <input
                  className="check"
                  type="checkbox"
                  aria-label={'Select slide ' + (i + 1)}
                  checked={checked}
                  onChange={(e) =>
                    editor.toggle(s.id, (e.nativeEvent as globalThis.MouseEvent).shiftKey)
                  }
                />
                <button
                  className="row-focus"
                  onClick={(e) => click(s.id, e)}
                  title={s.title}
                  aria-current={isActive ? 'true' : undefined}
                  aria-label={
                    (office ? 'Go to slide ' : 'Preview slide ') + (i + 1) + ' · ' + s.title
                  }
                >
                  <span className="index">{i + 1}</span>
                  {sample ? (
                    <img className="thumb" src={thumbnail(i)} alt="" />
                  ) : (
                    !office && (
                      <span className="thumb placeholder">
                        <Presentation />
                      </span>
                    )
                  )}
                  <span className="row-info">
                    <span className="slide-name" dir="auto">
                      {s.title}
                    </span>
                    <Status page={p} />
                  </span>
                </button>
                <span
                  className="num"
                  data-page={p.label || ''}
                  aria-label={p.label || 'Skipped: ' + p.reason}
                >
                  {p.label || '—'}
                </span>
              </div>
            </Fragment>
          )
        })}
      </div>
      <div className="list-foot">
        <span>
          {some ? (
            <button className="link" onClick={() => editor.selectAll(false)}>
              Clear selection
            </button>
          ) : (
            'Select two or more slides to group them.'
          )}
        </span>
        <span>{plan.pages.length - plan.numbered} skipped</span>
      </div>
    </section>
  )
}
