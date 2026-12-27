import { useEffect, useRef, useState } from 'react'
import {
  changeRules,
  optionsKey,
  hasMissingBoundary,
  snapshotKey,
  type Deck,
  type Settings,
} from '../model'
import { saveCopy, type Presentation } from '../pptx/deck'
import * as host from '../office/host'
import { download, example, readFile } from './files'

interface Session {
  file?: Presentation
  sample: boolean
  base: Deck
  draft: Deck
  past: Deck[]
  future: Deck[]
  selected: string[]
  active: string
}

function session(deck: Deck, file?: Presentation, sample = false, ids: string[] = []): Session {
  const selected = ids.filter((id) => deck.slides.some((s) => s.id === id))
  return {
    file,
    sample,
    base: deck,
    draft: deck,
    past: [],
    future: [],
    selected,
    active: selected[0] ?? deck.slides[sample ? 1 : 0]!.id,
  }
}
const demo = () => {
  const file = example()
  return session(file.deck, file, true)
}
const toMessage = (e: unknown) =>
  e instanceof Error && e.message ? e.message : 'Something went wrong. Reload and try again.'
const changed = (s: Session) => optionsKey(s.base) !== optionsKey(s.draft)
const sameSnapshot = (a: Deck, b: Deck) =>
  snapshotKey(a) === snapshotKey(b) &&
  a.slides.every(
    (s, i) => s.title === b.slides[i]?.title && s.nativeNumber === b.slides[i]?.nativeNumber,
  )

export function useEditor(office: boolean) {
  const [state, setState] = useState<Session | null>(() => (office ? null : demo()))
  const [busy, setBusy] = useState('')
  const [error, setError] = useState('')
  const [notice, setNotice] = useState('')
  const [paused, setPaused] = useState(false)
  const ref = useRef(state)
  const working = useRef(false)
  const checking = useRef(false)
  const generation = useRef(0)
  const ready = useRef(false)
  const mark = useRef('')
  const dirty = !!state && changed(state)

  function replace(next: Session) {
    ref.current = next
    setState(next)
  }
  function update(next: Partial<Session>) {
    if (ref.current) replace({ ...ref.current, ...next })
  }

  async function run(label: string, task: () => Promise<void>) {
    if (working.current) return
    working.current = true
    generation.current++
    setBusy(label)
    setNotice('')
    setError('')
    try {
      await task()
    } catch (e) {
      setError(toMessage(e))
      if (office) setPaused(true)
    } finally {
      working.current = false
      setBusy('')
    }
  }
  async function readSelection(explicit = false) {
    const current = ref.current
    if (!current || working.current) return
    try {
      const ids = await host.selectedIds()
      if (working.current || ref.current !== current) return
      if (ids.some((id) => !current.draft.slides.some((s) => s.id === id))) {
        if (explicit) setError('Slides have changed. Reload to include the new slides.')
        return
      }
      if (!ids.length) {
        if (explicit) setNotice('Select slide thumbnails in PowerPoint first.')
        return
      }
      mark.current = ids[0]!
      update({ selected: ids, active: ids[0] })
    } catch {
      if (explicit) setError('Select slides with the checkboxes below.')
    }
  }

  function reload() {
    return run('Reading slides…', async () => {
      if (!ready.current) {
        await host.initialize()
        ready.current = true
      }
      const prev = ref.current
      const { deck, changed: updated } = await host.refresh(() => !document.hidden)
      const ids = await host.selectedIds().catch(() => [])
      const next = session(deck, undefined, false, ids)
      mark.current = next.active
      replace(next)
      setPaused(false)
      if (updated) setNotice('Page numbers updated automatically.')
      else if (prev) setNotice('Presentation reloaded.')
    })
  }

  async function backgroundCheck() {
    const start = ref.current
    if (!start || document.hidden || checking.current || working.current || changed(start)) return
    const sequence = generation.current
    let reserved = false
    const stillCurrent = () =>
      sequence === generation.current && ref.current?.draft === start.draft && !document.hidden
    checking.current = true
    try {
      // Keep the controls interactive during the slow, read-only part. A manual
      // edit or reload cancels this check before it can claim the write lock.
      const { deck, changed: updated } = await host.refresh(() => {
        if (working.current || !stillCurrent()) return false
        reserved = true
        working.current = true
        setBusy('Updating numbers…')
        return true
      })
      const current = ref.current
      if (!current || (!reserved && !stillCurrent())) return
      if (!sameSnapshot(current.base, deck)) {
        const next = session(deck, undefined, false, current.selected)
        if (deck.slides.some((s) => s.id === current.active)) next.active = current.active
        replace(next)
      }
      if (updated) setNotice('Page numbers updated automatically.')
    } catch (e) {
      if (reserved || stillCurrent()) {
        setError(toMessage(e))
        setPaused(true)
      }
    } finally {
      checking.current = false
      if (reserved) {
        working.current = false
        setBusy('')
      }
    }
  }

  useEffect(() => {
    if (office) void reload()
  }, [office])
  const loaded = !!state
  useEffect(() => {
    if (!office || !loaded) return
    let timer: number | undefined
    const sync = () => {
      window.clearTimeout(timer)
      timer = window.setTimeout(() => void readSelection(), 160)
    }
    const unbind = host.listenSelection(sync)
    return () => {
      window.clearTimeout(timer)
      unbind()
    }
  }, [office, loaded])

  const auto =
    office &&
    !!state?.draft.settings.auto &&
    state.base.enabled &&
    !dirty &&
    !paused &&
    !hasMissingBoundary(state.draft)
  useEffect(() => {
    if (!auto) return
    const check = () => void backgroundCheck()
    const timer = window.setInterval(check, host.pollDelay())
    document.addEventListener('visibilitychange', check)
    return () => {
      window.clearInterval(timer)
      document.removeEventListener('visibilitychange', check)
    }
  }, [auto, state?.base])
  useEffect(() => {
    if (!notice) return
    const timer = window.setTimeout(() => setNotice(''), 4400)
    return () => window.clearTimeout(timer)
  }, [notice])

  async function open(file?: File) {
    await run('Opening presentation…', async () => {
      if (file) {
        const data = await readFile(file)
        replace(session(data.deck, data))
      } else replace(demo())
      mark.current = ''
    })
  }
  async function commit(enabled = true) {
    const s = ref.current
    if (!s) return
    await run(office ? 'Updating PowerPoint…' : 'Preparing copy…', async () => {
      if (office) {
        const deck = await host.apply(s.base, s.draft, enabled)
        update({ base: deck, draft: deck, past: [], future: [] })
        setPaused(false)
        setNotice(
          enabled
            ? 'Page numbers applied. Save the presentation in PowerPoint.'
            : 'SlideCount numbers removed. Numbering rules are saved.',
        )
      } else if (s.file) {
        const { file, bytes } = saveCopy(s.file, s.draft, enabled)
        const name = download(bytes, file.name, enabled)
        update({ base: file.deck, draft: file.deck, file, past: [], future: [] })
        setNotice('Copy ready · ' + name)
      }
    })
  }
  function edit(draft: Deck) {
    const s = ref.current
    if (!s || working.current || optionsKey(draft) === optionsKey(s.draft)) return
    setNotice('')
    update({ draft, past: [...s.past.slice(-49), s.draft], future: [] })
  }
  function settings(patch: Partial<Settings>) {
    const d = ref.current?.draft
    if (d) edit({ ...d, settings: { ...d.settings, ...patch } })
  }
  function rules(action: Parameters<typeof changeRules>[2]) {
    const s = ref.current
    if (s) edit(changeRules(s.draft, s.selected, action))
  }
  function step(redo = false) {
    const s = ref.current
    if (!s || working.current) return
    const from = redo ? s.future : s.past
    const next = from.at(-1)
    if (!next) return
    update({
      draft: next,
      past: redo ? [...s.past, s.draft] : s.past.slice(0, -1),
      future: redo ? s.future.slice(0, -1) : [...s.future, s.draft],
    })
    setNotice('')
  }

  function toggle(id: string, shift = false) {
    const s = ref.current
    if (!s || working.current) return
    const ids = s.draft.slides.map((item) => item.id)
    const from = ids.indexOf(mark.current),
      to = ids.indexOf(id)
    const items = shift && from >= 0 ? ids.slice(Math.min(from, to), Math.max(from, to) + 1) : [id]
    const selected = new Set(s.selected)
    const add = shift || !selected.has(id)
    for (const item of items)
      if (add) selected.add(item)
      else selected.delete(item)
    if (!shift || from < 0) mark.current = id
    update({ selected: Array.from(selected), active: id })
  }
  function focus(id: string) {
    if (working.current) return
    mark.current = id
    update({ active: id })
    if (office)
      void host
        .selectSlide(id)
        .catch(() => setError('PowerPoint could not select this slide. Reload the presentation.'))
  }
  function selectAll(all: boolean) {
    const s = ref.current
    if (s && !working.current)
      update({ selected: all ? s.draft.slides.map((slide) => slide.id) : [] })
  }
  return {
    state,
    busy,
    error,
    notice,
    dirty,
    auto,
    paused,
    reload,
    open,
    commit,
    settings,
    rules,
    step,
    toggle,
    focus,
    selectAll,
    readSelection,
    clearError: () => setError(''),
    clearNotice: () => setNotice(''),
  }
}
export type Editor = ReturnType<typeof useEditor>
