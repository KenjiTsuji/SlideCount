export const directions = ['TL', 'TC', 'TR', 'BL', 'BC', 'BR'] as const
export type Anchor = (typeof directions)[number]

export interface Settings {
  skipHidden: boolean
  skipFirst: boolean
  appendix: string | null
  prefix: 'A' | ''
  anchor: Anchor
  size: number
  margin: number
  color: string
  bold: boolean
  auto: boolean
}

export const defaults: Settings = {
  skipHidden: true,
  skipFirst: false,
  appendix: null,
  prefix: 'A',
  anchor: 'BR',
  size: 14,
  margin: 18,
  color: '#475569',
  bold: false,
  auto: true,
}
export interface Rule {
  group: string
  excluded: boolean
}
export interface Slide extends Rule {
  id: string
  path: string
  title: string
  hidden: boolean
  footers: { id: string; text: string }[]
  nativeNumber: boolean
}
export interface Deck {
  width: number
  height: number
  enabled: boolean
  settings: Settings
  slides: Slide[]
}
export interface Page {
  slide: Slide
  index: number
  appendix: boolean
  reason: 'Hidden' | 'Cover' | 'Excluded' | ''
  current: number
  total: number
  label: string
  groupNumber: number
}

// A group consumes a page at its first *included* member. Nonadjacent
// members may repeat the same number. A group never joins two sections.
export function paginate(deck: Deck) {
  const { settings: s, slides } = deck
  const boundary = slides.findIndex((t) => t.id === s.appendix)
  const main = new Map<string, number>(),
    appendix = new Map<string, number>()
  const counts = new Map<string, number>()
  for (const slide of slides)
    if (slide.group) counts.set(slide.group, 1 + (counts.get(slide.group) ?? 0))
  const groups = new Map<string, number>()
  function next(map: Map<string, number>, key: string) {
    if (!map.has(key)) map.set(key, map.size + 1)
    return map.get(key)!
  }
  const pages: Page[] = slides.map((slide, index) => {
    const inAppendix = boundary >= 0 && index >= boundary
    const reason =
      s.skipHidden && slide.hidden
        ? 'Hidden'
        : s.skipFirst && index === 0
          ? 'Cover'
          : slide.excluded
            ? 'Excluded'
            : ''
    const section = inAppendix ? appendix : main
    const groupNumber = (counts.get(slide.group) ?? 0) > 1 ? next(groups, slide.group) : 0
    const key = slide.group ? 'g' + slide.group : 's' + slide.id
    return {
      slide,
      index,
      appendix: inAppendix,
      reason,
      current: reason ? 0 : next(section, key),
      total: 0,
      label: '',
      groupNumber,
    }
  })
  for (const page of pages) {
    page.total = page.appendix ? appendix.size : main.size
    if (page.current) page.label = (page.appendix ? s.prefix : '') + page.current + '/' + page.total
  }
  return {
    pages,
    main: main.size,
    appendix: appendix.size,
    boundary,
    groups: groups.size,
    numbered: pages.filter((p) => !!p.label).length,
  }
}
export type Plan = ReturnType<typeof paginate>

export function changeRules(
  deck: Deck,
  ids: string[],
  action: 'group' | 'ungroup' | 'exclude' | 'include',
): Deck {
  const chosen = new Set(ids)
  if (action === 'group' && deck.slides.filter((s) => chosen.has(s.id)).length < 2) return deck
  const group =
    action === 'group'
      ? Array.from(crypto.getRandomValues(new Uint8Array(12)), (b) =>
          b.toString(16).padStart(2, '0'),
        )
          .join('')
          .toUpperCase()
      : ''
  const updated = deck.slides.map((slide) => {
    if (!chosen.has(slide.id)) return slide
    if (action === 'group' || action === 'ungroup') return { ...slide, group }
    return { ...slide, excluded: action === 'exclude' }
  })
  const counts = new Map<string, number>()
  for (const slide of updated)
    if (slide.group) counts.set(slide.group, (counts.get(slide.group) ?? 0) + 1)
  return {
    ...deck,
    slides: updated.map((s) => (s.group && counts.get(s.group) === 1 ? { ...s, group: '' } : s)),
  }
}

export function placement(deck: Deck, label: string) {
  const { width: w, height: h, settings: s } = deck
  const horizontal = s.anchor[1]
  const margin = Math.min(s.margin, Math.floor(Math.min(w, h) * 0.18))
  // Allow room for all digits and keep the text inside small custom slides.
  const size = Math.max(
    1,
    Math.min(
      s.size,
      Math.floor((h - 2 * margin) / 1.6),
      Math.floor((w - 2 * margin) / Math.max(2, label.length)),
    ),
  )
  const width = Math.min(w - 2 * margin, Math.ceil(size * Math.max(4.5, label.length * 0.78 + 0.7)))
  const height = Math.ceil(size * 1.55)
  const left =
    horizontal === 'R' ? w - width - margin : horizontal === 'C' ? (w - width) / 2 : margin
  const top = s.anchor[0] === 'T' ? margin : h - height - margin
  const align =
    horizontal === 'R'
      ? ('Right' as const)
      : horizontal === 'C'
        ? ('Center' as const)
        : ('Left' as const)
  return { width, height, left, top, size, align }
}

export const key = {
  configuration: 'SLIDECOUNT_CONFIG',
  rule: 'SLIDECOUNT_RULE',
  footer: 'SLIDECOUNT_FOOTER',
}
export const marker = 'V1'
export const footerName = 'SlideCount page number'

// Uppercase-safe, short values work with Office/VBA tag normalization.
export function configuration(s: Settings, enabled: boolean) {
  return [
    '1',
    +enabled,
    +s.skipHidden,
    +s.skipFirst,
    s.appendix ?? '',
    s.prefix,
    s.anchor,
    s.size,
    s.margin,
    s.color.toUpperCase(),
    +s.bold,
    +s.auto,
  ].join('|')
}
const corrupted = 'SlideCount settings are damaged or from a newer version. No changes were made.'
export function decodeConfiguration(value: string | undefined) {
  if (value === undefined) return { settings: { ...defaults }, enabled: false }
  const f = value.toUpperCase().split('|')
  if (
    f.length !== 12 ||
    f[0] !== '1' ||
    ![1, 2, 3, 10, 11].every((i) => /^[01]$/.test(f[i]!)) ||
    !/^\d{0,10}$/.test(f[4]!) ||
    !['', 'A'].includes(f[5]!) ||
    !directions.includes(f[6] as Anchor) ||
    !/^\d{1,2}$/.test(f[7]!) ||
    Number(f[7]) < 8 ||
    Number(f[7]) > 48 ||
    !/^\d{1,2}$/.test(f[8]!) ||
    Number(f[8]) > 96 ||
    !/^#[0-9A-F]{6}$/.test(f[9]!)
  )
    throw new Error(corrupted)
  const settings: Settings = {
    skipHidden: f[2] === '1',
    skipFirst: f[3] === '1',
    appendix: f[4] || null,
    prefix: f[5] ? 'A' : '',
    anchor: f[6] as Anchor,
    size: Number(f[7]),
    margin: Number(f[8]),
    color: f[9]!,
    bold: f[10] === '1',
    auto: f[11] === '1',
  }
  return { settings, enabled: f[1] === '1' }
}
export function encodeRule(slide: Rule) {
  return slide.group || slide.excluded ? '1|' + slide.group + '|' + +slide.excluded : undefined
}
export function decodeRule(value: string | undefined): Rule {
  if (value === undefined) return { group: '', excluded: false }
  const match = /^1\|([A-Z0-9]{0,32})\|([01])$/.exec(value.toUpperCase())
  if (!match) throw new Error(corrupted)
  return { group: match[1]!, excluded: match[2] === '1' }
}
export function optionsKey(deck: Deck) {
  return JSON.stringify([
    configuration(deck.settings, deck.enabled),
    deck.slides.map((s) => [s.id, encodeRule(s)]),
  ])
}
export function snapshotKey(deck: Deck) {
  return JSON.stringify([
    optionsKey(deck),
    deck.width,
    deck.height,
    deck.slides.map((s) => [s.hidden, s.footers]),
  ])
}
export function matchesPlan(deck: Deck) {
  return paginate(deck).pages.every(({ slide, label }) => {
    const expected = deck.enabled ? label : ''
    return expected
      ? slide.footers.length === 1 && slide.footers[0]!.text === expected
      : !slide.footers.length
  })
}
export function hasMissingBoundary(deck: Deck) {
  return !!deck.settings.appendix && !deck.slides.some((s) => s.id === deck.settings.appendix)
}
