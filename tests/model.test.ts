import { describe, it, expect } from 'vitest'
import {
  changeRules,
  configuration,
  decodeConfiguration,
  decodeRule,
  defaults,
  encodeRule,
  hasMissingBoundary,
  paginate,
  placement,
  directions,
  type Deck,
} from '../src/model'

function fixture(n = 8): Deck {
  return {
    width: 960,
    height: 540,
    enabled: false,
    settings: { ...defaults },
    slides: Array.from({ length: n }, (_, i) => ({
      id: String(i + 1),
      title: 'slide' + i,
      path: '',
      hidden: false,
      group: '',
      excluded: false,
      footers: [],
      nativeNumber: false,
    })),
  }
}
const labels = (d: Deck) => paginate(d).pages.map((p) => p.label)
describe('page totals', () => {
  it('gives three selected slides the same 3/13 label', () => {
    const d = changeRules(fixture(15), ['3', '4', '5'], 'group')
    expect(labels(d).slice(2, 6)).toEqual(['3/13', '3/13', '3/13', '4/13'])
    expect(labels(d).at(-1)).toBe('13/13')
  })
  it('skips hidden pages before counting each section', () => {
    const d = changeRules(fixture(), ['2', '3', '4'], 'group')
    d.slides[1]!.hidden = true
    d.slides[5]!.hidden = true
    d.settings.appendix = '6'
    expect(labels(d)).toEqual(['1/3', '', '2/3', '2/3', '3/3', '', 'A1/2', 'A2/2'])
    d.settings.skipHidden = false
    expect(labels(d)).toEqual(['1/3', '2/3', '2/3', '2/3', '3/3', 'A1/3', 'A2/3', 'A3/3'])
  })
  it('numbers independent groups and separate sections after moves', () => {
    const d = changeRules(fixture(5), ['1', '3', '4', '5'], 'group')
    d.settings.appendix = '4'
    expect(labels(d)).toEqual(['1/2', '2/2', '1/2', 'A1/1', 'A1/1'])
    d.slides.reverse()
    expect(labels(d)).toEqual(['1/1', 'A1/2', 'A1/2', 'A2/2', 'A1/2'])
    d.slides.splice(1, 1)
    expect(hasMissingBoundary(d)).toBe(true)
  })
  it('drops empty groups, title and exclusions from the denominator', () => {
    let d = changeRules(fixture(5), ['2', '3'], 'group')
    d.settings.skipFirst = true
    d.slides[2]!.hidden = true
    d = changeRules(d, ['2'], 'exclude')
    expect(labels(d)).toEqual(['', '', '', '1/2', '2/2'])
    d = changeRules(d, ['2'], 'include')
    expect(labels(d)[1]).toBe('1/3')
    d = changeRules(d, ['2'], 'ungroup')
    expect(d.slides[2]!.group).toBe('')
  })
  it('supports zero visible slides, appendix only and a prefix-free appendix', () => {
    const d = fixture(2)
    d.settings.appendix = '1'
    d.settings.prefix = ''
    expect(labels(d)).toEqual(['1/2', '2/2'])
    d.slides.forEach((s) => (s.hidden = true))
    expect(labels(d)).toEqual(['', ''])
    expect(paginate(d).main + paginate(d).appendix).toBe(0)
  })
  it('preserves compact metadata and refuses unknown versions', () => {
    const d = changeRules(fixture(), ['1', '2'], 'group')
    d.settings.appendix = '1234567890'
    expect(decodeConfiguration(configuration(d.settings, true).toUpperCase())).toEqual({
      settings: d.settings,
      enabled: true,
    })
    expect(decodeRule(encodeRule(d.slides[0]!))).toEqual({
      excluded: false,
      group: d.slides[0]!.group,
    })
    expect(() => decodeRule('2|KEY|0')).toThrow()
    expect(() => decodeConfiguration('1|0|bad')).toThrow()
  })
  it('positions labels within small and unusual slides', () => {
    for (const [width, height] of [
      [72, 72],
      [540, 960],
      [960, 540],
      [4010, 80],
    ] as const)
      for (const anchor of directions) {
        const d = {
          ...fixture(),
          width,
          height,
          settings: { ...defaults, anchor, size: 48, margin: 96 },
        }
        const r = placement(d, 'A1000/2000')
        expect(r.left).toBeGreaterThanOrEqual(0)
        expect(r.top).toBeGreaterThanOrEqual(0)
        expect(r.left + r.width).toBeLessThanOrEqual(width)
        expect(r.top + r.height).toBeLessThanOrEqual(height)
      }
  })
})
