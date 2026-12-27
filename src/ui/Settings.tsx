import { useEffect, useState, type CSSProperties } from 'react'
import {
  Bold,
  Check,
  ChevronDown,
  ChevronLeft,
  ChevronRight,
  Eye,
  Palette,
  SlidersHorizontal,
} from 'lucide-react'
import {
  directions,
  hasMissingBoundary,
  placement,
  type Anchor,
  type Deck,
  type Page,
  type Plan,
  type Settings,
} from '../model'
import { thumbnail } from './files'
import type { Editor } from './useEditor'

function Switch({ label, on, toggle }: { label: string; on: boolean; toggle: () => void }) {
  return (
    <button type="button" className="switch-row" role="switch" aria-checked={on} onClick={toggle}>
      <span>{label}</span>
      <span className="switch" aria-hidden="true" />
    </button>
  )
}
function NumberInput({
  label,
  value,
  min,
  max,
  onChange,
}: {
  label: string
  value: number
  min: number
  max: number
  onChange: (n: number) => void
}) {
  const [text, setText] = useState(String(value))
  useEffect(() => {
    setText(String(value))
  }, [value])
  return (
    <label className="numeric">
      <span>{label}</span>
      <span className="field">
        <input
          type="number"
          min={min}
          max={max}
          step="1"
          inputMode="numeric"
          aria-label={label}
          value={text}
          onChange={(e) => {
            const raw = e.target.value
            setText(raw)
            const n = Number(raw)
            if (raw !== '' && Number.isInteger(n) && n >= min && n <= max) onChange(n)
          }}
          onBlur={() => setText(String(value))}
          onKeyDown={(e) => {
            if (e.key === 'Enter') e.currentTarget.blur()
          }}
        />
        <span aria-hidden="true">pt</span>
      </span>
    </label>
  )
}
const names: Record<Anchor, string> = {
  TL: 'Top left',
  TC: 'Top center',
  TR: 'Top right',
  BL: 'Bottom left',
  BC: 'Bottom center',
  BR: 'Bottom right',
}
const swatches = [
  ['Ink', '#203D39'],
  ['Slate', '#475569'],
  ['Black', '#111827'],
  ['White', '#FFFFFF'],
  ['Teal', '#087E65'],
  ['Indigo', '#4F46B9'],
] as const
function Appearance({ s, change }: { s: Settings; change: Editor['settings'] }) {
  return (
    <div className="format section">
      <h3>
        <Palette />
        Appearance
      </h3>
      <div className="format-controls">
        <div className="anchor" role="group" aria-label="Number position">
          <span>Position</span>
          <div className="positions">
            {directions.map((d) => (
              <button
                key={d}
                aria-label={names[d]}
                title={names[d]}
                aria-pressed={s.anchor === d}
                onClick={() => change({ anchor: d })}
              >
                <i />
              </button>
            ))}
          </div>
        </div>
        <NumberInput
          label="Size"
          value={s.size}
          min={8}
          max={48}
          onChange={(size) => change({ size })}
        />
        <NumberInput
          label="Margin"
          value={s.margin}
          min={0}
          max={96}
          onChange={(margin) => change({ margin })}
        />
      </div>
      <div className="colors" role="group" aria-label="Text color">
        {swatches.map(([name, color]) => (
          <button
            key={color}
            title={name}
            aria-label={name}
            aria-pressed={s.color === color}
            style={{ backgroundColor: color, color: color === '#FFFFFF' ? '#203D39' : 'white' }}
            onClick={() => change({ color })}
          >
            {s.color === color && <Check />}
          </button>
        ))}
        <label
          className={'picker' + (swatches.some(([, color]) => s.color === color) ? '' : ' chosen')}
          title="Custom color"
        >
          <span
            style={{
              backgroundColor: swatches.some(([, color]) => s.color === color) ? 'white' : s.color,
            }}
          />
          <input
            type="color"
            aria-label="Custom color"
            value={s.color}
            onChange={(e) => change({ color: e.target.value.toUpperCase() })}
          />
        </label>
        <button
          className="bold"
          aria-label="Bold"
          aria-pressed={s.bold}
          title="Bold"
          onClick={() => change({ bold: !s.bold })}
        >
          <Bold />
        </button>
      </div>
    </div>
  )
}
function Preview({
  deck,
  plan,
  page,
  sample,
  focus,
}: {
  deck: Deck
  plan: Plan
  page: Page
  sample: boolean
  focus: Editor['focus']
}) {
  const rect = placement(deck, page.label)
  const x =
    rect.left + (rect.align === 'Right' ? rect.width : rect.align === 'Center' ? rect.width / 2 : 0)
  const i = page.index
  const ratio = deck.width / deck.height
  const art = sample ? thumbnail(i) : undefined
  return (
    <div className="preview section">
      <div className="preview-head">
        <h3>
          <Eye />
          Preview
          {!sample && page.label && <span className="label-example">{page.label}</span>}
        </h3>
        <div className="preview-nav">
          <button
            className="icon"
            title="Previous slide"
            aria-label="Previous slide"
            disabled={!i}
            onClick={() => focus(plan.pages[i - 1]!.slide.id)}
          >
            <ChevronLeft />
          </button>
          <span>Slide {i + 1}</span>
          <button
            className="icon"
            title="Next slide"
            aria-label="Next slide"
            disabled={i === plan.pages.length - 1}
            onClick={() => focus(plan.pages[i + 1]!.slide.id)}
          >
            <ChevronRight />
          </button>
        </div>
      </div>
      <div className="preview-surface">
        <svg
          role="img"
          aria-label={'Slide ' + (i + 1) + ' · ' + (page.label || 'No number')}
          className="slide-preview"
          viewBox={'0 0 ' + deck.width + ' ' + deck.height}
          style={{ '--ratio': ratio } as CSSProperties}
        >
          {art ? (
            <image href={art} width={deck.width} height={deck.height} />
          ) : (
            <g>
              <rect width="100%" height="100%" fill="#fff" />
              {page.label && (
                <rect
                  x={rect.left}
                  y={rect.top}
                  width={rect.width}
                  height={rect.height}
                  rx={rect.size * 0.28}
                  fill={deck.settings.color === '#FFFFFF' ? '#506269' : '#cbeee1'}
                />
              )}
            </g>
          )}
          {page.label && (
            <text
              className="footer-sample"
              x={x}
              y={rect.top + rect.height / 2 + rect.size * 0.34}
              fill={deck.settings.color}
              fontFamily="Arial, sans-serif"
              fontWeight={deck.settings.bold ? 700 : 400}
              fontSize={rect.size}
              textAnchor={
                rect.align === 'Right' ? 'end' : rect.align === 'Center' ? 'middle' : 'start'
              }
            >
              {page.label}
            </text>
          )}
        </svg>
        {!art && (
          <span className="preview-title" dir="auto">
            {page.label ? page.slide.title : 'No number · ' + page.reason}
          </span>
        )}
      </div>
    </div>
  )
}

export function SettingsPanel({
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
  const { draft: deck, sample } = editor.state!
  const { settings: s, slides } = deck
  const change = editor.settings
  return (
    <aside className="settings card" aria-label="Page settings">
      <Preview deck={deck} plan={plan} page={page} sample={sample} focus={editor.focus} />
      <div className="numbering section">
        <h3>
          <SlidersHorizontal />
          Numbering
        </h3>
        <Switch
          label="Skip hidden slides"
          on={s.skipHidden}
          toggle={() => change({ skipHidden: !s.skipHidden })}
        />
        <Switch
          label="Skip first slide"
          on={s.skipFirst}
          toggle={() => change({ skipFirst: !s.skipFirst })}
        />
        <label className="select-row">
          Appendix starts at
          <span className="select">
            <select
              aria-label="Appendix starts at"
              value={s.appendix ?? ''}
              onChange={(e) => change({ appendix: e.target.value || null })}
            >
              <option value="">None</option>
              {hasMissingBoundary(deck) && (
                <option value={s.appendix!} disabled>
                  Deleted
                </option>
              )}
              {slides.map((slide, i) => (
                <option key={slide.id} value={slide.id} title={slide.title}>
                  Slide {i + 1}
                </option>
              ))}
            </select>
            <ChevronDown />
          </span>
        </label>
        {s.appendix && (
          <Switch
            label="Add “A” to appendix numbers"
            on={s.prefix === 'A'}
            toggle={() => change({ prefix: s.prefix ? '' : 'A' })}
          />
        )}
        {office && (
          <>
            <Switch
              label="Update automatically"
              on={s.auto}
              toggle={() => change({ auto: !s.auto })}
            />
            <p className="helper">
              After applying, keep this pane open to update numbers as slides change.
            </p>
          </>
        )}
      </div>
      <Appearance s={s} change={change} />
    </aside>
  )
}
