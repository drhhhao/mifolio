import { createIdentifier, ICommandService, LocaleService, numfmt } from '@univerjs/core'
import type { IFilterColumn } from '@univerjs/preset-sheets-filter'
import { FilterBy, type FilterModel } from '@univerjs/sheets-filter'
import { SheetsUIPart } from '@univerjs/sheets-ui'
import { ComponentContainer, ComponentManager, useComponentsOfPart } from '@univerjs/ui'
import { type ComponentType, useEffect, useRef, useState } from 'react'
import {
  buildFilterValueTree,
  filterModelFor,
  type FilterPage,
  type FilterValueSource,
  type FilterValueTreeInput,
  isLargeFilterSheet,
  readLargeFilterPage,
} from './large-filter'
import {
  type AverageFilterMode,
  buildValuesFilterColumn,
  DYNAMIC_DATE_FILTER_OPTIONS,
  type DynamicDateFilterKind,
  evaluateAverageFilter,
  evaluateDynamicDateFilter,
  evaluateTop10Filter,
  type FilterRowValue,
  type SortByColorSpec,
  type Top10Criteria,
  type Top10Direction,
  type Top10Unit,
} from './filter-enhancements'
import type { LazyWorkbookState, UniverRuntime, UniverWorksheet } from './univer-state'
import { largeFilterSelectValuesMessage } from './i18n/large-filter'
import { t as appText } from './i18n/locale'
import { formatNumberForDisplay } from './numfmt-fix'
import { normalizeHexColor } from './selection-format'
import { SheetsChevron, SheetsCollapse } from './SheetsMotion'
import { SpringTabTrack } from './SpringTabTrack'
import './LargeFilterPanel.css'

const PANEL_KEY = 'FILTER_PANEL_POPUP'
const VALUES_SERVICE = 'sheets-filter.generate-filter-values.service'
const CHANGE_BY = 'sheet.operation.apply-filter'
const CLOSE_PANEL = 'sheet.operation.close-filter-panel'
const PAGE_SIZE = 200
// Excel's checklist limits the number of distinct items it offers at once.
const MAX_BULK_VALUES = 10_000

interface Target {
  state: LazyWorkbookState
  model: FilterModel
  column: number
  apply: (criteria: IFilterColumn | null) => Promise<void>
  onSortByColor?: (spec: SortByColorSpec) => void | Promise<void>
}

interface StockValueParams {
  subUnitId: string
  iterateRange: FilterValueTreeInput['iterateRange']
  filters: boolean
  filterColumn?: { filterBy?: number; filteredOutRows?: ReadonlySet<number> | null }
  alreadyChecked: string[]
  blankChecked: boolean
  filteredOutRowsByOtherColumns: number[]
}

interface Installed {
  target?: Target
}
const installations = new WeakMap<UniverRuntime, Installed>()
const patchedModels = new WeakSet<FilterModel>()

/** Reusable Excel-parity filter enhancements bar: Sort by Color, Top 10,
 * Above/Below Average, and Dynamic Date Filters. */
export function FilterEnhancementsMenu({
  cellColors,
  fontColors,
  busy = false,
  onSortByColor,
  onApplyTop10,
  onApplyAverage,
  onApplyDynamicDate,
}: {
  readonly cellColors: readonly string[]
  readonly fontColors: readonly string[]
  readonly busy?: boolean
  readonly onSortByColor?: ((spec: SortByColorSpec) => void) | undefined
  readonly onApplyTop10: (criteria: Top10Criteria) => void
  readonly onApplyAverage: (mode: AverageFilterMode) => void
  readonly onApplyDynamicDate: (kind: DynamicDateFilterKind) => void
}): React.JSX.Element {
  const [openSection, setOpenSection] = useState<'none' | 'color' | 'top10' | 'date'>('none')
  const [top10Dir, setTop10Dir] = useState<Top10Direction>('top')
  const [top10Count, setTop10Count] = useState<number>(10)
  const [top10Unit, setTop10Unit] = useState<Top10Unit>('items')

  const toggleSection = (section: 'color' | 'top10' | 'date'): void => {
    setOpenSection((prev) => (prev === section ? 'none' : section))
  }

  const hasColors = cellColors.length > 0 || fontColors.length > 0

  return (
    <div className="lfp-enhancements" aria-label="Advanced filter and sort tools">
      <div className="lfp-section-row">
        {hasColors && onSortByColor && (
          <button
            type="button"
            className={`lfp-chip-btn ${openSection === 'color' ? 'active' : ''}`}
            aria-expanded={openSection === 'color'}
            disabled={busy}
            onClick={() => toggleSection('color')}
          >
            <SheetsChevron open={openSection === 'color'} />
            Sort by Color
          </button>
        )}
        <button
          type="button"
          className={`lfp-chip-btn ${openSection === 'top10' ? 'active' : ''}`}
          aria-expanded={openSection === 'top10'}
          disabled={busy}
          onClick={() => toggleSection('top10')}
        >
          <SheetsChevron open={openSection === 'top10'} />
          Top 10…
        </button>
        <button
          type="button"
          className="lfp-chip-btn"
          disabled={busy}
          onClick={() => onApplyAverage('above')}
        >
          Above Avg
        </button>
        <button
          type="button"
          className="lfp-chip-btn"
          disabled={busy}
          onClick={() => onApplyAverage('below')}
        >
          Below Avg
        </button>
        <button
          type="button"
          className={`lfp-chip-btn ${openSection === 'date' ? 'active' : ''}`}
          aria-expanded={openSection === 'date'}
          disabled={busy}
          onClick={() => toggleSection('date')}
        >
          <SheetsChevron open={openSection === 'date'} />
          Date Filters…
        </button>
      </div>

      {hasColors && onSortByColor && (
        <SheetsCollapse open={openSection === 'color'}>
          <div className="lfp-subpanel" aria-label="Sort by Color">
            {cellColors.length > 0 && (
              <>
                <span className="lfp-color-group-label">Cell Fill Color (On Top)</span>
                <div className="lfp-color-swatches">
                  {cellColors.map((hex) => (
                    <button
                      key={`fill-${hex}`}
                      type="button"
                      className="lfp-color-swatch-btn"
                      onClick={() =>
                        onSortByColor({ kind: 'cellColor', color: hex, position: 'top' })
                      }
                    >
                      <span className="lfp-color-dot" style={{ backgroundColor: hex }} />
                      {hex}
                    </button>
                  ))}
                </div>
              </>
            )}
            {fontColors.length > 0 && (
              <>
                <span className="lfp-color-group-label">Font Color (On Top)</span>
                <div className="lfp-color-swatches">
                  {fontColors.map((hex) => (
                    <button
                      key={`font-${hex}`}
                      type="button"
                      className="lfp-color-swatch-btn"
                      onClick={() =>
                        onSortByColor({ kind: 'fontColor', color: hex, position: 'top' })
                      }
                    >
                      <span className="lfp-color-dot" style={{ backgroundColor: hex }} />
                      {hex}
                    </button>
                  ))}
                </div>
              </>
            )}
          </div>
        </SheetsCollapse>
      )}

      <SheetsCollapse open={openSection === 'top10'}>
        <div className="lfp-subpanel" aria-label="Top 10 AutoFilter">
          <div className="lfp-top10-controls">
            <select
              aria-label="Top or Bottom"
              value={top10Dir}
              onChange={(e) => setTop10Dir(e.target.value as Top10Direction)}
            >
              <option value="top">Top</option>
              <option value="bottom">Bottom</option>
            </select>
            <input
              type="number"
              min={1}
              max={top10Unit === 'percent' ? 100 : 10_000}
              aria-label="Top 10 Count"
              value={top10Count}
              onChange={(e) => setTop10Count(Math.max(1, Number(e.target.value) || 1))}
            />
            <select
              aria-label="Items or Percent"
              value={top10Unit}
              onChange={(e) => setTop10Unit(e.target.value as Top10Unit)}
            >
              <option value="items">Items</option>
              <option value="percent">Percent</option>
            </select>
            <button
              type="button"
              className="lfp-chip-btn active"
              disabled={busy}
              onClick={() =>
                onApplyTop10({ direction: top10Dir, count: top10Count, unit: top10Unit })
              }
            >
              Apply
            </button>
          </div>
        </div>
      </SheetsCollapse>

      <SheetsCollapse open={openSection === 'date'}>
        <div className="lfp-subpanel" aria-label="Dynamic Date Filters">
          <div className="lfp-date-grid">
            {DYNAMIC_DATE_FILTER_OPTIONS.map((opt) => (
              <button
                key={opt.kind}
                type="button"
                className="lfp-chip-btn"
                disabled={busy}
                onClick={() => onApplyDynamicDate(opt.kind)}
              >
                {opt.label}
              </button>
            ))}
          </div>
        </div>
      </SheetsCollapse>
    </div>
  )
}

/** Reuse Univer's anchored popup, permission checks, sort actions and
 * condition editor. Only the streamed value checklist needs a new view. */
export function prepareLargeFilterPanel(
  runtime: UniverRuntime,
  ref: { current: LazyWorkbookState | null },
  target: Target,
): void {
  const installed = installations.get(runtime)
  if (installed) {
    installed.target = target
    return
  }
  const injector = runtime.univer.__getInjector()
  const manager = injector.get(ComponentManager)
  const Stock = manager.get(PANEL_KEY) as ComponentType<Record<string, unknown>> | undefined
  if (!Stock) return

  // Univer keeps this identifier private; redi returns the registered token
  // when called with the same name (and logs that it already exists).
  const log = console.error
  let identifier
  try {
    console.error = () => undefined
    identifier = createIdentifier(VALUES_SERVICE)
  } finally {
    console.error = log
  }
  if (injector.has(identifier)) return
  const locale = injector.get(LocaleService)
  const commands = injector.get(ICommandService)
  const setup: Installed = { target }

  injector.add([
    identifier,
    {
      useValue: {
        async getFilterValues(params: StockValueParams) {
          const workbook = runtime.univerAPI.getActiveWorkbook()
          const sheet = workbook?.getSheetBySheetId(params.subUnitId)
          const state = ref.current
          // The stock controller constructs its value model even when our
          // checklist is displayed. Do not make it walk a million grid rows.
          if (!workbook || !sheet || (state && isLargeFilterSheet(state, params.subUnitId))) {
            return { filterTreeItems: [], filterTreeMapCache: new Map() }
          }
          return buildFilterValueTree({
            source: sheet.getSheet() as unknown as FilterValueSource,
            iterateRange: params.iterateRange,
            styles: workbook.getWorkbook().getStyles(),
            filteredOutRowsByOtherColumns: new Set(params.filteredOutRowsByOtherColumns),
            hasFilters: params.filters,
            filterBy: params.filterColumn?.filterBy,
            filteredOutCount: params.filterColumn?.filteredOutRows?.size ?? 0,
            alreadyChecked: new Set(params.alreadyChecked),
            blankChecked: params.blankChecked,
            t: (key) => locale.t(key),
          })
        },
      },
    },
  ])
  manager.delete(PANEL_KEY)
  manager.register(PANEL_KEY, function StreamedFilterPopup(props: Record<string, unknown>) {
    const active = setup.target
    if (
      !active ||
      ref.current !== active.state ||
      runtime.univerAPI.getActiveWorkbook()?.getActiveSheet()?.getSheetId() !==
        active.model.subUnitId
    ) {
      return <Stock {...props} />
    }
    return (
      <FilterModes
        key={`${active.model.subUnitId}:${active.column}`}
        target={active}
        commands={commands}
        locale={locale}
        stock={<Stock {...props} />}
      />
    )
  })
  commands.onCommandExecuted(({ id }) => {
    if (id === CLOSE_PANEL) delete setup.target
  })
  installations.set(runtime, setup)
}

export function streamedFilterTarget(
  runtime: UniverRuntime,
  state: LazyWorkbookState,
  sheet: UniverWorksheet,
  column: number,
  apply: Target['apply'],
  onSortByColor?: Target['onSortByColor'],
): Target | undefined {
  const model = filterModelFor(runtime, sheet)
  if (!model) return
  if (!patchedModels.has(model)) {
    // Native aggregation applies the other columns' criteria itself. The
    // placeholder model does not need a JS copy of every excluded row.
    model.getFilteredOutRowsExceptCol = () => new Set()
    patchedModels.add(model)
  }
  return { state, model, column, apply, ...(onSortByColor ? { onSortByColor } : {}) }
}

function FilterModes({
  target,
  stock,
  commands,
  locale,
}: {
  target: Target
  stock: React.ReactNode
  commands: ICommandService
  locale: LocaleService
}) {
  const filter = target.model.getFilterColumn(target.column)?.getColumnData()
  const [mode, setMode] = useState(
    filter?.customFilters
      ? FilterBy.CONDITIONS
      : filter?.colorFilters
        ? FilterBy.COLORS
        : FilterBy.VALUES,
  )
  useEffect(() => {
    const listener = commands.onCommandExecuted(({ id, params }) => {
      if (id === CHANGE_BY) setMode((params as { filterBy: FilterBy }).filterBy)
    })
    return () => listener.dispose()
  }, [commands])
  if (mode !== FilterBy.VALUES) return stock
  return <ValuesPanel target={target} commands={commands} locale={locale} />
}

interface Selection {
  all: boolean
  values: ReadonlySet<string>
}
const selected = (selection: Selection, text: string) =>
  selection.all !== selection.values.has(text)

function ValuesPanel({
  target,
  commands,
  locale,
}: {
  target: Target
  commands: ICommandService
  locale: LocaleService
}) {
  const { state, model, column } = target
  const t = (key: string) => locale.t(`sheets-filter-ui.panel.${key}`)
  const toggleLabel = t('select-all')
  const criteria = model.getFilterColumn(column)?.getColumnData()
  const [selection, setSelection] = useState<Selection>(() => ({
    all: !criteria,
    values: new Set([
      ...(criteria?.filters?.filters ?? []),
      ...(criteria?.filters?.blank ? [''] : []),
    ]),
  }))
  const [query, setQuery] = useState('')
  const [offset, setOffset] = useState(0)
  const [result, setResult] = useState<{ query: string; offset: number; page: FilterPage }>()
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const [selectedBy, setSelectedBy] = useState<FilterBy>(FilterBy.VALUES)
  const mounted = useRef(true)
  const allBox = useRef<HTMLInputElement>(null)
  const list = useRef<HTMLDivElement>(null)
  const components = useComponentsOfPart(SheetsUIPart.FILTER_PANEL_EMBED_POINT)
  const close = () => void commands.executeCommand(CLOSE_PANEL)
  const page = result?.query === query && result.offset === offset ? result.page : undefined

  // Collect fill/font colors observed on the current streamed value page.
  const pageCellColors: string[] = []
  const pageFontColors: string[] = []
  if (page) {
    const bgSeen = new Set<string>()
    const fgSeen = new Set<string>()
    for (const item of page.values) {
      if (item.styleIndex === undefined) continue
      const style = state.file.styles[item.styleIndex]
      const bg = normalizeHexColor(style?.fillColor ?? null)
      if (bg && !bgSeen.has(bg)) {
        bgSeen.add(bg)
        pageCellColors.push(bg)
      }
      const fg = normalizeHexColor(style?.fontColor ?? null)
      if (fg && !fgSeen.has(fg)) {
        fgSeen.add(fg)
        pageFontColors.push(fg)
      }
    }
  }

  useEffect(() => {
    mounted.current = true
    return () => {
      mounted.current = false
    }
  }, [])
  useEffect(() => {
    let active = true
    const request = async () => {
      try {
        const page = await readLargeFilterPage(
          state,
          model,
          column,
          query,
          offset,
          PAGE_SIZE,
          () => active,
        )
        if (active && page) setResult({ query, offset, page })
      } catch (error: unknown) {
        if (active) setError(String(error))
      }
    }
    const timer = setTimeout(() => void request(), query ? 150 : 0)
    return () => {
      active = false
      clearTimeout(timer)
    }
  }, [state, model, column, query, offset])
  useEffect(() => {
    if (allBox.current) allBox.current.indeterminate = selection.values.size > 0
  }, [selection])
  useEffect(() => {
    if (list.current) list.current.scrollTop = 0
  }, [page])

  async function collectAllColumnEntries(): Promise<FilterPage['values'] | null> {
    const all: FilterPage['values'][number][] = []
    let scanOffset = 0
    while (mounted.current) {
      const scanned = await readLargeFilterPage(
        state,
        model,
        column,
        '',
        scanOffset,
        PAGE_SIZE,
        () => mounted.current,
      )
      if (!scanned) return null
      if (scanned.total > MAX_BULK_VALUES) {
        setError(largeFilterSelectValuesMessage())
        return null
      }
      all.push(...scanned.values)
      scanOffset += scanned.values.length
      if (scanOffset >= scanned.total || !scanned.values.length) break
    }
    return all
  }

  async function applyEnhancedPredicate(
    evaluate: (rows: readonly FilterRowValue[]) => Set<number>,
  ): Promise<void> {
    setBusy(true)
    setError('')
    try {
      const entries = await collectAllColumnEntries()
      if (!entries || !mounted.current) return
      // Expand each distinct value by its multiplicity so percentiles and
      // arithmetic averages match the underlying row distribution.
      const expanded: { row: number; text: string; value: unknown; isDate: boolean }[] = []
      let syntheticRow = 0
      for (const entry of entries) {
        const pattern =
          entry.styleIndex === undefined
            ? undefined
            : state.file.styles[entry.styleIndex]?.numberFormat
        const isDate = Boolean(pattern && numfmt.getFormatInfo(pattern)?.isDate)
        const count = Math.max(1, entry.count)
        const numeric =
          entry.text !== '' && Number.isFinite(Number(entry.text)) ? Number(entry.text) : entry.text
        for (let i = 0; i < count; i += 1) {
          expanded.push({ row: syntheticRow, text: entry.text, value: numeric, isDate })
          syntheticRow += 1
        }
      }
      const matchedRowIds = evaluate(expanded)
      const matchedTexts = new Set<string>()
      for (const item of expanded) {
        if (matchedRowIds.has(item.row)) matchedTexts.add(item.text)
      }
      if (!mounted.current) return
      if (matchedTexts.size === 0) {
        setError('No values match this filter.')
        return
      }
      await target.apply(buildValuesFilterColumn(column, matchedTexts))
    } catch (err: unknown) {
      if (mounted.current) setError(String(err))
    } finally {
      if (mounted.current) setBusy(false)
    }
  }

  async function apply(clear = false) {
    setBusy(true)
    setError('')
    try {
      if (clear || (selection.all && selection.values.size === 0)) {
        await target.apply(null)
        return
      }
      let picked: ReadonlySet<string> = selection.values
      if (selection.all) {
        const entries = await collectAllColumnEntries()
        if (!entries) return
        const included = new Set<string>()
        for (const value of entries) {
          if (selected(selection, value.text)) included.add(value.text)
        }
        picked = included
      }
      if (!mounted.current || !picked.size) return
      await target.apply({
        colId: column,
        filters: {
          filters: [...picked].filter((value) => value !== ''),
          ...(picked.has('') ? { blank: true } : {}),
        },
      })
    } catch (error: unknown) {
      if (mounted.current) setError(String(error))
    } finally {
      if (mounted.current) setBusy(false)
    }
  }

  function title(value: FilterPage['values'][number]) {
    if (!value.text) return t('empty')
    const pattern =
      value.styleIndex === undefined ? undefined : state.file.styles[value.styleIndex]?.numberFormat
    if (pattern && numfmt.getFormatInfo(pattern)?.isDate && Number.isFinite(Number(value.text))) {
      return formatNumberForDisplay(pattern, Number(value.text))
    }
    return value.text
  }

  return (
    <div
      data-u-comp="sheets-filter-panel"
      className="streamed-filter-panel ui-motion-pop"
      onKeyDown={(event) => {
        if (event.key === 'Escape') {
          event.stopPropagation()
          close()
        }
      }}
    >
      <ComponentContainer
        components={components}
        sharedProps={{ range: model.getRange(), colIndex: column, onClose: close }}
      />
      <SpringTabTrack
        className="streamed-filter-tabs"
        activeKey={String(selectedBy)}
        axis="x"
        activePreset="segmented"
        hoverPreset="tabHover"
        skipSelector="[aria-pressed='true']"
        hoverClassName="streamed-filter-hover-indicator"
        activeClassName="streamed-filter-active-indicator"
      >
        {(
          [
            ['by-values', FilterBy.VALUES],
            ['by-colors', FilterBy.COLORS],
            ['by-conditions', FilterBy.CONDITIONS],
          ] as const
        ).map(([key, value]) => (
          <button
            key={key}
            type="button"
            data-spring-key={String(value)}
            aria-pressed={value === selectedBy}
            onClick={() => {
              setSelectedBy(value)
              void commands.executeCommand(CHANGE_BY, { filterBy: value })
            }}
          >
            {t(key)}
          </button>
        ))}
      </SpringTabTrack>

      <FilterEnhancementsMenu
        cellColors={pageCellColors}
        fontColors={pageFontColors}
        busy={busy}
        onSortByColor={
          target.onSortByColor
            ? (spec) => {
                void target.onSortByColor?.(spec)
                close()
              }
            : undefined
        }
        onApplyTop10={(top10) =>
          void applyEnhancedPredicate((rows) => evaluateTop10Filter(rows, top10))
        }
        onApplyAverage={(avgMode) =>
          void applyEnhancedPredicate((rows) => evaluateAverageFilter(rows, avgMode).matchedRows)
        }
        onApplyDynamicDate={(dateKind) =>
          void applyEnhancedPredicate((rows) => evaluateDynamicDateFilter(rows, dateKind))
        }
      />

      <input
        className="streamed-filter-search"
        type="search"
        aria-label={t('search-placeholder')}
        placeholder={t('search-placeholder')}
        value={query}
        disabled={busy}
        onChange={(event) => {
          setQuery(event.currentTarget.value)
          setOffset(0)
          setError('')
        }}
      />
      <div className="streamed-filter-checklist" data-u-comp="sheets-filter-panel-content">
        <label>
          <input
            type="checkbox"
            ref={allBox}
            checked={selection.all && !selection.values.size}
            disabled={busy || !result}
            onChange={(event) =>
              setSelection({ all: event.currentTarget.checked, values: new Set() })
            }
          />
          {toggleLabel}
        </label>
        <div className="streamed-filter-items" ref={list} aria-busy={!page && !error}>
          {(page?.values ?? []).map((value) => (
            <label key={value.text}>
              <input
                type="checkbox"
                checked={selected(selection, value.text)}
                disabled={busy}
                onChange={() =>
                  setSelection((previous) => {
                    const values = new Set(previous.values)
                    if (values.has(value.text)) values.delete(value.text)
                    else values.add(value.text)
                    return { all: previous.all, values }
                  })
                }
              />
              <span title={title(value)}>{title(value)}</span>
              <small>({value.count})</small>
            </label>
          ))}
        </div>
        {(result?.page.total ?? 0) > PAGE_SIZE && (
          <div className="streamed-filter-pages">
            <button
              type="button"
              aria-label={appText('appPrevious')}
              disabled={!page || offset === 0 || busy}
              onClick={() => setOffset(offset - PAGE_SIZE)}
            >
              ‹
            </button>
            <span>
              {page
                ? `${offset + 1}–${offset + page.values.length} / ${page.total.toLocaleString()}`
                : '…'}
            </span>
            <button
              type="button"
              aria-label={appText('appNext')}
              disabled={!page || offset + PAGE_SIZE >= page.total || busy}
              onClick={() => setOffset(offset + PAGE_SIZE)}
            >
              ›
            </button>
          </div>
        )}
      </div>
      {error && <p role="alert">{error}</p>}
      <div className="streamed-filter-footer" data-u-comp="sheets-filter-panel-footer">
        <button type="button" disabled={!criteria || busy} onClick={() => void apply(true)}>
          {t('clear-filter')}
        </button>
        <div>
          <button type="button" onClick={close}>
            {t('cancel')}
          </button>
          <button
            type="button"
            className="streamed-filter-confirm"
            disabled={!result || busy || (!selection.all && !selection.values.size)}
            onClick={() => void apply()}
          >
            {t('confirm')}
          </button>
        </div>
      </div>
    </div>
  )
}
