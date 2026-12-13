<template>
  <div ref="rootRef" class="excel-viewer">
    <div v-if="sheets.length > 1" class="excel-tabs" role="tablist">
      <button
        v-for="(sheet, i) in sheets"
        :key="sheet.name"
        type="button"
        role="tab"
        class="excel-tab"
        :class="{ 'excel-tab-active': i === activeIndex }"
        :aria-selected="i === activeIndex"
        @click="activeIndex = i"
      >
        {{ sheet.name }}
      </button>
    </div>
    <p v-if="error" class="excel-viewer-error">{{ error }}</p>
    <template v-else-if="view">
      <table class="excel-table">
        <colgroup>
          <col class="excel-gutter-col" />
          <col v-for="(w, i) in view.colWidths" :key="i" :style="{ width: w + 'px' }" />
        </colgroup>
        <thead>
          <tr>
            <th class="excel-gutter excel-gutter-head"></th>
            <th v-for="(l, i) in view.colLetters" :key="i" class="excel-gutter excel-colhead">
              {{ l }}
            </th>
          </tr>
        </thead>
        <tbody>
          <tr v-for="row in view.rows" :key="row.number">
            <th class="excel-gutter excel-rowhead">{{ row.number }}</th>
            <template v-for="cell in row.cells" :key="cell.key">
              <td
                v-if="!cell.skip"
                :colspan="cell.colspan > 1 ? cell.colspan : undefined"
                :rowspan="cell.rowspan > 1 ? cell.rowspan : undefined"
                :style="cell.style"
              >
                {{ cell.text }}
              </td>
            </template>
          </tr>
        </tbody>
      </table>
      <p v-if="view.truncated" class="excel-viewer-note">
        {{ $gettext('Die Tabelle ist sehr gross und wurde gekuerzt dargestellt.') }}
      </p>
    </template>
    <p v-else class="excel-viewer-note">{{ $gettext('Keine Tabellendaten verfuegbar.') }}</p>
  </div>
</template>

<script setup lang="ts">
import { computed, onBeforeUnmount, onMounted, ref, watch } from 'vue'
import { useGettext } from 'vue3-gettext'
import ExcelJS from 'exceljs'

const { $gettext } = useGettext()

const props = defineProps<{
  content: ArrayBuffer | null
  fileName?: string
}>()

interface CellDesc {
  key: string
  text: string
  style: Record<string, string>
  colspan: number
  rowspan: number
  skip: boolean
}

interface Grid {
  rows: { number: number; cells: CellDesc[] }[]
  colWidths: number[]
  colLetters: string[]
  truncated: boolean
}

const MAX_ROWS = 4000
const MAX_COLS = 150

const sheets = ref<{ name: string; ws: ExcelJS.Worksheet }[]>([])
const activeIndex = ref(0)
const error = ref<string | null>(null)
// Every parse invalidates the previous one; a slow file must not
// overwrite the view of a newer document.
let parseToken = 0

const activeSheet = computed<ExcelJS.Worksheet | null>(
  () => sheets.value[activeIndex.value]?.ws ?? null
)

const grid = computed<Grid | null>(() => {
  const ws = activeSheet.value
  if (!ws) return null
  return buildGrid(ws)
})

// --- Empty-Grid: Der Scroll-Container wird per ResizeObserver gemessen,
// damit unter- und hinter den Datenschorten ein leeres Excel-Raster steht
// (weisse Zellen mit Gitterlinien) statt des dunklen App-Hintergrunds.
const rootRef = ref<HTMLElement | null>(null)
const viewport = ref({ w: 0, h: 0 })
let ro: ResizeObserver | null = null

function measureViewport() {
  const scroller = rootRef.value?.parentElement
  if (scroller) viewport.value = { w: scroller.clientWidth, h: scroller.clientHeight }
}

const DEFAULT_ROW_H = 25
const DEFAULT_COL_W = 64
const GUTTER_W = 42

const view = computed<Grid | null>(() => {
  const g = grid.value
  if (!g) return null
  const { w, h } = viewport.value
  if (!w || !h) return g
  // Spalten fuellen bis zur Viewport-Breite
  const usedW = g.colWidths.reduce((a, b) => a + b, 0)
  const fillCols = Math.max(0, Math.ceil((w - GUTTER_W - usedW) / DEFAULT_COL_W))
  const colWidths = [...g.colWidths]
  const colLetters = [...g.colLetters]
  for (let i = 0; i < fillCols; i++) {
    colWidths.push(DEFAULT_COL_W)
    colLetters.push(colLetter(colLetters.length + 1))
  }
  // Zeilen fuellen bis zur Viewport-Hoehe (+1 Puffer gegen Rundung)
  const fillRows = Math.max(0, Math.ceil(h / DEFAULT_ROW_H) + 1 - g.rows.length)
  const rows = [...g.rows]
  let lastNum = g.rows.length ? g.rows[g.rows.length - 1].number : 0
  for (let i = 0; i < fillRows; i++) {
    lastNum++
    rows.push({
      number: lastNum,
      cells: colWidths.map((_, c) => ({
        key: `fill-${lastNum}-${c}`,
        text: '',
        style: {},
        colspan: 1,
        rowspan: 1,
        skip: false
      }))
    })
  }
  return { rows, colWidths, colLetters, truncated: g.truncated }
})

async function parse() {
  const token = ++parseToken
  error.value = null
  sheets.value = []
  activeIndex.value = 0
  if (!props.content) return
  try {
    const workbook = new ExcelJS.Workbook()
    await workbook.xlsx.load(props.content)
    if (token !== parseToken) return
    sheets.value = workbook.worksheets.map((ws) => ({ name: ws.name, ws }))
  } catch (err) {
    if (token !== parseToken) return
    error.value = 'Datei konnte nicht gelesen werden: ' + String(err)
  }
}

onMounted(() => {
  parse()
  measureViewport()
  const scroller = rootRef.value?.parentElement
  if (scroller && typeof ResizeObserver !== 'undefined') {
    ro = new ResizeObserver(measureViewport)
    ro.observe(scroller)
  }
})
onBeforeUnmount(() => {
  ro?.disconnect()
  ro = null
})
watch(
  () => props.content,
  parse
)

// --- helpers ---------------------------------------------------------------

function colLetter(n: number): string {
  let s = ''
  while (n > 0) {
    const m = (n - 1) % 26
    s = String.fromCharCode(65 + m) + s
    n = Math.floor((n - 1) / 26)
  }
  return s
}

function letterToCol(s: string): number {
  let n = 0
  for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64)
  return n
}

function argb(color?: { argb?: string } | null): string | null {
  if (!color || !color.argb) return null
  const v = String(color.argb)
  return /^[0-9a-fA-F]{8}$/.test(v) ? '#' + v.slice(2) : null
}

function formatNumber(v: number, numFmt?: string): string {
  const fmt = numFmt || 'General'
  // Datums-Seriennummern (falls exceljs sie nicht schon als Date liefert)
  if (/[dmyhs]/i.test(fmt) && !/[#0]/.test(fmt.replace(/[dmyhs]/gi, ''))) {
    const serial = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 86400000)
    const hasTime = /[hs]/i.test(fmt)
    return formatDate(serial, hasTime)
  }
  if (fmt.includes('%')) {
    const dec = (fmt.match(/\.(0+)/)?.[1] || '').length
    return (
      (v * 100).toLocaleString('de-DE', {
        minimumFractionDigits: dec,
        maximumFractionDigits: dec
      }) + ' %'
    )
  }
  const decMatch = fmt.match(/0(?:\.(0+))?/)
  const dec = decMatch?.[1]?.length ?? 0
  const thousands = fmt.includes('#,##') || fmt.includes('0,000')
  let out: string
  if (thousands) {
    out = v.toLocaleString('de-DE', {
      minimumFractionDigits: dec,
      maximumFractionDigits: dec
    })
  } else if (dec > 0) {
    out = v.toFixed(dec)
  } else {
    out = String(v)
  }
  if (fmt.includes('€')) out += ' €'
  else if (fmt.includes('$')) out = '$' + out
  return out
}

function formatDate(d: Date, withTime: boolean): string {
  const p = (n: number) => String(n).padStart(2, '0')
  const date = `${p(d.getDate())}.${p(d.getMonth() + 1)}.${d.getFullYear()}`
  if (!withTime) return date
  return `${date} ${p(d.getHours())}:${p(d.getMinutes())}`
}

function displayValue(cell: ExcelJS.Cell): string {
  let v = cell.value as unknown
  if (v && typeof v === 'object') {
    const obj = v as Record<string, unknown>
    if (Array.isArray(obj.richText)) {
      return (obj.richText as { text?: string }[])
        .map((r) => r.text ?? '')
        .join('')
    }
    if ('result' in obj) v = obj.result
    else if ('text' in obj) return String(obj.text ?? '')
    else if ('error' in obj) return String(obj.error ?? '')
  }
  if (v === null || v === undefined || v === '') return ''
  if (v instanceof Date) {
    const fmt = cell.numFmt || ''
    return formatDate(v, /[hs]/i.test(fmt))
  }
  if (typeof v === 'number') return formatNumber(v, cell.numFmt)
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  return String(v)
}

function cellStyle(cell: ExcelJS.Cell): Record<string, string> {
  const css: Record<string, string> = {}
  const font = cell.font
  if (font) {
    if (font.bold) css['font-weight'] = 'bold'
    if (font.italic) css['font-style'] = 'italic'
    if (typeof font.size === 'number') {
      css['font-size'] = `${Math.round((font.size * 96) / 72)}px`
    }
    if (font.underline) css['text-decoration'] = 'underline'
    const c = argb(font.color as { argb?: string } | undefined)
    if (c) css['color'] = c
  }
  const fill = cell.fill as unknown as
    | { type?: string; pattern?: string; fgColor?: { argb?: string } }
    | undefined
  if (fill && fill.type === 'pattern' && fill.pattern === 'solid') {
    const c = argb(fill.fgColor)
    if (c) css['background-color'] = c
  }
  const al = cell.alignment
  if (al) {
    if (al.horizontal) {
      css['text-align'] = al.horizontal === 'centerContinuous' ? 'center' : al.horizontal
    }
    if (al.vertical) css['vertical-align'] = al.vertical
    if (al.wrapText) css['white-space'] = 'pre-wrap'
  }
  const border = cell.border as unknown as Record<
    string,
    { style?: string; color?: { argb?: string } } | undefined
  >
  if (border) {
    for (const side of ['top', 'left', 'bottom', 'right']) {
      const b = border[side]
      if (b && b.style) {
        css[`border-${side}`] = `1px solid ${argb(b.color) || '#b7b7b7'}`
      }
    }
  }
  return css
}

function buildGrid(ws: ExcelJS.Worksheet): Grid {
  const rowCount = Math.min(ws.rowCount || 0, MAX_ROWS)
  const colCount = Math.min(ws.columnCount || 0, MAX_COLS)
  const truncated = (ws.rowCount || 0) > MAX_ROWS || (ws.columnCount || 0) > MAX_COLS

  // Merges: covered cells werden uebersprungen, die Ankerzelle bekommt
  // colspan/rowspan.
  const anchors = new Map<string, { colspan: number; rowspan: number }>()
  const covered = new Set<string>()
  const merges = ((ws.model as { merges?: string[] })?.merges || []) as string[]
  for (const range of merges) {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(range)
    if (!m) continue
    const c1 = letterToCol(m[1])
    const r1 = parseInt(m[2], 10)
    const c2 = letterToCol(m[3])
    const r2 = parseInt(m[4], 10)
    anchors.set(`${r1}:${c1}`, { colspan: c2 - c1 + 1, rowspan: r2 - r1 + 1 })
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        if (r !== r1 || c !== c1) covered.add(`${r}:${c}`)
      }
    }
  }

  const colWidths: number[] = []
  const colLetters: string[] = []
  for (let c = 1; c <= colCount; c++) {
    colLetters.push(colLetter(c))
    const w = ws.getColumn(c).width
    colWidths.push(w ? Math.round(w * 7 + 5) : 64)
  }

  const rows: Grid['rows'] = []
  for (let r = 1; r <= rowCount; r++) {
    const row = ws.getRow(r)
    if (!row || !row.hasValues) continue
    const cells: CellDesc[] = []
    for (let c = 1; c <= colCount; c++) {
      const key = `${r}:${c}`
      if (covered.has(key)) {
        cells.push({ key, text: '', style: {}, colspan: 1, rowspan: 1, skip: true })
        continue
      }
      const cell = row.getCell(c)
      const anchor = anchors.get(key)
      cells.push({
        key,
        text: displayValue(cell),
        style: cellStyle(cell),
        colspan: anchor?.colspan ?? 1,
        rowspan: anchor?.rowspan ?? 1,
        skip: false
      })
    }
    rows.push({ number: r, cells })
  }

  return { rows, colWidths, colLetters, truncated }
}
</script>

<style>
/* Der Host faerbt p/td usw. per Theme-Variablen ein; im Dark-Theme wuerde
   das den Tabellentext ausbleichen. Variablen fuer den Viewer-Subtree auf
   Schwarz shadown - dokumenteigene Farben sind Inline-Styles und gewinnen. */
.excel-viewer {
  --color-role-on-surface: #000;
  --oc-role-on-surface: #000;
  color: #000;
  background: #fff;
  padding: 1rem;
  font-family: Calibri, Carlito, 'Segoe UI', sans-serif;
  font-size: 13px;
}
.excel-viewer-error {
  color: #b00020;
  padding: 1rem;
}
.excel-viewer-note {
  color: #555;
  padding: 0.5rem 0;
}
.excel-tabs {
  display: flex;
  gap: 2px;
  padding-bottom: 8px;
  border-bottom: 1px solid #d0d0d0;
  margin-bottom: 8px;
}
.excel-tab {
  background: #f2f2f2;
  border: 1px solid #c8c8c8;
  border-bottom: none;
  border-radius: 4px 4px 0 0;
  padding: 4px 14px;
  color: #333;
  cursor: pointer;
  font-size: 13px;
}
.excel-tab-active {
  background: #fff;
  font-weight: 600;
  border-bottom: 2px solid #1d6f42;
}
.excel-table {
  border-collapse: collapse;
  background: #fff;
  color: #000;
  table-layout: fixed;
}
.excel-table td {
  padding: 2px 6px;
  border: 1px solid #e3e3e3;
  overflow: hidden;
  text-overflow: ellipsis;
  white-space: nowrap;
  height: 20px;
}
.excel-gutter {
  background: #f4f4f4;
  color: #666;
  font-weight: normal;
  font-size: 11px;
  text-align: center;
  padding: 2px 4px;
  border: 1px solid #e3e3e3;
  user-select: none;
}
.excel-gutter-col,
.excel-gutter-head {
  width: 42px;
  min-width: 42px;
}
.excel-colhead,
.excel-rowhead {
  position: sticky;
  z-index: 2;
}
.excel-colhead {
  top: 0;
}
.excel-rowhead {
  left: 0;
}
.excel-gutter-head {
  position: sticky;
  top: 0;
  left: 0;
  z-index: 3;
}
</style>