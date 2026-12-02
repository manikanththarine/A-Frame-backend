// Reads the 'PreProcessing' sheet exactly like generateJSON() in the engine.
// pandas treats sheet row 1 as the header, so engine cell iloc[r, c] is sheet row r+2, column c+1.
import ExcelJS from 'exceljs'

const SHEET = 'PreProcessing'

function clean(v) {
  if (v == null) return null
  if (typeof v === 'object' && !(v instanceof Date)) {
    if ('result' in v) return clean(v.result)            // formula cell
    if (v.richText) return clean(v.richText.map((t) => t.text).join(''))
    if (v.text != null) return clean(v.text)
    return null                                           // error values etc.
  }
  if (v instanceof Date) return v.toISOString().slice(0, 10)
  if (typeof v === 'number') return Number.isFinite(v) ? Math.round(v * 1e6) / 1e6 : null
  if (typeof v === 'string') return v.trim() || null
  return v
}

const cache = new Map() // path -> { mtime, data }

export async function parseWorkbook(file, displayName) {
  const { mtimeMs } = (await import('node:fs')).statSync(file)
  const hit = cache.get(file)
  if (hit?.mtime === mtimeMs) return { ...hit.data, file: displayName ?? hit.data.file }

  const wb = new ExcelJS.Workbook()
  await wb.xlsx.readFile(file)
  const ws = wb.getWorksheet(SHEET)
  if (!ws) throw new Error(`Workbook has no '${SHEET}' sheet (found: ${wb.worksheets.slice(0, 8).map((s) => s.name).join(', ')}...)`)

  const cell = (r, c, d = null) => clean(ws.getRow(r + 2).getCell(c + 1).value) ?? d
  const group = (title, items) => ({ title, items: items.map(([label, c, unit]) => ({ label, value: cell(0, c), unit: unit ?? null })) })
  const matrix = (title, count, rows) => {
    count = Number(count) || 0
    return {
      title, count,
      rows: rows.map((r) => ({
        label: String(cell(r, 0, `Row ${r}`)),
        values: Array.from({ length: count }, (_, i) => cell(r, i + 1)),
      })),
    }
  }
  const range = (a, b) => Array.from({ length: b - a + 1 }, (_, i) => a + i)

  const layers = Number(cell(37, 1, 0)) || 0
  const piers = Number(cell(137, 1, 0)) || 0

  const data = {
    file: displayName ?? file.split(/[\\/]/).pop(),
    sheet: SHEET,
    summary: {
      project: cell(0, 36), layers, piers, design_code: cell(0, 88, 'US'),
      frame: cell(0, 68), full_length: cell(0, 6), design_life: cell(0, 41),
    },
    sections: [
      group('Project', [['Project name', 36], ['Project number', 37], ['Engineer of record', 38], ['Corrosion method', 39], ['Resistivity', 40], ['Design life', 41, 'yr'], ['Zinc coating', 42, 'mil']]),
      group('Pile & frame geometry', [['Above-grade length (L1)', 5, 'm'], ['Full length', 6, 'm'], ['Pile diameter', 7, 'mm'], ['Pile thickness', 8, 'mm'], ['Elements', 9], ['A-frame diameter', 10, 'mm'], ['A-frame thickness', 11, 'mm'], ['Corrosion loss', 12, 'mm'], ['Frame version', 68], ['Frame height', 73], ['Array cross tube', 74], ['Top bar', 77], ['Leg count', 31]]),
      group('Concrete & steel', [['Consider concrete', 13], ['Concrete diameter', 14], ['Yield (fy)', 15], ['Elastic modulus', 16], ['Compressive strength', 17], ['Ultimate compressive strength', 18], ['Branches', 19], ['Divisions', 20], ['Sub-divisions', 21], ['Steel divisions', 22]]),
      group('Load case & analysis', [['Load case', 24], ['Start load', 25], ['End load', 26], ['Increment', 27], ['Load type', 28], ['Frame type', 29], ['Algorithm / units', 30], ['P-Delta', 43], ['Fiber', 44], ['Compression swap', 45], ['Unbrace option', 46], ['Unbrace length', 47]]),
      group('Design checks', [['Design code', 88], ['Canada check mode', 89], ['Frame stress limit', 57], ['Pile stress limit', 58], ['SLS top deflection', 90], ['SLS grade deflection', 91], ['SLS stress limit', 92], ['Above-grade corrosion', 98], ['RISA export', 94], ['Hybrid pile', 81], ['Shim', 86]]),
      {
        title: 'Corrosion (design)',
        items: [['Consider corrosion', 185], ['Method', 186], ['Resistivity', 187], ['Design life', 188], ['Zinc coating', 189], ['Custom loss', 190]]
          .map(([label, r]) => ({ label, value: cell(r, 1), unit: null })),
      },
    ],
    tables: [
      matrix('Soil layers', layers, [...range(38, 55), 58]),
      matrix('Pier loads', piers, [139, 140, 141, 142, 143, 144, 145, 146, 149, 150, 151, 152]),
      matrix('Frame dimensions', cell(159, 1, 0), [161, 162]),
      matrix('Pile dimensions', cell(160, 1, 0), [163, 164]),
      matrix('Head dimensions', cell(158, 1, 0), [165, 166]),
      matrix('Vertical resistance soil', cell(167, 1, 0), range(168, 175)),
    ].filter((t) => t.count > 0),
  }
  cache.set(file, { mtime: mtimeMs, data })
  return data
}
