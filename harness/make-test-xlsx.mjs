// Erzeugt eine realistische Test-Arbeitsmappe fuer den Excel-Viewer.
import ExcelJS from 'exceljs'
import { writeFileSync } from 'node:fs'

const wb = new ExcelJS.Workbook()

// --- Sheet 1: Umsatz mit Formatierung, Merges, Datum, Prozent
const s1 = wb.addWorksheet('Umsatz')
s1.columns = [
  { width: 18 },
  { width: 14 },
  { width: 14 },
  { width: 14 },
  { width: 16 }
]
s1.mergeCells('A1:E1')
const title = s1.getCell('A1')
title.value = 'Umsatzuebersicht 2026 - Data Magic Datenservice GmbH'
title.font = { bold: true, size: 14, color: { argb: 'FFFFFFFF' } }
title.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1D6F42' } }
title.alignment = { horizontal: 'center', vertical: 'middle' }
s1.getRow(1).height = 26

const header = ['Monat', 'Umsatz netto', 'USt 20%', 'Brutto', 'Wachstum']
header.forEach((h, i) => {
  const c = s1.getRow(2).getCell(i + 1)
  c.value = h
  c.font = { bold: true }
  c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2EFDA' } }
  c.border = {
    top: { style: 'thin' },
    bottom: { style: 'thin' },
    left: { style: 'thin' },
    right: { style: 'thin' }
  }
})

const monate = ['Jaenner', 'Februar', 'Maerz', 'April', 'Mai', 'Juni']
monate.forEach((m, i) => {
  const r = s1.getRow(3 + i)
  r.getCell(1).value = m
  r.getCell(2).value = 12000 + i * 1500
  r.getCell(2).numFmt = '#,##0.00 €'
  r.getCell(3).value = (12000 + i * 1500) * 0.2
  r.getCell(3).numFmt = '#,##0.00 €'
  r.getCell(4).value = { formula: `B${3 + i}+C${3 + i}`, result: (12000 + i * 1500) * 1.2 }
  r.getCell(4).numFmt = '#,##0.00 €'
  r.getCell(5).value = 0.05 + i * 0.01
  r.getCell(5).numFmt = '0.0%'
})

// Summenzeile mit Merge
s1.mergeCells('A10:C10')
const sumLabel = s1.getCell('A10')
sumLabel.value = 'Summe Januar bis Juni'
sumLabel.font = { bold: true }
sumLabel.alignment = { horizontal: 'right' }
const sum = s1.getCell('D10')
sum.value = { formula: 'SUM(D3:D8)', result: monate.reduce((a, _, i) => a + (12000 + i * 1500) * 1.2, 0) }
sum.numFmt = '#,##0.00 €'
sum.font = { bold: true, color: { argb: 'FF1D6F42' } }

// --- Sheet 2: Projekte mit Datum
const s2 = wb.addWorksheet('Projekte')
s2.columns = [{ width: 22 }, { width: 12 }, { width: 16 }, { width: 30 }]
s2.getRow(1).values = ['Projekt', 'Status', 'Startdatum', 'Notiz']
s2.getRow(1).font = { bold: true }
const projekte = [
  ['Word Viewer', 'fertig', new Date(2026, 11, 12), 'Deployed, laeuft'],
  ['Excel Viewer', 'in Arbeit', new Date(2026, 11, 13), 'Weg A: clientseitig'],
  ['ODT-Support', 'offen', null, 'Braucht LibreOffice headless']
]
projekte.forEach((p, i) => {
  const r = s2.getRow(2 + i)
  r.getCell(1).value = p[0]
  r.getCell(2).value = p[1]
  r.getCell(3).value = p[2]
  r.getCell(3).numFmt = 'dd.mm.yyyy'
  r.getCell(4).value = p[3]
})

// --- Sheet 3: leeres Sheet (Randfall)
wb.addWorksheet('Leer')

const buf = await wb.xlsx.writeBuffer()
writeFileSync('/home/hermes/daten/opencloud-excel-viewer/harness/test-excel.xlsx', Buffer.from(buf))
console.log('geschrieben:', Buffer.from(buf).length, 'Bytes')
