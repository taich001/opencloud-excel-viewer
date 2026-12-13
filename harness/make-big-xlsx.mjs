import ExcelJS from 'exceljs'
import { writeFileSync } from 'node:fs'
const wb = new ExcelJS.Workbook()
const ws = wb.addWorksheet('Gross')
ws.columns = Array.from({length: 8}, (_, i) => ({ width: 15 }))
for (let r = 1; r <= 200; r++) {
  const row = ws.getRow(r)
  row.getCell(1).value = 'Zeile ' + r
  row.getCell(2).value = r * 137
  row.getCell(2).numFmt = '#,##0.00 €'
  row.getCell(3).value = new Date(2026, 0, r % 28 + 1)
  row.getCell(3).numFmt = 'dd.mm.yyyy'
}
const buf = await wb.xlsx.writeBuffer()
writeFileSync('/home/hermes/daten/opencloud-excel-viewer/harness/big.xlsx', Buffer.from(buf))
console.log('big.xlsx:', Buffer.from(buf).length, 'Bytes')
