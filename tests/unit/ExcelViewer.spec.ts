import { describe, it, expect } from 'vitest'
import { flushPromises, mount } from '@vue/test-utils'
import { defaultPlugins } from '@opencloud-eu/web-test-helpers'
import { readFileSync } from 'node:fs'
import ExcelViewer from '../../src/components/ExcelViewer.vue'

describe('ExcelViewer', () => {
  it('renders sheets, formatted values and merges', async () => {
    const buf = readFileSync('harness/test-excel.xlsx')
    const ab = buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength)

    const wrapper = mount(ExcelViewer, {
      props: { content: ab as ArrayBuffer },
      attachTo: document.body,
      global: { plugins: [...defaultPlugins()] }
    })
    await flushPromises()
    // exceljs parse ist async (Zip) - mehrfach nachfassen
    for (let i = 0; i < 30 && !wrapper.text().includes('Umsatz'); i++) {
      await new Promise((r) => setTimeout(r, 50))
      await flushPromises()
    }

    const text = wrapper.text()
    expect(text).toContain('Umsatzuebersicht 2026')
    expect(text).toContain('Jaenner')
    // Zahlformat #,##0.00 => deutsches Format
    expect(text).toMatch(/12\.000,00/)
    // Prozentformat
    expect(text).toMatch(/5,0\s*%/)
    // Sheet-Tabs vorhanden (3 Sheets)
    expect(wrapper.findAll('.excel-tab').length).toBe(3)
    // Merge: Titel ueber 5 Spalten
    const merged = wrapper.findAll('td').filter((td) => td.attributes('colspan') === '5')
    expect(merged.length).toBeGreaterThan(0)

    // Tab wechseln: Projekte
    await wrapper.findAll('.excel-tab')[1].trigger('click')
    await flushPromises()
    expect(wrapper.text()).toContain('Word Viewer')

    wrapper.unmount()
  })

  it('shows an error for invalid content', async () => {
    const bad = new TextEncoder().encode('nicht xlsx').buffer
    const wrapper = mount(ExcelViewer, {
      props: { content: bad as ArrayBuffer },
      global: { plugins: [...defaultPlugins()] }
    })
    for (let i = 0; i < 30 && !wrapper.text().includes('konnte nicht'); i++) {
      await new Promise((r) => setTimeout(r, 50))
      await flushPromises()
    }
    expect(wrapper.text()).toContain('konnte nicht gelesen werden')
    wrapper.unmount()
  })
})
