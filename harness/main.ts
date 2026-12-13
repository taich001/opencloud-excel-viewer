import { createApp, h, ref } from 'vue'
import { createGettext } from 'vue3-gettext'
import ExcelViewer from '../src/components/ExcelViewer.vue'

const gettext = createGettext({
  availableLanguages: { en: 'English' },
  defaultLanguage: 'en',
  translations: {}
})

const content = ref<ArrayBuffer | null>(null)

const params = new URLSearchParams(location.search)
fetch('/' + (params.get('file') || 'test-excel.xlsx'))
  .then((r) => r.arrayBuffer())
  .then((ab) => {
    content.value = ab
  })

const app = createApp({
  setup() {
    return () =>
      h('div', { class: 'excel-viewer-app flex size-full flex-col' }, [
        h('div', { class: 'relative min-w-0 flex-1' }, [
          h('div', { class: 'excel-viewer-container absolute inset-0 overflow-auto' }, [
            content.value ? h(ExcelViewer, { content: content.value }) : h('p', 'Lade Datei...')
          ])
        ])
      ])
  }
})
app.use(gettext)
app.mount('#mount')

// Diagnose fuer den Browser-Test
setTimeout(() => {
  const mount = document.getElementById('mount')!
  const table = mount.querySelector('table')
  const s1 = table?.querySelector('td')
  ;(window as any).DIAG = {
    hasTable: !!table,
    tds: table ? table.querySelectorAll('td').length : 0,
    tabs: mount.querySelectorAll('.excel-tab').length,
    scrollHeight: mount.scrollHeight,
    clientHeight: mount.clientHeight,
    firstCellColor: s1 ? getComputedStyle(s1).color : null,
    firstCellBg: s1 ? getComputedStyle(s1).backgroundColor : null,
    textSample: mount.textContent?.slice(0, 120) || ''
  }
  document.title = 'READY'
}, 2500)
