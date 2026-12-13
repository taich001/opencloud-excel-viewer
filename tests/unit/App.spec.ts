import { defaultPlugins, mount } from '@opencloud-eu/web-test-helpers'
import App from '../../src/App.vue'
import app, { applicationId } from '../../src/index'

describe('excel-viewer app', () => {
  it('exports a web application definition', () => {
    expect(app).toBeTruthy()
    expect(applicationId).toBe('excel-viewer')
  })

  it('shows the empty state without content', () => {
    const wrapper = mount(App, {
      props: { currentContent: null },
      global: { plugins: [...defaultPlugins()] }
    })
    expect(wrapper.text()).toContain('Kein Dokumentinhalt verfügbar.')
  })
})