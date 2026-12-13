<template>
  <main class="excel-viewer-app flex size-full flex-col">
    <div class="relative flex min-h-0 flex-1">
      <div class="relative min-w-0 flex-1">
        <div class="excel-viewer-container absolute inset-0 overflow-auto overscroll-contain">
          <ExcelViewer
            v-if="currentContent"
            :key="resource?.id"
            :content="currentContent"
            :file-name="resource?.name"
          />
          <p v-else class="excel-viewer-empty">
            {{ $gettext('Kein Dokumentinhalt verfügbar.') }}
          </p>
        </div>
      </div>
    </div>
  </main>
</template>

<script lang="ts">
import { defineAsyncComponent, defineComponent } from 'vue'
import { useGettext } from 'vue3-gettext'

// AppWrapper inspects props/emits to decide what to load; the wrapper itself
// must stay synchronous. The heavy renderer is pulled in lazily.
const ExcelViewer = defineAsyncComponent({
  loader: () => import('./components/ExcelViewer.vue')
})

export default defineComponent({
  name: 'ExcelViewerApp',
  components: { ExcelViewer },
  props: {
    resource: { type: Object, default: null },
    currentContent: { type: null, default: null },
    isReadOnly: { type: Boolean, default: true },
    isDirty: { type: Boolean, default: false },
    currentFileContext: { type: Object, default: null }
  },
  setup() {
    const { $gettext } = useGettext()
    return { $gettext }
  }
})
</script>

<style>
/* Layout comes from host stylesheet classes (flex size-full flex-col,
   min-h-0, absolute inset-0, overflow-auto) - same pattern as the built-in
   pdf-viewer. oc-height-100/oc-width-100 do NOT exist in the host CSS.
   Only app-specific rules here: */
.excel-viewer-empty {
  padding: 1rem;
  opacity: 0.7;
}
</style>