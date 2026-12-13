import { defineConfig } from 'vite'
import vue from '@vitejs/plugin-vue'

export default defineConfig({
  plugins: [vue()],
  root: 'harness',
  server: { port: 8124, strictPort: true },
  optimizeDeps: { include: ['exceljs', 'vue3-gettext'] }
})
