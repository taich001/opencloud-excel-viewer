import {
  AppWrapperRoute,
  defineWebApplication,
  type ApplicationInformation
} from '@opencloud-eu/web-pkg'
import '@opencloud-eu/extension-sdk/tailwind.css'
import { RouteRecordRaw } from 'vue-router'
import { useGettext } from 'vue3-gettext'
import App from './App.vue'

export const applicationId = 'excel-viewer'

export default defineWebApplication({
  setup() {
    const { $gettext } = useGettext()

    const routes: RouteRecordRaw[] = [
      {
        path: '/:driveAliasAndItem(.*)?',
        name: applicationId,
        component: AppWrapperRoute(App, {
          applicationId,
          fileContentOptions: { responseType: 'arraybuffer' },
          // Viewer only - nothing here may ever write back into the file.
          disableAutoSave: true
        }),
        meta: {
          authContext: 'hybrid',
          title: $gettext('Excel Viewer'),
          patchCleanPath: true
        }
      }
    ]

    const appInfo: ApplicationInformation = {
      id: applicationId,
      name: $gettext('Excel Viewer'),
      icon: 'grid-line',
      color: '#1d6f42',
      // Makes this app the opener for .docx files in the files view.
      extensions: [
        {
          extension: 'xlsx',
          mimeType:
            'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
          routeName: applicationId,
          icon: { name: 'grid-line', fillType: 'fill' }
        }
      ]
    }

    return {
      appInfo,
      routes
    }
  }
})