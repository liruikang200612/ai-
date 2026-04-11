import { defineConfig } from 'vite'
import vue from '@vitejs/plugin-vue'

export default defineConfig({
  plugins: [vue()],
  server: {
    proxy: {
      '/api/stream_run': {
        target: 'https://3xvzk4vwdh.coze.site',
        changeOrigin: true,
        rewrite: () => '/stream_run'
      },
      '/api/files/upload': {
        target: 'https://3xvzk4vwdh.coze.site',
        changeOrigin: true,
        rewrite: () => '/files/upload'
      }
    }
  }
})
