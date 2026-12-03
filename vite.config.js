import { defineConfig } from 'vite'
import vue from '@vitejs/plugin-vue'

export default defineConfig({
  plugins: [vue()],
  server: {
    port: 5173,
    proxy: { '/document-api': {
      target: 'http://127.0.0.1:3001', changeOrigin: true,
      /** 去除开发代理前缀，保持后端原 /file 和 /upload 接口路径。 */
      rewrite: (requestPath) => requestPath.replace(/^\/document-api/, ''),
    } },
  },
})
