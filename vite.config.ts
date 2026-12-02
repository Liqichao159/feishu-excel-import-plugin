import react from '@vitejs/plugin-react'
import { defineConfig } from 'vite'

// https://vite.dev/config/
export default defineConfig({
  base: './', // 飞书应用插件上架必需，删除会导致部署失败
  plugins: [react()],
  server: {
    host: '0.0.0.0',
  },
})
