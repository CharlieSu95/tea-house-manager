import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import offlinePlugin from './offline-plugin'

// https://vite.dev/config/
export default defineConfig({
  plugins: [react(), offlinePlugin()],
})
