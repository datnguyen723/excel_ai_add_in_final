import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'
import basicSsl from '@vitejs/plugin-basic-ssl'

// https://vitejs.dev/config/
export default defineConfig({
  plugins: [react(), basicSsl()],
  server: {
    port: 3000,
    // Fix: Removed the `https: true` property. The `@vitejs/plugin-basic-ssl`
    // plugin automatically enables HTTPS, and explicitly setting it caused a type error.
  },
})