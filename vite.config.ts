import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

// GitHub Pages em https://usuario.github.io/NOME-DO-REPO/ exige base = '/NOME-DO-REPO/'
// Defina no build: VITE_BASE=/nome-do-repo/  (veja .github/workflows/deploy-pages.yml)
const base = process.env.VITE_BASE?.trim() || '/'

// https://vite.dev/config/
export default defineConfig({
  base,
  plugins: [react()],
})
