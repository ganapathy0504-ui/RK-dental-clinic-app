import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

export default defineConfig({
  plugins: [react()],
  base: '/RK-dental-clinic-app/'   // must match repo name exactly
})
