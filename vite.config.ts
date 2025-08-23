import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

// Change this to match your repository name
export default defineConfig({
  plugins: [react()],
  base: '/RK-dental-clinic-app/'  // if repo = dental-clinic-app
})
