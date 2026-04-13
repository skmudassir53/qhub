import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

// https://vite.dev/config/
export default defineConfig({
  plugins: [react()],
  server: {
    host: true,          //  allows LAN access
    port: 5173,          //  your chosen port
    strictPort: true,
    allowedHosts: ['qhub.westeurope.cloudapp.azure.com'],
    //allowedHosts: ['qhubapp.centralindia.cloudapp.azure.com'],
    proxy: { '/api': { target: 'https://0.0.0.0:3001', changeOrigin: true,} }
  },
});
