import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

// https://vitejs.dev/config/
export default defineConfig({
  plugins: [react()],
  // 針對 GitHub Pages 的路徑修正，確保資源能被正確讀取
  base: '/TongHsing_kerrytj_InStockQuantityComparison/',
})