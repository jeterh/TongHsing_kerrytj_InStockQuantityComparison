import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

// https://vitejs.dev/config/
export default defineConfig({
  plugins: [react()],
  // 必須與您的 GitHub 儲存庫名稱完全一致，前後都要有斜線
  base: '/TongHsing_kerrytj_InStockQuantityComparison/', 
})