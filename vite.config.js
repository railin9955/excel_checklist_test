import { defineConfig } from 'vite'
import react from '@vitejs/plugin-react'

// 외부 통신 차단(CSP): 이 사이트의 파일만 불러오고, 데이터를 밖으로 보내는 통신은 브라우저가 막는다.
const CSP = [
  "default-src 'none'",
  "script-src 'self'",
  "style-src 'self'",
  "img-src 'self' data:",
  "font-src 'self'",
  "connect-src 'none'",
  "form-action 'none'",
  "base-uri 'none'",
].join('; ')

const cspPlugin = {
  name: 'csp-meta',
  apply: 'build', // 개발 서버(npm run dev)에는 넣지 않음
  transformIndexHtml: () => [
    { tag: 'meta', attrs: { 'http-equiv': 'Content-Security-Policy', content: CSP }, injectTo: 'head-prepend' },
  ],
}

export default defineConfig({
  // 아티팩트용 빌드(VITE_SAMPLE=1)는 자체 보안 규칙이 있어 제외
  plugins: [react(), ...(process.env.VITE_SAMPLE === '1' ? [] : [cspPlugin])],
  base: '/excel_checklist_test/',
})
