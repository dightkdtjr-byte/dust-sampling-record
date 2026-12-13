import { StrictMode } from 'react'
import { createRoot } from 'react-dom/client'
import './index.css'
import App from './App.jsx'
import UpdateNotice from './UpdateNotice.jsx'

createRoot(document.getElementById('root')).render(
  <StrictMode>
    <App />
    <UpdateNotice />
  </StrictMode>,
)

// 숫자 칸에서 위·아래 방향키나 마우스 휠로 값이 조금씩 바뀌어 생기는 오타를 막는다 (화살표 단추는 index.css에서 숨겼다)
const isNumberInput = (el) => el instanceof HTMLInputElement && el.type === 'number'
document.addEventListener('keydown', (event) => {
  if ((event.key === 'ArrowUp' || event.key === 'ArrowDown') && isNumberInput(event.target)) event.preventDefault()
}, true)
// 휠: 값을 바꾸지 않고 화면만 굴러가도록, 굴리는 순간 그 칸에서 커서를 뺀다
document.addEventListener('wheel', (event) => {
  if (isNumberInput(event.target) && document.activeElement === event.target) event.target.blur()
}, { capture: true, passive: true })

if ('serviceWorker' in navigator && /^https?:$/.test(window.location.protocol)) {
  window.addEventListener('load', () => {
    const swUrl = `${import.meta.env.BASE_URL}sw.js`
    navigator.serviceWorker.register(swUrl, { scope: import.meta.env.BASE_URL }).catch((error) => {
      console.error('Service worker registration failed:', error)
    })
  })
}

// 브라우저가 저장 공간이 부족할 때 이 사이트 데이터를 먼저 지우지 않도록 "계속 보관"을 요청한다
// (사용자가 직접 방문 기록·웹사이트 데이터를 지우는 것은 막을 수 없다)
if (navigator.storage && typeof navigator.storage.persist === 'function') {
  navigator.storage.persisted().then((already) => (already ? true : navigator.storage.persist())).catch(() => {})
}
