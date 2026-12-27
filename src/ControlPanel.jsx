import { useState, useEffect } from 'react'
import { SlidersHorizontal, X, Save, Trash2, Eye } from 'lucide-react'
import { GROUPS, DEFAULTS } from './theme'

const KEY = 'excel2task.presets'
const load = () => { try { return JSON.parse(localStorage.getItem(KEY)) || {} } catch { return {} } }

// 개발용 패널: 완성 후 App.jsx의 SHOW_PANEL을 false로 바꾸면 사라집니다.
export default function ControlPanel({ params, setParams, compare, setCompare }) {
  const [open, setOpen] = useState(true)
  const [presets, setPresets] = useState(load)
  const [name, setName] = useState('')
  // 패널이 열려 있으면 본문을 옆으로 밀어 버튼을 가리지 않게 한다
  useEffect(() => { document.body.classList.toggle('cp-open', open); return () => document.body.classList.remove('cp-open'); }, [open])

  const persist = (next) => {
    setPresets(next)
    try { localStorage.setItem(KEY, JSON.stringify(next)) } catch { /* 저장 불가 환경 */ }
  }
  const save = () => { if (name.trim()) { persist({ ...presets, [name.trim()]: params }); setName('') } }

  if (!open) return <button className="cp-fab" onClick={() => setOpen(true)} aria-label="컨트롤 패널 열기"><SlidersHorizontal size={18} /></button>

  return (
    <aside className="cp" aria-label="디자인 컨트롤 패널">
      <div className="cp-head">
        <strong>디자인 컨트롤</strong>
        <button className="icon-btn" onClick={() => setOpen(false)} aria-label="닫기"><X size={16} /></button>
      </div>
      <button className={`cp-compare ${compare ? 'on' : ''}`} onClick={() => setCompare(!compare)}>
        <Eye size={14} /> 전후 비교: {compare ? '기본값 보는 중' : '내 조정값 보는 중'}
      </button>
      <div className="cp-body">
        {GROUPS.map((g) => (
          <fieldset key={g.title}>
            <legend>{g.title}</legend>
            {g.items.map((it) => (
              <label key={it.k} className="cp-row">
                <span>{it.label}</span>
                <output>{params[it.k]}</output>
                <input type="range" min={it.min} max={it.max} step={it.step} value={params[it.k]}
                  onChange={(e) => setParams({ ...params, [it.k]: Number(e.target.value) })} />
              </label>
            ))}
          </fieldset>
        ))}
        <fieldset>
          <legend>프리셋</legend>
          <div className="cp-save">
            <input placeholder="프리셋 이름" value={name} onChange={(e) => setName(e.target.value)} />
            <button className="btn sm" onClick={save}><Save size={14} /> 저장</button>
          </div>
          {Object.keys(presets).map((n) => (
            <div key={n} className="cp-preset">
              <button className="link" onClick={() => setParams(presets[n])}>{n}</button>
              <button className="icon-btn" aria-label={`${n} 삭제`} onClick={() => { const c = { ...presets }; delete c[n]; persist(c) }}><Trash2 size={14} /></button>
            </div>
          ))}
          <button className="btn sm ghost" onClick={() => setParams(DEFAULTS)}>기본값으로 되돌리기</button>
          <button className="btn sm ghost" onClick={() => navigator.clipboard?.writeText(JSON.stringify(params, null, 2)).catch(() => {})}>현재 값 복사(JSON)</button>
        </fieldset>
      </div>
    </aside>
  )
}
