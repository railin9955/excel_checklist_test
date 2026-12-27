// 디자인 파라미터 (컨트롤 패널과 연결). 기능별 그룹은 GROUPS 참고.
export const DEFAULTS = {
  hue: 152, sat: 55, tint: 6, dark: 0,
  unit: 4, sidebarW: 296, pad: 6, gap: 3,
  fontSize: 15, lineH: 1.55, headW: 650, letter: -0.1,
  radius: 10, border: 1, shadow: 4,
  dur: 180, spring: 0.25, progressDur: 450,
  filterStyle: 2,
}

export const GROUPS = [
  { title: '필터 버튼 시안', items: [
    { k: 'filterStyle', label: '시안 번호 (1 탭 / 2 목록 / 3 타일)', min: 1, max: 3, step: 1 },
  ]},
  { title: '색상', items: [
    { k: 'hue', label: '포인트 색상(Hue)', min: 0, max: 360, step: 1 },
    { k: 'sat', label: '채도', min: 0, max: 100, step: 1 },
    { k: 'tint', label: '배경 색 기운', min: 0, max: 20, step: 1 },
    { k: 'dark', label: '다크모드(0/1)', min: 0, max: 1, step: 1 },
  ]},
  { title: '간격(기준 단위 배수)', items: [
    { k: 'unit', label: '기준 단위(px)', min: 2, max: 8, step: 1 },
    { k: 'pad', label: '영역 안쪽 여백(배)', min: 2, max: 12, step: 1 },
    { k: 'gap', label: '요소 사이 간격(배)', min: 1, max: 8, step: 1 },
    { k: 'sidebarW', label: '사이드바 너비(px)', min: 220, max: 440, step: 4 },
  ]},
  { title: '글자', items: [
    { k: 'fontSize', label: '기본 글자 크기(px)', min: 12, max: 20, step: 0.5 },
    { k: 'lineH', label: '줄 간격', min: 1.2, max: 2, step: 0.05 },
    { k: 'headW', label: '제목 굵기', min: 400, max: 800, step: 50 },
    { k: 'letter', label: '자간(em)', min: -0.05, max: 0.1, step: 0.005 },
  ]},
  { title: '모양', items: [
    { k: 'radius', label: '모서리 둥글기(px)', min: 0, max: 24, step: 1 },
    { k: 'border', label: '선 두께(px)', min: 0, max: 3, step: 1 },
    { k: 'shadow', label: '그림자 세기', min: 0, max: 20, step: 1 },
  ]},
  { title: '모션', items: [
    { k: 'dur', label: '전환 시간(ms)', min: 0, max: 600, step: 10 },
    { k: 'spring', label: '튕김 정도', min: 0, max: 0.6, step: 0.05 },
    { k: 'progressDur', label: '진행률 바 속도(ms)', min: 0, max: 1500, step: 50 },
  ]},
]

export const toCssVars = (p) => {
  const dark = p.dark >= 1
  const h = p.hue, s = p.sat, t = p.tint
  return {
    '--u': `${p.unit}px`, '--pad': `${p.unit * p.pad}px`, '--gap': `${p.unit * p.gap}px`,
    '--sidebar-w': `${p.sidebarW}px`, '--fs': `${p.fontSize}px`, '--lh': p.lineH,
    '--hw': p.headW, '--ls': `${p.letter}em`, '--r': `${p.radius}px`, '--bw': `${p.border}px`,
    '--sh': `0 1px ${p.shadow}px hsl(${h} 20% 10% / ${Math.min(p.shadow, 20) / 60})`,
    '--dur': `${p.dur}ms`, '--ease': `cubic-bezier(0.34, ${1 + p.spring}, 0.64, 1)`,
    '--pdur': `${p.progressDur}ms`,
    '--accent': `hsl(${h} ${s}% ${dark ? 55 : 36}%)`,
    '--accent-soft': `hsl(${h} ${s}% ${dark ? 16 : 94}%)`,
    '--accent-fg': dark ? 'hsl(0 0% 6%)' : '#fff',
    '--bg': `hsl(${h} ${t}% ${dark ? 8 : 98}%)`,
    '--surface': `hsl(${h} ${t}% ${dark ? 11 : 100}%)`,
    '--line': `hsl(${h} ${t + 4}% ${dark ? 20 : 91}%)`,
    '--text': `hsl(${h} ${t + 6}% ${dark ? 94 : 12}%)`,
    '--muted': `hsl(${h} ${t}% ${dark ? 62 : 45}%)`,
    '--st-review-bg': dark ? 'hsl(48 60% 18%)' : 'hsl(50 100% 91%)', '--st-review-fg': dark ? 'hsl(48 90% 70%)' : 'hsl(40 85% 26%)',
    '--st-ok-bg': dark ? 'hsl(152 55% 30%)' : 'hsl(152 62% 28%)', '--st-ok-fg': '#fff',
    '--st-err-bg': dark ? 'hsl(0 50% 20%)' : 'hsl(0 90% 93%)', '--st-err-fg': dark ? 'hsl(0 85% 74%)' : 'hsl(0 65% 38%)',
    '--st-review-c': dark ? 'hsl(46 85% 60%)' : 'hsl(44 90% 50%)', '--st-ok-c': dark ? 'hsl(152 55% 45%)' : 'hsl(152 62% 28%)', '--st-err-c': dark ? 'hsl(0 75% 62%)' : 'hsl(0 72% 55%)', '--st-all-c': 'var(--text)',
    '--danger': dark ? 'hsl(0 70% 62%)' : 'hsl(0 65% 48%)',
  }
}
