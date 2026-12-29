import { useState, useEffect } from 'react';
import { parseExcelFile } from './utils/excelParser';
import { saveWorkspace, loadWorkspace, clearWorkspace } from './utils/storage';
import { exportToExcel } from './utils/exportExcel';
import { PanelLeft, PanelRight, ShieldCheck, Download, RotateCcw, ChevronDown, ChevronRight, Search, Folder, Upload, Check, Pencil, Trash2, Plus, X } from 'lucide-react';
import ControlPanel from './ControlPanel';
import { DEFAULTS, toCssVars } from './theme';
import './styles.css';

const SHOW_PANEL = false;
// 샘플(더미) 데이터 버튼: 아티팩트용 빌드(VITE_SAMPLE=1)에서만 들어가고 GitHub 사이트에는 포함되지 않음
const SAMPLE = import.meta.env.VITE_SAMPLE === '1'; // 개발용 컨트롤 패널 표시 여부 (완성 후 false)

// 사람 단위 상태: 검토 필요(기본) / 확정 / 오류
const STATUS = [
  { key: 'review', label: '검토 필요' },
  { key: 'confirmed', label: '확정' },
  { key: 'error', label: '오류' },
];
const FILTERS = [{ key: 'all', label: '전체' }, ...STATUS];

function App() {
  const [isLoading, setIsLoading] = useState(true);
  const [fileBuffer, setFileBuffer] = useState(null);
  const [originalWorkbook, setOriginalWorkbook] = useState(null);
  const [originalName, setOriginalName] = useState('');

  const [tasks, setTasks] = useState([]);
  const [treeData, setTreeData] = useState({});
  const [statuses, setStatuses] = useState({});
  const [amounts, setAmounts] = useState({});
  const [sidebarPosition, setSidebarPosition] = useState('left');

  const [selectedEmpId, setSelectedEmpId] = useState(null);
  const [searchQuery, setSearchQuery] = useState('');
  const [filter, setFilter] = useState('all');
  const [newText, setNewText] = useState('');
  const [editId, setEditId] = useState(null);
  const [editText, setEditText] = useState('');

  const [params, setParams] = useState(DEFAULTS);
  const [compare, setCompare] = useState(false);
  const [dlg, setDlg] = useState(null);
  const ask = (msg) => new Promise((res) => setDlg({ msg, res }));
  const answer = (v) => { dlg.res(v); setDlg(null); };

  const hasFile = Object.keys(treeData).length > 0;
  const statusOf = (id) => statuses[id] || 'review';
  const persist = (t = tasks, s = statuses, am = amounts) => saveWorkspace(fileBuffer, t, originalName, s, am);

  // 1. 앱 실행 시 이전 데이터 복구
  useEffect(() => {
    const initApp = async () => {
      const prevData = await loadWorkspace();
      if (prevData) {
        if (await ask("이전 작업 내역이 있습니다. 이어서 작업하시겠습니까?")) {
          const { workbook, departmentTree } = await parseExcelFile(prevData.fileBuffer);
          setFileBuffer(prevData.fileBuffer);
          setOriginalWorkbook(workbook);
          setTasks(prevData.tasks);
          setTreeData(departmentTree);
          setStatuses(prevData.statuses || {});
          setAmounts(prevData.amounts || {});
          setOriginalName(prevData.fileName);
        } else {
          await clearWorkspace();
        }
      }
      setIsLoading(false);
    };
    initApp();
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, []);

  // 2. 파일 업로드 / 샘플
  const loadBuffer = async (buffer, name) => {
    const { workbook, parsedTasks, departmentTree, statuses: st, amounts: am } = await parseExcelFile(buffer);
    setFileBuffer(buffer);
    setOriginalWorkbook(workbook);
    setTasks(parsedTasks);
    setTreeData(departmentTree);
    setStatuses(st);
    setAmounts(am);
    setOriginalName(name);
    setSelectedEmpId(null);
    await saveWorkspace(buffer, parsedTasks, name, st, am);
  };

  const [busy, setBusy] = useState(false);
  const handleSample = async (perTeam) => {
    const mod = import.meta.env.VITE_SAMPLE === '1' ? await import('./utils/sampleData') : null;
    if (!mod) return;
    setBusy(true);
    await new Promise((r) => setTimeout(r, 30)); // 로딩 표시가 먼저 그려지도록
    await loadBuffer(await mod.buildSampleBuffer(perTeam), perTeam ? `샘플_팀당${perTeam}명.xlsx` : '샘플_체크리스트.xlsx');
    setBusy(false);
  };

  const handleFileUpload = async (event) => {
    const file = event.target.files[0];
    if (!file) return;
    await loadBuffer(await file.arrayBuffer(), file.name);
  };


  // 3. 체크리스트 추가·수정·삭제·체크
  // 업무는 엑셀 한 칸에 쉼표로 묶이므로, 업무명 안의 쉼표는 가운뎃점으로 바꾼다
  const clean = (s) => s.replace(/\s*[,，]\s*/g, '·').replace(/\(완료\)$/, '').trim();
  const commit = (next) => { setTasks(next); persist(next, statuses); };
  const toggleTaskStatus = (id) => commit(tasks.map((t) => (t.id === id ? { ...t, isDone: !t.isDone } : t)));

  const addTask = () => {
    const text = newText.trim();
    if (!text || !selectedEmpInfo) return;
    const { empId, name, dept } = selectedEmpInfo;
    commit([...tasks, { id: `new-${Date.now()}`, row: null, empId, name, dept, task: clean(text), isDone: false }]);
    setNewText('');
  };
  const startEdit = (t) => { setEditId(t.id); setEditText(t.task); };
  const saveEdit = () => {
    const text = editText.trim();
    if (text) commit(tasks.map((t) => (t.id === editId ? { ...t, task: clean(text) } : t)));
    setEditId(null);
  };
  const deleteTask = async (t) => {
    if (await ask(`"${t.task}" 업무를 삭제할까요?`)) commit(tasks.filter((x) => x.id !== t.id));
  };

  // 금액 입력: 입력 중에는 화면만 바꾸고, 칸을 벗어날 때 저장
  const fmtNum = (n) => (n == null ? '' : Number(n).toLocaleString('ko-KR'));
  const setAmt = (empId, patch, save = false) => {
    const next = { ...amounts, [empId]: { refundType: 'refund', ...amounts[empId], ...patch } };
    setAmounts(next);
    if (save) persist(tasks, statuses, next);
  };
  const onAmtInput = (key) => (e) => {
    const d = e.target.value.replace(/[^\d]/g, '');
    setAmt(selectedEmpId, { [key]: d === '' ? null : Number(d) });
  };

  const setStatus = (empId, key) => {
    const next = { ...statuses, [empId]: key };
    setStatuses(next);
    persist(tasks, next, amounts);
  };

  // 4. 내보내기 및 초기화
  const handleExport = async () => {
    if (!originalWorkbook) return;
    const ok = await exportToExcel(originalWorkbook, tasks, originalName, statuses, allEmps, amounts);
    if (ok) await handleReset(false); // 내보내기 후 자동 초기화
  };

  const handleReset = async (askConfirm = true) => {
    if (!askConfirm || (await ask("모든 작업 내역을 삭제하고 초기화하시겠습니까?"))) {
      await clearWorkspace();
      setTasks([]);
      setTreeData({});
      setStatuses({});
      setAmounts({});
      setFileBuffer(null);
      setOriginalWorkbook(null);
      setOriginalName('');
      setSelectedEmpId(null);
      setFilter('all');
    }
  };

  const toggleDepartment = (deptName) => {
    setTreeData(prev => ({ ...prev, [deptName]: { ...prev[deptName], expanded: !prev[deptName].expanded } }));
  };

  // 데이터 파생
  const allEmps = Object.values(treeData).flatMap((d) => Object.values(d.employees));
  const counts = { all: allEmps.length, review: 0, confirmed: 0, error: 0 };
  allEmps.forEach((e) => { counts[statusOf(e.empId)] += 1; });
  const selectedEmpInfo = selectedEmpId ? allEmps.find((e) => e.empId === selectedEmpId) : null;
  const filteredTasks = tasks.filter(t => t.empId === selectedEmpId);
  const doneCount = filteredTasks.filter(t => t.isDone).length;
  const progressPercent = filteredTasks.length > 0 ? Math.round((doneCount / filteredTasks.length) * 100) : 0;
  const vars = toCssVars(compare ? DEFAULTS : params);

  const dialog = dlg && (
    <div className="modal" role="dialog" aria-modal="true">
      <div className="modal-box">
        <p>{dlg.msg}</p>
        <div className="row"><button className="btn" autoFocus onClick={() => answer(true)}>확인</button><button className="btn ghost" onClick={() => answer(false)}>취소</button></div>
      </div>
    </div>
  );

  const body = isLoading ? (
    <div className="center muted">데이터 확인 중...</div>
  ) : (
    <>
      <header className="topbar">
        <div className="row">
          <h1>Excel2Task</h1>
          {hasFile && (
            <div className="seg" role="group" aria-label="사이드바 위치">
              <button aria-label="사이드바 왼쪽" aria-pressed={sidebarPosition === 'left'} onClick={() => setSidebarPosition('left')}><PanelLeft size={16} /></button>
              <button aria-label="사이드바 오른쪽" aria-pressed={sidebarPosition === 'right'} onClick={() => setSidebarPosition('right')}><PanelRight size={16} /></button>
            </div>
          )}
        </div>
        <span className="badge"><ShieldCheck size={14} /> 서버 전송 없이 이 PC에서만 처리됩니다</span>
      </header>

      {!hasFile ? (
        <div className="center" style={{ flexDirection: 'column', gap: 'var(--gap)' }}>
          <label className="drop">
            <Upload size={28} />
            <strong>엑셀 파일을 끌어다 놓거나 클릭해서 올리세요</strong>
            <input type="file" accept=".xlsx" hidden onChange={handleFileUpload} />
          </label>
          {SAMPLE && (
            <div className="sample-row">
              <span className="muted">샘플 체험</span>
              <button className="btn ghost sm" disabled={busy} onClick={() => handleSample(0)}>소규모 (10명)</button>
              <button className="btn ghost sm" disabled={busy} onClick={() => handleSample(200)}>팀당 200명 (3팀)</button>
              <button className="btn ghost sm" disabled={busy} onClick={() => handleSample(300)}>팀당 300명 (3팀)</button>
              {busy && <span className="muted" role="status">만드는 중...</span>}
            </div>
          )}
        </div>
      ) : (
        <div className={`layout ${sidebarPosition}`}>
          <aside className="side">
            <div className="who">
              {selectedEmpInfo ? (
                <>
                  <div className="who-name">{selectedEmpInfo.name} <span className="muted">({selectedEmpInfo.empId})</span></div>
                  <div className="muted">{selectedEmpInfo.dept}</div>
                  <div className="prog-meta"><span>업무 진행 현황</span><strong>{progressPercent}%</strong></div>
                  <div className="bar"><div style={{ width: `${progressPercent}%` }} /></div>
                </>
              ) : <div className="muted">작업할 인원을 아래에서 선택해 주세요.</div>}
            </div>

            <div className={`filters v${(compare ? DEFAULTS : params).filterStyle}`} role="group" aria-label="상태 필터">
              {FILTERS.map((f) => {
                const pct = counts.all ? Math.round((counts[f.key] / counts.all) * 100) : 0;
                return (
                  <button key={f.key} className={`fbtn k-${f.key}`} aria-pressed={filter === f.key} data-zero={counts[f.key] === 0} onClick={() => setFilter(f.key)}>
                    <span className="sw" aria-hidden="true" />
                    <span className="fl">{f.label}</span>
                    <span className="fc">{counts[f.key]}</span>
                    {f.key !== 'all' && <span className="fp">{pct}%</span>}
                  </button>
                );
              })}
            </div>

            <div className="search">
              <Search size={15} />
              <input type="text" placeholder="이름, 사번, 부서 검색" value={searchQuery} onChange={(e) => setSearchQuery(e.target.value)} />
            </div>
            <nav className="tree">
              {Object.entries(treeData).map(([dept, data]) => {
                const emps = Object.values(data.employees).filter(emp =>
                  (filter === 'all' || statusOf(emp.empId) === filter) &&
                  (emp.name.includes(searchQuery) || emp.empId.includes(searchQuery) || emp.dept.includes(searchQuery)));
                if ((searchQuery || filter !== 'all') && emps.length === 0) return null;
                return (
                  <div key={dept} className="dept">
                    <button className="dept-btn" aria-expanded={data.expanded} onClick={() => toggleDepartment(dept)}>
                      {data.expanded ? <ChevronDown size={16} /> : <ChevronRight size={16} />}
                      <Folder size={15} /> <span>{dept}</span> <em>{emps.length}</em>
                    </button>
                    {data.expanded && emps.map(emp => (
                      <button key={emp.empId} className="emp" aria-current={selectedEmpId === emp.empId} onClick={() => setSelectedEmpId(emp.empId)}>
                        <span className={`dot st-${statusOf(emp.empId)}`} aria-hidden="true" />
                        <span className="emp-name">{emp.name}</span>
                        <span className="emp-id">{emp.empId}</span>
                        <span className="sr-only">{STATUS.find((s) => s.key === statusOf(emp.empId)).label}</span>
                      </button>
                    ))}
                  </div>
                );
              })}
            </nav>
          </aside>

          <main className="main">
            {selectedEmpInfo ? (
              <>
                <div className="main-head">
                  <h2>체크리스트</h2>
                  <span className="muted">{doneCount} / {filteredTasks.length} 완료</span>
                </div>

                <div className="status-bar" role="group" aria-label={`${selectedEmpInfo.name} 상태`}>
                  <span className="muted">상태</span>
                  {STATUS.map((s) => (
                    <button key={s.key} className={`seg-st k-${s.key}`} aria-pressed={statusOf(selectedEmpId) === s.key} onClick={() => setStatus(selectedEmpId, s.key)}>{s.label}</button>
                  ))}
                </div>

                <div className="card amounts" aria-label="연말정산 금액">
                  <label className="amt">
                    <span className="muted">총급여</span>
                    <span className="amt-box"><input inputMode="numeric" value={fmtNum(amounts[selectedEmpId]?.gross)} onChange={onAmtInput('gross')} onBlur={() => persist()} placeholder="0" /><em>원</em></span>
                  </label>
                  <label className="amt">
                    <span className="muted">결정세액</span>
                    <span className="amt-box"><input inputMode="numeric" value={fmtNum(amounts[selectedEmpId]?.tax)} onChange={onAmtInput('tax')} onBlur={() => persist()} placeholder="0" /><em>원</em></span>
                  </label>
                  <div className="amt">
                    <span className="amt-head">
                      <span className="muted">환급 / 추가납부 세액</span>
                      <span className="amt-type" role="group" aria-label="환급 또는 추가납부">
                        {[['refund', '환급'], ['pay', '추가납부']].map(([k, l]) => (
                          <button key={k} type="button" className={`t-${k}`} aria-pressed={(amounts[selectedEmpId]?.refundType || 'refund') === k} onClick={() => setAmt(selectedEmpId, { refundType: k }, true)}>{l}</button>
                        ))}
                      </span>
                    </span>
                    <span className="amt-box"><input inputMode="numeric" aria-label="환급 또는 추가납부 세액" value={fmtNum(amounts[selectedEmpId]?.refundAmt)} onChange={onAmtInput('refundAmt')} onBlur={() => persist()} placeholder="0" /><em>원</em></span>
                  </div>
                </div>

                <div className="card">
                  {filteredTasks.length === 0 && <div className="task muted">업무가 없습니다. 아래에서 추가해 주세요.</div>}
                  {filteredTasks.map((task) => (
                    <div key={task.id} className={`task ${task.isDone ? 'done' : ''}`}>
                      {editId === task.id ? (
                        <>
                          <input className="edit-input" autoFocus value={editText} onChange={(e) => setEditText(e.target.value)}
                            onKeyDown={(e) => { if (e.key === 'Enter') saveEdit(); if (e.key === 'Escape') setEditId(null); }} aria-label="업무 내용 수정" />
                          <button className="icon-btn" aria-label="저장" onClick={saveEdit}><Check size={16} /></button>
                          <button className="icon-btn" aria-label="취소" onClick={() => setEditId(null)}><X size={16} /></button>
                        </>
                      ) : (
                        <>
                          <label className="task-main">
                            <input type="checkbox" checked={task.isDone} onChange={() => toggleTaskStatus(task.id)} />
                            <span className="box"><Check size={14} strokeWidth={3} /></span>
                            <span className="task-text">{task.task}</span>
                          </label>
                          <button className="icon-btn" aria-label="업무 수정" onClick={() => startEdit(task)}><Pencil size={15} /></button>
                          <button className="icon-btn" aria-label="업무 삭제" onClick={() => deleteTask(task)}><Trash2 size={15} /></button>
                        </>
                      )}
                    </div>
                  ))}
                  <div className="task add">
                    <input className="edit-input" placeholder="새 업무 입력 후 Enter" value={newText} onChange={(e) => setNewText(e.target.value)}
                      onKeyDown={(e) => { if (e.key === 'Enter') addTask(); }} aria-label="새 업무" />
                    <button className="btn sm" onClick={addTask}><Plus size={14} /> 추가</button>
                  </div>
                </div>
              </>
            ) : <div className="center muted">좌측 목록에서 작업할 인원을 선택해 주세요.</div>}

            <div className="actions">
              <button className="btn" onClick={handleExport}><Download size={16} /> 원본 엑셀로 내보내기</button>
              <button className="btn danger" onClick={() => handleReset()}><RotateCcw size={16} /> 초기화 및 종료</button>
            </div>
          </main>
        </div>
      )}
    </>
  );

  return (
    <div className="app" style={vars} data-dark={(compare ? DEFAULTS : params).dark >= 1}>
      {body}
      {dialog}
      {SHOW_PANEL && <ControlPanel params={params} setParams={setParams} compare={compare} setCompare={setCompare} />}
    </div>
  );
}

export default App;
