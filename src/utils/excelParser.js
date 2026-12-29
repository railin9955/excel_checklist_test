import ExcelJS from 'exceljs/dist/exceljs.min.js';

// 올린 엑셀의 양식을 그대로 읽는다.
// - 열 위치: 머리글(소속/부서, 사번, 이름/성명, 업무, 완료, 상태)로 찾는다. 못 찾으면 A~D.
// - 한 셀에 업무 여러 개(쉼표) / 한 행에 업무 하나, 둘 다 지원. 업무마다 원래 행 번호를 기억한다.
export const DONE = '(완료)';
const REV = { '확정': 'confirmed', '오류': 'error', '검토 필요': 'review', '검토필요': 'review' };
const ALIAS = {
  dept: ['소속', '부서', '팀', '부서명', '소속부서', '소속팀'],
  id: ['사번', '사원번호', '직원번호', '직번', '사원id', 'id'],
  name: ['이름', '성명', '직원명', '사원명', '성함'],
  task: ['업무', '할일', '작업', '업무내용', '업무명', '항목', '체크리스트', '내용'],
  done: ['완료', '완료여부', '처리', '처리여부', '체크', '확인'],
  status: ['상태'],
  gross: ['총급여', '총급여액', '급여총액'],
  tax: ['결정세액', '결정세액(소득세)'],
  refund: ['환급/추가납부세액', '환급추가납부세액', '환급/추가납부', '차감징수세액', '차감납부세액'],
};
const TRUE_MARK = /^(o|○|◯|●|v|✓|✔|y|yes|true|1|완료|done)$/i;
const norm = (s) => String(s ?? '').replace(/\s/g, '').toLowerCase();

export const cellText = (v) => {
  if (v == null) return '';
  if (typeof v === 'object') {
    if (v.richText) return v.richText.map((r) => r.text).join('');
    if ('result' in v || 'formula' in v) return String(v.result ?? '');
    return String(v.text ?? '');
  }
  return String(v);
};
export const toNum = (v) => { const t = cellText(v).replace(/[,\s원]/g, ''); return t === '' || isNaN(+t) ? null : +t; };
export const splitTasks = (text) => text.split(/[,，]/).map((s) => s.trim()).filter(Boolean);

// 머리글 행과 열 위치 찾기 (위쪽 10행 안에서 사번 또는 이름 머리글이 있는 행)
export const detectLayout = (ws) => {
  for (let r = 1; r <= Math.min(10, ws.rowCount); r++) {
    const cols = {};
    ws.getRow(r).eachCell((c, n) => {
      const t = norm(cellText(c.value));
      for (const [k, list] of Object.entries(ALIAS)) if (!cols[k] && list.includes(t)) cols[k] = n;
    });
    if (cols.id || cols.name) return { headerRow: r, dept: cols.dept || 0, id: cols.id || 0, name: cols.name || 0, task: cols.task || 4, done: cols.done || 0, status: cols.status || 0, gross: cols.gross || 0, tax: cols.tax || 0, refund: cols.refund || 0 };
  }
  return { headerRow: 1, dept: 1, id: 2, name: 3, task: 4, done: 0, status: 0, gross: 0, tax: 0, refund: 0 };
};

export const parseExcelFile = async (arrayBuffer) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(arrayBuffer);
  const ws = workbook.worksheets[0];
  const L = detectLayout(ws);
  const marks = { on: 'O', off: '' }; // 원본이 쓰던 완료 표시를 그대로 따라 쓴다
  let markSeen = false;

  const parsedTasks = [];
  const departmentTree = {};
  const statuses = {};
  const amounts = {}; // 사람별 { gross, tax, refundAmt, refundType }

  ws.eachRow((row, r) => {
    if (r <= L.headerRow) return;
    const empId = cellText(L.id ? row.getCell(L.id).value : '').trim();
    const name = cellText(L.name ? row.getCell(L.name).value : '').trim();
    // 사번·이름 없는 행, 합계·소계 행, 이름과 업무가 모두 빈 행은 사람이 아니므로 건너뜀
    if (!empId && !name) return;
    if (/^(합계|소계|총계|계|total|sum)$/i.test(norm(empId || name))) return;
    if (!name && L.name && !cellText(row.getCell(L.task).value).trim()) return;
    const key = empId || name;
    const dept = cellText(L.dept ? row.getCell(L.dept).value : '').trim() || '소속 없음';

    const items = splitTasks(cellText(row.getCell(L.task).value));
    const doneText = L.done ? cellText(row.getCell(L.done).value).trim() : '';
    if (L.done && doneText && !markSeen) { if (TRUE_MARK.test(doneText)) { marks.on = doneText; markSeen = true; } else marks.off = doneText; }
    items.forEach((item, i) => {
      let isDone = item.endsWith(DONE);
      const task = isDone ? item.slice(0, -DONE.length).trim() : item;
      if (!isDone && L.done && items.length === 1) isDone = TRUE_MARK.test(doneText);
      parsedTasks.push({ id: `${r}-${i}`, row: r, empId: key, name: name || key, dept, task, isDone });
    });

    const st = L.status && REV[norm(cellText(row.getCell(L.status).value))];
    if (st) statuses[key] = st;
    if (!amounts[key]) {
      const g = L.gross ? toNum(row.getCell(L.gross).value) : null;
      const t = L.tax ? toNum(row.getCell(L.tax).value) : null;
      const f = L.refund ? toNum(row.getCell(L.refund).value) : null;
      if (g != null || t != null || f != null) amounts[key] = { gross: g, tax: t, refundAmt: f == null ? null : Math.abs(f), refundType: f < 0 ? 'refund' : 'pay' };
    }

    if (!departmentTree[dept]) departmentTree[dept] = { expanded: true, employees: {} };
    const emps = departmentTree[dept].employees;
    if (!emps[key]) emps[key] = { name: name || key, empId: key, dept, row: r, rows: [] };
    emps[key].rows.push(r);
  });

  return { workbook, parsedTasks, departmentTree, statuses, amounts, layout: L, marks };
};
