import ExcelJS from 'exceljs/dist/exceljs.min.js';

// 양식: 한 사람 = 한 행. A 소속 / B 사번 / C 이름 / D 업무(쉼표 구분, 완료는 "업무명(완료)")
// D열 오른쪽의 다른 열은 그대로 두고, 맨 오른쪽 "상태" 열이 있으면 읽는다.
export const DONE = '(완료)';
const REV = { '확정': 'confirmed', '오류': 'error', '검토 필요': 'review' };

export const findStatusCol = (ws) => {
  let col = 0;
  ws.getRow(1).eachCell((c, n) => { if (String(c.value).trim() === '상태') col = n; });
  return col;
};

const cellText = (v) => {
  if (v == null) return '';
  if (typeof v === 'object') return v.richText ? v.richText.map((r) => r.text).join('') : String(v.result ?? v.text ?? '');
  return String(v);
};

export const splitTasks = (text) => text.split(/[,，]/).map((s) => s.trim()).filter(Boolean);

export const parseExcelFile = async (arrayBuffer) => {
  const workbook = new ExcelJS.Workbook();
  await workbook.xlsx.load(arrayBuffer);

  const worksheet = workbook.worksheets[0];
  const statusCol = findStatusCol(worksheet);
  const parsedTasks = [];
  const departmentTree = {};
  const statuses = {};

  worksheet.eachRow((row, rowNumber) => {
    if (rowNumber === 1) return; // 헤더 제외
    const empId = cellText(row.getCell(2).value).trim();
    if (!empId) return; // 사번 없는 행(합계·메모 등)은 업무가 아님

    const dept = cellText(row.getCell(1).value).trim() || '소속 없음';
    const name = cellText(row.getCell(3).value).trim() || '이름 없음';
    splitTasks(cellText(row.getCell(4).value)).forEach((item, i) => {
      const isDone = item.endsWith(DONE);
      const task = isDone ? item.slice(0, -DONE.length).trim() : item;
      parsedTasks.push({ id: `${rowNumber}-${i}`, row: rowNumber, empId, name, dept, task, isDone });
    });

    const st = statusCol && REV[cellText(row.getCell(statusCol).value).trim()];
    if (st) statuses[empId] = st;

    if (!departmentTree[dept]) departmentTree[dept] = { expanded: true, employees: {} };
    if (!departmentTree[dept].employees[empId]) departmentTree[dept].employees[empId] = { name, empId, dept, row: rowNumber };
  });

  return { workbook, parsedTasks, departmentTree, statuses };
};
