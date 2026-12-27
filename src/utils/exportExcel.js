import { DONE, findStatusCol } from './excelParser';

const LABEL = { review: '검토 필요', confirmed: '확정', error: '오류' };

// 행을 추가·삭제하지 않고 셀 값만 바꾼다 → 행 밀림이 없어 셀 너비·서식·함수가 그대로 유지된다.
export const exportToExcel = async (workbook, tasks, originalFileName, statuses = {}, employees = []) => {
  try {
    const ws = workbook.worksheets[0];

    // 1) 업무 칸(D열): 사람의 행마다 업무를 쉼표로 묶어 다시 쓴다
    const byRow = new Map();
    employees.forEach((e) => byRow.set(e.row, []));
    tasks.forEach((t) => { if (byRow.has(t.row)) byRow.get(t.row).push(t.task + (t.isDone ? DONE : '')); });
    byRow.forEach((items, r) => { ws.getCell(r, 4).value = items.join(', '); });

    // 2) 상태: "상태" 열이 없으면 가장 오른쪽에 새 열을 만들고 머리글 서식을 이어받는다
    let col = findStatusCol(ws);
    if (!col) {
      col = ws.getRow(1).cellCount + 1;
      const head = ws.getCell(1, col);
      head.value = '상태';
      head.style = { ...ws.getCell(1, col - 1).style };
      ws.getColumn(col).width = 12;
    }
    employees.forEach((e) => { ws.getCell(e.row, col).value = LABEL[statuses[e.empId] || 'review']; });

    const buffer = await workbook.xlsx.writeBuffer();
    const name = `[업데이트]_${originalFileName || '체크리스트.xlsx'}`;
    // 아티팩트 환경: 직접 다운로드가 막혀 있어 다운로드 기능을 사용
    const dl = await window.claude?.use?.('downloads');
    if (dl) { await dl.save({ filename: name, data: buffer }); return true; }
    const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = window.URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = name;
    a.click();
    window.URL.revokeObjectURL(url);
    return true;
  } catch (error) {
    console.error('엑셀 내보내기 실패:', error);
    return false; // 취소·실패 시 작업 내역을 지우지 않음
  }
};
