import { DONE, detectLayout, cellText } from './excelParser';

const LABEL = { review: '검토 필요', confirmed: '확정', error: '오류' };
const TRUE_MARK = /^(o|○|◯|●|v|✓|✔|y|yes|true|1|완료|done)$/i;

// 올린 양식 그대로 내보낸다. 행을 추가·삭제하지 않고, 값이 바뀐 셀만 고쳐 쓴다.
// → 셀 너비·서식·함수가 유지되고, 바뀌지 않은 칸의 함수도 그대로 남는다.
export const exportToExcel = async (workbook, tasks, originalFileName, statuses = {}, employees = [], amounts = {}) => {
  try {
    const ws = workbook.worksheets[0];
    const L = detectLayout(ws);
    // 원본의 완료 표시(O, ○ 등) 찾기
    let on = 'O';
    if (L.done) ws.eachRow((row, r) => { const t = cellText(row.getCell(L.done).value).trim(); if (r > L.headerRow && TRUE_MARK.test(t) && on === 'O') on = t; });

    const setIfChanged = (r, c, v) => { const cell = ws.getCell(r, c); if (cellText(cell.value) !== v) cell.value = v; };

    // 1) 업무를 원래 행에 다시 배치. 새로 추가한 업무는 그 사람의 빈 행 → 없으면 마지막 행에 쉼표로
    const byRow = new Map();
    employees.forEach((e) => e.rows.forEach((r) => byRow.set(r, [])));
    tasks.filter((t) => t.row != null && byRow.has(t.row)).forEach((t) => byRow.get(t.row).push(t));
    tasks.filter((t) => t.row == null || !byRow.has(t.row)).forEach((t) => {
      const e = employees.find((x) => x.empId === t.empId);
      if (!e) return;
      const empty = e.rows.find((r) => byRow.get(r).length === 0);
      byRow.get(empty ?? e.rows[e.rows.length - 1]).push(t);
    });

    // 2) 행마다 쓰기: 업무 하나 + 완료 열이 있으면 완료 열에, 아니면 "업무명(완료)"
    byRow.forEach((list, r) => {
      const single = L.done && list.length <= 1;
      setIfChanged(r, L.task, list.map((t) => t.task + (!single && t.isDone ? DONE : '')).join(', '));
      if (L.done) setIfChanged(r, L.done, list.length && list.every((t) => t.isDone) ? on : '');
    });

    // 3) 새 열은 가장 오른쪽에 차례로 만들고 머리글 서식을 이어받는다 (금액 열 → 상태 열)
    let next = Math.max(ws.columnCount, ws.getRow(L.headerRow).cellCount) + 1;
    const ensure = (c, label, width) => {
      if (c) return c;
      const col = next++;
      const head = ws.getCell(L.headerRow, col);
      head.value = label;
      head.style = { ...ws.getCell(L.headerRow, col - 1).style };
      ws.getColumn(col).width = width;
      return col;
    };

    // 금액: 입력한 값이 하나라도 있거나 원본에 열이 있을 때만. 한 사람이 여러 행이면 첫 행에만 (합계 중복 방지)
    const anyAmt = Object.values(amounts).some((a) => a && (a.gross != null || a.tax != null || a.refundAmt != null));
    if (anyAmt || L.gross || L.tax || L.refund) {
      const cols = { gross: ensure(L.gross, '총급여', 14), tax: ensure(L.tax, '결정세액', 14), refund: ensure(L.refund, '환급/추가납부세액', 18) };
      employees.forEach((e) => {
        const a = amounts[e.empId] || {};
        const vals = { gross: a.gross, tax: a.tax, refund: a.refundAmt == null ? null : (a.refundType === 'refund' ? -a.refundAmt : a.refundAmt) };
        Object.entries(cols).forEach(([k, c]) => {
          const cell = ws.getCell(e.rows[0], c);
          const v = vals[k] ?? null;
          if (cellText(cell.value) === String(v ?? '')) return;
          cell.value = v;
          if (v != null) cell.numFmt = '#,##0';
        });
      });
    }

    // 상태 (환급/추가납부 세액: 환급은 음수(-), 추가납부는 양수)
    const col = ensure(L.status, '상태', 12);
    employees.forEach((e) => e.rows.forEach((r) => setIfChanged(r, col, LABEL[statuses[e.empId] || 'review'])));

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
