import ExcelJS from 'exceljs/dist/exceljs.min.js';

// 더미 데이터: 4개 부서, 동명이인(김민준 2명, 사번으로 구분) 포함
const PEOPLE = [
  ['재무팀', 'F1001', '김민준'], ['재무팀', 'F1002', '이서연'], ['재무팀', 'F1003', '김민준'],
  ['인사팀', 'H2001', '박지우'], ['인사팀', 'H2002', '최하윤'],
  ['총무팀', 'G3001', '정도윤'], ['총무팀', 'G3002', '강서준'], ['총무팀', 'G3003', '윤지아'],
  ['영업팀', 'S4001', '임예준'], ['영업팀', 'S4002', '한소율'],
];
const TASKS = [
  '연말정산 안내문 발송', '소득·세액공제 증명서류 수집', '부양가족 등록 내용 확인',
  '의료비·교육비 자료 검토', '공제 항목 시스템 입력', '오류 항목 수정 요청', '최종 제출 확인',
];

// 대규모: 팀당 perTeam명을 만든다 (이름은 조합이라 동명이인이 자연스럽게 생기고, 사번으로 구분)
const SUR = '김이박최정강조윤장임한오서신권황안송류전홍고문양손배백허유남심노하곽성차주우구민나진지엄채원천방공현함변염여추도소석선설마길연위표명기반왕금옥육인맹제모남탁국'; 
const GIV = ['민준','서연','지우','하윤','도윤','서준','지아','예준','소율','시우','하준','지호','수아','유진','현우','예린','주원','가은','건우','다은','은서','선우','채원','태윤','나연','승현','민서','재윤','시은','유나'];
const TEAMS = ['재무팀', '인사팀', '총무팀', '영업팀', '기획팀', '개발팀'];

const buildLarge = (perTeam, teamCount = 3) => {
  const people = [];
  let seed = 7;
  const rnd = (n) => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return seed % n; };
  for (let t = 0; t < teamCount; t++) {
    for (let i = 1; i <= perTeam; i++) {
      const name = SUR[rnd(30)] + GIV[rnd(GIV.length)];
      people.push([TEAMS[t], `${'FHGSPD'[t]}${String(t + 1)}${String(i).padStart(4, '0')}`, name]);
    }
  }
  return people;
};

export const buildSampleBuffer = async (perTeam = 0) => {
  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('연말정산');
  ws.addRow(['소속', '사번', '이름', '업무', '비고', '상태']);
  ws.getRow(1).font = { bold: true };
  ws.columns = [{ width: 12 }, { width: 10 }, { width: 10 }, { width: 90 }, { width: 14 }, { width: 12 }];
  (perTeam ? buildLarge(perTeam) : PEOPLE).forEach(([dept, id, name], i) => {
    const n = 4 + (i % 4); // 사람마다 4~7개 업무
    const items = TASKS.slice(0, n).map((t, k) => ((k + i) % 3 === 0 ? `${t}(완료)` : t));
    ws.addRow([dept, id, name, items.join(', '), '', ['검토 필요', '확정', '오류', '검토 필요', '확정'][i % 5]]);
  });
  return wb.xlsx.writeBuffer();
};
