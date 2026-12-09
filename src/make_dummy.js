// 더미 데이터 생성: 시트 = 월(24.5월 ~ 26.11월), 업체명 셀 병합, 증감사유는 특이사항만
const XLSX = require('xlsx');
const out = process.argv[2];

let seed = 20261209;
const rnd = () => ((seed = (seed * 1103515245 + 12345) % 2147483648) / 2147483648);
const pick = a => a[Math.floor(rnd() * a.length)];
const amt = () => (Math.round((rnd() * 4500 + 300) / 10) * 10).toLocaleString('ko-KR');

const vendors = [
  ['가온산업(주)',     ['설비정비', '크레인운전', '환경정비']],
  ['한빛기공(주)',     ['압연보조', '롤샵정비', '설비정비', '제품포장']],
  ['대성플랜트(주)',   ['원료하역', '구내운송']],
  ['미래환경(주)',     ['환경정비', '분진처리', '스크랩처리']],
  ['세원테크(주)',     ['전기정비', '계측유지보수']],
  ['동해물류(주)',     ['구내운송', '제품출하', '원료하역']],
];

const up = [
  () => `고로 정기보수 기간 대수리 작업 추가로 +${amt()}만원`,
  () => `작업물량 증가(생산량 증산)로 +${amt()}만원`,
  () => `임금 단가 인상분 소급 반영 +${amt()}만원`,
  () => `긴급 돌발정비 대응 인력 추가 투입 +${amt()}만원`,
  () => `휴일 특근 증가로 +${amt()}만원`,
  () => `신규 설비 가동에 따른 작업범위 확대 +${amt()}만원`,
];
const down = [
  () => `설 연휴로 작업일수 감소 -${amt()}만원`,
  () => `하계휴가 집중으로 투입인원 감소 -${amt()}만원`,
  () => `자동화 설비 도입으로 인원 2명 감축 -${amt()}만원`,
  () => `생산 감산에 따른 작업물량 감소 -${amt()}만원`,
  () => `전월 일회성 작업 종료로 -${amt()}만원`,
  () => `추석 연휴로 작업일수 감소 -${amt()}만원`,
];

const wb = XLSX.utils.book_new();
for (let y = 2024, m = 5; y < 2026 || (y === 2026 && m <= 11); m === 12 ? (y++, m = 1) : m++) {
  const name = `${String(y).slice(2)}.${m}월`;
  const aoa = [['업체명', '공종명', '실적 증감사유']];
  const merges = [];
  for (const [v, works] of vendors) {
    const start = aoa.length;
    works.forEach((w, i) => {
      let reason = '';
      if (rnd() < 0.38) {
        if (m === 2 && rnd() < 0.6) reason = down[0]();
        else if (m === 8 && rnd() < 0.6) reason = down[1]();
        else if ((m === 9 || m === 10) && rnd() < 0.4) reason = down[5]();
        else reason = rnd() < 0.5 ? pick(up)() : pick(down.slice(2, 5))();
      }
      aoa.push([i === 0 ? v : '', w, reason]);
    });
    if (works.length > 1) merges.push({ s: { r: start, c: 0 }, e: { r: start + works.length - 1, c: 0 } });
  }
  const ws = XLSX.utils.aoa_to_sheet(aoa);
  ws['!merges'] = merges;
  ws['!cols'] = [{ wch: 18 }, { wch: 14 }, { wch: 50 }];
  XLSX.utils.book_append_sheet(wb, ws, name);
}
XLSX.writeFile(wb, out);
console.log('sheets:', wb.SheetNames.length, wb.SheetNames[0], '~', wb.SheetNames.at(-1));
