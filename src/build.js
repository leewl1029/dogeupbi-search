// 1) 라이브러리를 HTML에 내장(오프라인 동작)  2) 파싱 로직을 더미 데이터로 검증
const fs = require('fs'), path = require('path'), XLSX = require('xlsx');
const [, , outHtml, sample] = process.argv;
const tpl = fs.readFileSync(path.join(__dirname, 'template.html'), 'utf8');
const lib = fs.readFileSync(require.resolve('xlsx/dist/xlsx.full.min.js')).toString('base64');
fs.writeFileSync(outHtml, tpl.replace('__XLSX_B64__', () => lib), 'utf8');
console.log('HTML 크기:', (fs.statSync(outHtml).size / 1024).toFixed(0) + 'KB');

const code = tpl.split('//__PARSE_START__')[1].split('//__PARSE_END__')[0];
const { parseWorkbook } = new Function(code + '; return { parseWorkbook };')();
const db = parseWorkbook(XLSX, XLSX.readFile(sample));
console.log('월:', db.months.length, '| 행:', db.records.length, '| 사유 기재:', db.records.filter(r => r.reason).length);
console.log('업체명 빈칸 행:', db.records.filter(r => !r.vendor).length);
const q = db.records.filter(r => r.vendor === '한빛기공(주)' && r.work === '설비정비' && r.key >= 202403 && r.key <= 202502 && r.reason);
console.log('\n[테스트] 한빛기공(주) 24.3~25.2 설비정비:');
q.forEach(r => console.log(' ', r.label.padEnd(6), r.reason));
