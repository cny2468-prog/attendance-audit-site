const assert=require('node:assert/strict');
const X=require('../xlsx.full.min.js');const A=require('../audit-core.js');
function input(slot,name,rows){const w=X.utils.book_new();X.utils.book_append_sheet(w,X.utils.aoa_to_sheet(rows),'資料');return{slot,name,data:X.write(w,{type:'array',bookType:'xlsx'})};}
const monthly=input('monthly','月別.xlsx',[
 ['일자','번호','성명','출결구분','결시교시','사유'],
 ['2026.11.05',1,'테스트학생1','출석인정결석','','생리'],
 ['2026.11.02',15,'테스트학생15','출석인정조퇴','','생리'],
 ['2026.11.06',8,'테스트학생8','출석인정결석','','체험학습']
]);
const absence=slot=>input(slot,'申告.xlsx',[
 ['번호','성명','결석기간','결석신고구분'],[1,'테스트학생1','2026.11.05 ~ 2026.11.05','인정결석']
]);
const movement=(date='2026.11.02')=>input('parent','지각조퇴.xlsx',[
 ['번호','성명','신고종류','신고구분','신고기간(학부모)','접수기간(담임/교사)'],[15,'테스트학생15','조퇴','인정',date,date]
]);
const experience=input('parent','체험.xlsx',[
 ['번호','성명','신청서체험기간'],[8,'테스트학생8','2026.11.06 ~ 2026.11.06']
]);
const codes=['신고서누락','인정처리서류누락','체험학습서류누락'];
const evidenceIssues=r=>r.issues.filter(i=>codes.includes(i.code));
let r=A.audit([monthly,absence('recognized')],X);
assert.ok(!r.issues.some(i=>i.code==='신고서누락'),'다른 칸에 올린 일치 결석신고서도 내용으로 인식');
assert.equal(evidenceIssues(r).length,2);
assert.ok(evidenceIssues(r).every(i=>i.severity==='warning'),'아직 대조할 자료가 없는 것은 서류 누락 확정 오류가 아님');
r=A.audit([monthly,absence('recognized'),movement(),experience],X);
assert.equal(evidenceIssues(r).length,0,'지각조퇴·체험 자료를 학부모 칸에 올려도 내용에 따라 대조');
r=A.audit([monthly,absence('parent'),movement('2026.11.03'),experience],X);
assert.ok(r.issues.some(i=>i.code==='인정처리서류누락'&&i.severity==='error'),'자료가 읽혔지만 날짜가 다르면 차이를 계속 검출');
const wrongKind=input('experience','다른종류.xlsx',[
 ['번호','성명','결석기간','결석신고구분'],[8,'테스트학생8','2026.11.06 ~ 2026.11.06','인정결석']
]);
r=A.audit([monthly,absence('parent'),wrongKind],X);
assert.ok(r.issues.some(i=>i.code==='체험학습서류누락'&&i.severity==='warning'),'업로드 칸만으로 다른 종류의 서류를 증빙으로 인정하면 안 됨');

const movementWithBlankAcceptedDate = input('recognized', '다른이름.xlsx', [
  ['학년', '반', '번호', '성명', '신고종류', '신고구분', '신청일자', '신고기간(학부모)', '접수기간(담임/교사)'],
  [2, '2반', '015번', '테스트학생15', '조퇴', '인정', '2026.12.01', '2026년 11월 2일 12:00', null],
  [2, 4, 15, '다른반학생', '조퇴', '인정', '2026.11.02', '2026.11.02', null]
]);
r = A.audit([monthly, { ...movementWithBlankAcceptedDate, classNo: 2 }], X);
assert.equal(r.stats.evidence, 1, '학급이 표시된 신고서는 선택한 반만 대조');
assert.ok(!r.issues.some(i => i.code === '인정처리서류누락'), '교사 접수일이 비어 있으면 신고기간의 실제 출결일 사용');
assert.ok(r.issues.some(i => i.code === '신고서누락' && i.severity === 'warning'), '지각·조퇴·결과 신고서만으로 결석 신고서 누락을 판정하지 않음');

const wrongMonth = movement('2026.12.02');
r = A.audit([monthly, absence('parent'), wrongMonth, experience], X);
assert.ok(r.issues.some(i => i.code === '인정처리서류누락' && i.severity === 'warning'), '다른 달의 자료는 해당 월의 누락을 확정하는 근거가 될 수 없음');
assert.ok(r.issues.some(i => i.displayCode === '증빙대조보류' && i.detail.includes('2026-12')), '읽힌 자료의 월을 보여 줌');

const otherClass = input('parent', '다른반.xlsx', [
  ['학년', '반', '번호', '성명', '결석기간', '결석신고구분'],
  [2, 5, 1, '테스트학생1', '2026.11.05', '인정결석']
]);
r = A.audit([monthly, { ...otherClass, classNo: 2 }], X);
assert.equal(r.detected.find(f => f.name === '다른반.xlsx').status, 'otherClass');
assert.ok(r.issues.some(i => i.displayCode === '증빙대조보류' && i.detail.includes('다른 학급 기록만 있는 파일') && i.detail.includes('다른반.xlsx')));
assert.ok(r.issues.some(i => i.displayCode === '증빙대조보류' && i.detail.includes('증빙 파일이 올라와 있지 않습니다')));

const manual = { manual: true, slot: 'manual', name: '테스트학생15', date: '2026-11-02', category: '조퇴|인정', file: '확인한 증빙' };
r = A.audit([monthly, absence('parent'), manual, experience], X);
assert.equal(evidenceIssues(r).length, 0, '번호를 생략한 수기 기록도 유일한 이름과 날짜로 일치');

const differentStudent = { ...manual, no: '99' };
r = A.audit([monthly, differentStudent], X);
assert.ok(r.issues.some(i => i.code === '인정처리서류누락'), '성명이 같아도 기재된 번호가 다르면 일치하지 않음');

const namedAsMonthly = input('manager', '11월 출결현황 2학년2반.xlsx', [
  ['번호', '성명', '결석', null, null, '지각', null, null, '조퇴', null, null, '결과'],
  [null, null, ...Array.from({ length: 4 }, () => ['질병', '미인정', '기타']).flat()],
  [1, '테스트학생1', ...Array(12).fill(0)], [15, '테스트학생15', ...Array(12).fill(0)], [8, '테스트학생8', ...Array(12).fill(0)]
]);
r = A.audit([namedAsMonthly, monthly, absence('parent'), movement(), experience], X);
assert.equal(r.stats.summaryStudents, 3, '제목과 총계 열이 없는 기준표도 머리글로 판별');
assert.ok(!r.issues.some(i => i.code === '집계불일치'), '기준표에 없는 인정 열을 0회로 대조하지 않음');

const unreadable = { slot: 'recognized', name: '손상.odt', readError: '테스트 읽기 오류' };
r = A.audit([monthly, unreadable, absence('parent'), movement('2026.11.03'), experience], X);
assert.equal(r.stats.monthly, 3, '한 파일을 읽지 못해도 대조를 계속함');
assert.ok(r.issues.some(i => i.code === '파일읽기' && i.severity === 'warning'));
assert.ok(r.issues.some(i => i.code === '인정처리서류누락' && i.severity === 'warning'), '관련 자료가 깨져 있으면 미일치 판정을 보류');
assert.ok(r.issues.some(i => i.displayCode === '증빙대조보류' && i.detail.includes('열 수 없는 파일') && i.detail.includes('손상.odt')));

const acrossMonths = input('monthly', '다른월.xlsx', [
  ['일자', '번호', '성명', '출결구분', '사유'],
  ['2026.10.05', 1, '테스트학생1', '출석인정결석', '생리'],
  ['2026.12.01', 1, '테스트학생1', '출석인정결석', '생리']
]);
r = A.audit([monthly, acrossMonths], X);
assert.ok(!r.issues.some(i => i.code === '생리중복'), '서로 다른 월의 1회씩은 중복으로 세지 않음');
console.log('Evidence tests passed: content-based matching, unverified coverage, true date differences and wrong document types.');
