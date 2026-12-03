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
console.log('Evidence tests passed: content-based matching, unverified coverage, true date differences and wrong document types.');
