const assert = require('node:assert/strict');
const X = require('../xlsx.full.min.js');
const A = require('../audit-core.js');
function book(rows, merges=[]) { const w=X.utils.book_new(),s=X.utils.aoa_to_sheet(rows);s['!merges']=merges;X.utils.book_append_sheet(w,s,'현황');return w; }
const header=['일자','번호','성명','출결구분','결시교시','사유'];
const w=book([header,
 ['2026.11.17',5,'테스트학생','질병지각','조회'],
 ['2026.11.24',null,null,'출석인정결석','조회,1교시','생리'],
 ['2026.11.26',null,null,null,'7교시'],
 ['2026.11.03',6,'두번째학생',null,'1교시']
],[{s:{r:1,c:1},e:{r:3,c:1}},{s:{r:1,c:2},e:{r:3,c:2}}]);
const p=A.parseMonthly(w,X);
assert.equal(p.records.filter(r=>r.category==='결석|인정').length,1,'일반 빈칸에 앞 행 인정결석을 복사하면 안 됨');
assert.equal(p.warnings.filter(r=>r.code==='출결구분미기재').length,2);
assert.equal(p.warnings.filter(r=>r.severity==='error').length,0);
const merged=book([header,
 ['2026.11.03',16,'병합학생','출석인정조퇴','4교시','사유'],
 ['2026.11.04',null,null,null,null,null],
 ['2026.11.05',null,null,null,null,null],
 ['2026.11.06',17,'다음학생',null,'7교시',null]
],[1,2,3,4,5].map(c=>({s:{r:1,c},e:{r:3,c}})));
const m=A.parseMonthly(merged,X);
assert.equal(m.records.length,3,'실제 병합 범위 안에서는 구분을 읽어야 함');
assert.ok(m.records.every(r=>r.category==='조퇴|인정'&&r.period==='4교시'&&r.evidenceReason==='사유'));
assert.equal(m.warnings[0].code,'출결구분미기재','다음 학생으로 구분이 이어지면 안 됨');
const offset=book([[],[],header,['2026.11.03',16,'병합학생','질병결석'],['2026.11.04',null,null,null]], [1,2,3].map(c=>({s:{r:3,c},e:{r:4,c}})));
assert.equal(A.parseMonthly(offset,X).records.length,2,'첫 행이 비어 있는 시트의 병합 좌표');
const evidence=book([['번호','성명','결석기간','결석신고구분'],[5,'테스트학생','2026.11.24 ~ 2026.11.24','인정결석']]);
const input=(slot,name,w)=>({slot,name,data:X.write(w,{type:'array',bookType:'xlsx'})});
const result=A.audit([input('monthly','월별.xlsx',w),input('parent','신고서.xlsx',evidence)],X);
assert.equal(result.issues.filter(i=>i.code==='신고서누락').length,0,'빈칸에서 가짜 결석과 가짜 신고서 누락을 만들지 않아야 함');
assert.equal(result.stats.monthly,2);
console.log('Monthly merged-cell tests passed: ordinary blanks, real merges, student boundaries, row offsets and false missing documents.');
