const assert = require('node:assert/strict');
const Audit = require('../audit-core.js');
const XLSX = require('../xlsx.full.min.js');
function absence(start, end) {
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet([
    ['번호', '성명', '결석기간', '결석신고구분'],
    ['1', '테스트학생', `${start} ~ ${end}`, '질병결석']
  ]), '신고서');
  return Audit.parseAbsence(wb, XLSX).map(r => r.date);
}
const expected = ['10','11','12','13','16','17','18','20','23','24','25'].map(d => `2026-11-${d}`);
assert.deepEqual(absence('2026.11.10', '2026.11.25'), expected);
assert.deepEqual(absence('2026.11.14', '2026.11.15'), []);
assert.deepEqual(absence('2026.11.19', '2026.11.19'), []);
assert.deepEqual(absence('2027.11.19', '2027.11.19'), ['2027-11-19']);
// Weekends move with the year, including across year and leap-day boundaries.
assert.deepEqual(absence('2027.01.01', '2027.01.04'), ['2027-01-01', '2027-01-04']);
assert.deepEqual(absence('2028.02.28', '2028.03.01'), ['2028-02-28', '2028-02-29', '2028-03-01']);
assert.deepEqual(absence('2028.12.29', '2029.01.02'), ['2028-12-29', '2029-01-01', '2029-01-02']);
const xml = '<table:table-row>' + ['번호','성명','결석기간','결석신고구분'].map(s => `<table:table-cell><text:p>${s}</text:p></table:table-cell>`).join('') + '</table:table-row><table:table-row>' + ['1','테스트학생','2026.11.10 ~ 2026.11.25','질병결석'].map(s => `<table:table-cell><text:p>${s}</text:p></table:table-cell>`).join('') + '</table:table-row>';
assert.deepEqual(Audit.parseOdtContent(xml).records.map(r => r.date), expected);
const data = XLSX.write((() => { const w = XLSX.utils.book_new(); XLSX.utils.book_append_sheet(w, XLSX.utils.aoa_to_sheet([
  ['일자','번호','성명','출결구분'], ...expected.map(d => [d,'1','테스트학생','질병결석'])
]), '현황'); return w; })(), {type:'array', bookType:'xlsx'});
const result = Audit.audit([{slot:'monthly',name:'現況.xlsx',data}, {slot:'parent',name:'신고서.odt',odtContent:xml}], XLSX);
assert.equal(result.issues.filter(i => ['기준기록누락','신고서누락','구분불일치'].includes(i.code)).length, 0);
const missing = Audit.audit([{slot:'monthly',name:'現況.xlsx',data}, {slot:'parent',name:'신고서.odt',odtContent:xml.replace('2026.11.25','2026.11.24')}], XLSX);
assert.equal(missing.issues.filter(i => i.code === '신고서누락').length, 1, '실제 수업일의 누락은 계속 검출');
console.log('School-day tests passed (multiple years, leap day, year boundary, closure, XLSX/ODT, real missing record).');
