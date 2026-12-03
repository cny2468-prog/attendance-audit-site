(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  root.AttendanceAudit = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  const EVENT_TYPES = ['결석', '지각', '조퇴', '결과'];
  const REASONS = ['질병', '미인정', '기타', '인정'];
  const LABELS = Object.fromEntries(EVENT_TYPES.flatMap(e => REASONS.map(r => [`${e}|${r}`, `${r}${e}`])));

  const clean = value => value == null ? '' : String(value).replace(/\s+/g, '').trim();
  const number = value => Number(clean(value).replace(/[^0-9.-]/g, '')) || 0;
  const date = value => {
    const m = String(value == null ? '' : value).match(/(20\d{2})[.\-/년\s]+(\d{1,2})[.\-/월\s]+(\d{1,2})/);
    return m ? `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}` : '';
  };
  const category = value => {
    const v = clean(value).replace('출석인정', '인정').replace('인정결석', '인정결석');
    const event = EVENT_TYPES.find(x => v.includes(x));
    let reason = REASONS.find(x => v.includes(x));
    if (!reason && v.includes('인정')) reason = '인정';
    return event && reason ? `${event}|${reason}` : '';
  };
  const rowKey = row => `${row.no || row.name}|${row.date}|${row.category}`;
  const PARENT_NICE_REQUIRED = new Set(['결석|질병', '결석|인정', '조퇴|인정', '지각|인정']);
  const requiresParentNice = row => PARENT_NICE_REQUIRED.has(row.category);
  const requiredEvidence = row => {
    const reason = row.evidenceReason || row.reason || '';
    if (row.category === '지각|인정' || row.category === '조퇴|인정') return { slots: ['recognized'], code: '인정처리서류누락', label: '인정 지각·조퇴 처리 서류' };
    if (row.category === '결석|질병') return { slots: ['parent'], code: '신고서누락', label: '질병결석 신고서' };
    if (row.category !== '결석|인정') return null;
    if (/체험/.test(reason)) return { slots: ['experience'], code: '체험학습서류누락', label: '체험학습 서류' };
    if (/대회|훈련|선수단|경기|행사|참가/.test(reason)) return { slots: ['official'], code: '공문누락', label: '출석인정 공문' };
    return { slots: ['parent'], code: '신고서누락', label: '학부모 나이스 신고서' };
  };
  const EVIDENCE_TYPES = { parent: ['absence', 'movement'], recognized: ['movement'], experience: ['experience'], official: ['official'] };
  const acceptsEvidence = (needed, evidence) => evidence.slot === 'manual' || needed.slots.some(slot => (EVIDENCE_TYPES[slot] || []).includes(evidence.sourceType));
  const subjectParticle = value => {
    const code = String(value || '').trim().charCodeAt(String(value || '').trim().length - 1) - 0xAC00;
    return code >= 0 && code < 11172 && code % 28 ? '이' : '가';
  };

  function rowsOf(workbook) {
    return workbook.SheetNames.flatMap(name => {
      const sheet = workbook.Sheets[name];
      return [{ name, rows: root.XLSX ? root.XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null, raw: false }) : [] }];
    });
  }

  function workbookRows(workbook, XLSX) {
    return workbook.SheetNames.map(name => {
      const sheet = workbook.Sheets[name];
      return { name, rows: XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null, raw: false }), merges: sheet['!merges'] || [], rowOffset: sheet['!ref'] ? XLSX.utils.decode_range(sheet['!ref']).s.r : 0 };
    });
  }

  function detect(workbook, XLSX) {
    const sheets = workbookRows(workbook, XLSX);
    const all = sheets.flatMap(s => s.rows).flat().map(clean);
    if (all.includes('일자') && all.includes('출결구분')) return 'monthly';
    if (all.some(v => v.includes('학급별출결현황')) || (all.includes('수업일수') && all.includes('결석총계'))) return 'summary';
    if (all.includes('결석기간') && all.includes('결석신고구분')) return 'absence';
    if (all.includes('신고종류') && all.some(v => v.includes('신고기간'))) return 'movement';
    if (all.includes('신청서체험기간') && all.includes('성명')) return 'experience';
    return 'generic';
  }

  function findHeader(rows, required) {
    return rows.findIndex(row => required.every(word => row.some(cell => clean(cell).includes(word))));
  }

  function parseMonthly(workbook, XLSX) {
    const records = [], warnings = [];
    for (const { name: sheet, rows, merges, rowOffset } of workbookRows(workbook, XLSX)) {
      const h = findHeader(rows, ['일자', '성명', '출결구분']);
      if (h < 0) continue;
      const head = rows[h].map(clean);
      const idx = key => head.findIndex(v => v.includes(key));
      const cols = { date: idx('일자'), no: idx('번호'), name: idx('성명'), type: idx('출결구분'), period: idx('결시교시'), reason: idx('사유') };
      // Only a real merged cell inherits its top-left value. An ordinary
      // empty category is not another occurrence of the preceding category.
      const cell = (row, col) => {
        const merged = merges.find(m => m.s.r <= row + rowOffset && m.e.r >= row + rowOffset && m.s.c <= col && m.e.c >= col);
        return merged ? rows[merged.s.r - rowOffset]?.[merged.s.c] : rows[row]?.[col];
      };
      let currentNo = '', currentName = '';
      for (let i = h + 1; i < rows.length; i++) {
        const r = rows[i];
        const d = date(r[cols.date]);
        if (!d) continue;
        const nextNo = clean(cell(i, cols.no)), nextName = clean(cell(i, cols.name)), currentType = clean(cell(i, cols.type));
        if (nextNo) currentNo = nextNo;
        if (nextName) currentName = nextName;
        const rowReason = clean(r[cols.reason]), currentReason = clean(cell(i, cols.reason));
        const cat = category(currentType);
        const rec = { date: d, no: currentNo, name: currentName, category: cat, type: currentType, period: clean(cell(i, cols.period)), reason: rowReason, evidenceReason: currentReason, sheet, row: i + 1 + rowOffset };
        if (!currentNo || !currentName) warnings.push({ severity: 'error', code: '기준파일형식', message: `${d} 행에 학생 번호 또는 이름이 없습니다.`, detail: `${sheet} ${i + 1}행` });
        else if (!currentType) warnings.push({ severity: 'warning', code: '출결구분미기재', message: `${currentNo}번 ${currentName} ${d} 행의 출결 구분이 비어 있습니다.`, detail: '원본의 병합되지 않은 빈칸입니다. 앞 행의 구분을 복사하지 않고 횟수·신고서 누락 대조에서 제외했습니다. 원본에서 해당 행의 구분을 확인해 주세요.' });
        else if (!cat) warnings.push({ severity: 'error', code: '기준파일형식', message: `${currentName} ${d}의 출결구분을 해석할 수 없습니다.`, detail: currentType });
        else records.push(rec);
      }
    }
    return { records, warnings };
  }

  function parseSummary(workbook, XLSX) {
    const records = [];
    for (const { rows } of workbookRows(workbook, XLSX)) {
      const h = findHeader(rows, ['번호', '성명', '결석', '지각', '조퇴', '결과']);
      if (h < 0 || !rows[h + 1]) continue;
      const top = rows[h].map(clean), sub = rows[h + 1].map(clean);
      const mapping = {};
      let event = '';
      for (let c = 0; c < Math.max(top.length, sub.length); c++) {
        if (EVENT_TYPES.includes(top[c])) event = top[c];
        else if (top[c] && !EVENT_TYPES.includes(top[c])) event = '';
        if (event && REASONS.includes(sub[c])) mapping[c] = `${event}|${sub[c]}`;
      }
      for (let i = h + 2; i < rows.length; i++) {
        const r = rows[i], no = clean(r[0]), name = clean(r[1]);
        if (!/^\d+$/.test(no) || !name) continue;
        const counts = Object.fromEntries(Object.keys(LABELS).map(k => [k, 0]));
        for (const [c, cat] of Object.entries(mapping)) counts[cat] = number(r[Number(c)]);
        records.push({ no, name, counts });
      }
    }
    return records;
  }

  function parseSummaryPdfText(text) {
    const records = [], lines = String(text || '').split(/\r?\n/);
    const firstData = lines.findIndex(line => /^\d+\s+\S+\s+\d+(?:\s+\d+){12,}/.test(line.trim()));
    if (firstData < 0) return records;
    const header = lines.slice(0, firstData).join('\n');
    // Twelve category cells plus four totals also make sixteen numbers. Use the
    // table headings, not that ambiguous number count, to identify the columns.
    const firstCells = lines[firstData].trim().split(/\s+/).slice(3);
    const numericCount = firstCells.findIndex(value => !/^\d+$/.test(value));
    const count = numericCount < 0 ? firstCells.length : numericCount;
    // Vertical headings may be extracted as "총 총 총 총" / "계 계 계 계".
    // Twenty cells unambiguously mean sixteen categories plus four totals;
    // sixteen cells still require headings to distinguish the two formats.
    const totalsHeading = (header.match(/총\s*계/g) || []).length >= 4 || /총(?:\s+총){3}/.test(header);
    if (![12, 16, 20].includes(count)) return records;
    const hasTotals = count === 20 || (count === 16 && totalsHeading);
    const reasons = count === 12 || (count === 16 && hasTotals) ? REASONS.slice(0, 3) : REASONS;
    const categoryCount = EVENT_TYPES.length * reasons.length;
    const expectedCount = categoryCount + (hasTotals ? EVENT_TYPES.length : 0);
    for (const line of lines) {
      const tokens = line.trim().split(/\s+/);
      if (!/^\d+$/.test(tokens[0]) || tokens.length < 15 || !tokens[1] || !/^\d+$/.test(tokens[2])) continue;
      const cells = tokens.slice(3, 3 + expectedCount);
      // Fail closed rather than shifting cells or silently omitting a student.
      if (cells.length !== expectedCount || cells.some(v => !/^\d+$/.test(v)) || /^\d+$/.test(tokens[3 + expectedCount] || '')) return [];
      const values = cells.map(Number);
      // NAIS totals exclude attendance-recognized events, even when their
      // separate columns are displayed alongside illness/unexcused/other.
      if (hasTotals && EVENT_TYPES.some((_, i) => reasons.reduce((sum, reason, j) => sum + (reason === '인정' ? 0 : values[i * reasons.length + j]), 0) !== values[categoryCount + i])) return [];
      const counts = Object.fromEntries(Object.keys(LABELS).map(k => [k, 0]));
      EVENT_TYPES.forEach((event, eventIndex) => reasons.forEach((reason, reasonIndex) => {
        counts[`${event}|${reason}`] = values[eventIndex * reasons.length + reasonIndex];
      }));
      records.push({ no: tokens[0], name: tokens[1], counts, comparedCategories: EVENT_TYPES.flatMap(event => reasons.map(reason => `${event}|${reason}`)) });
    }
    return records;
  }

  function expandRange(text) {
    const matches = String(text || '').match(/20\d{2}[.\-/]\d{1,2}[.\-/]\d{1,2}/g) || [];
    const start = date(matches[0]), end = date(matches[1] || matches[0]);
    if (!start) return [];
    const [sy, sm, sd] = start.split('-').map(Number), [ey, em, ed] = end.split('-').map(Number);
    const out = [], d = new Date(Date.UTC(sy, sm - 1, sd)), limit = new Date(Date.UTC(ey, em - 1, ed));
    while (d <= limit && out.length < 370) { out.push(d.toISOString().slice(0, 10)); d.setUTCDate(d.getUTCDate() + 1); }
    return out;
  }
  // School closure confirmed by the school; keep dates specific to their year.
  const SCHOOL_CLOSURES = new Set(['2026-11-19']);
  const schoolDates = dates => dates.filter(value => { const day = new Date(`${value}T00:00:00Z`).getUTCDay(); return day !== 0 && day !== 6 && !SCHOOL_CLOSURES.has(value); });

  function parseAbsence(workbook, XLSX) {
    const records = [];
    for (const { rows } of workbookRows(workbook, XLSX)) {
      const h = findHeader(rows, ['성명', '결석기간', '결석신고구분']);
      if (h < 0) continue;
      const head = rows[h].map(clean), ix = key => head.findIndex(v => v.includes(key));
      for (let i = h + 1; i < rows.length; i++) {
        const r = rows[i], name = clean(r[ix('성명')]), no = clean(r[ix('번호')]), cat = category(r[ix('결석신고구분')]);
        if (!name || !cat) continue;
        for (const d of schoolDates(expandRange(r[ix('결석기간')]))) records.push({ no, name, date: d, category: cat, sourceRow: i + 1 });
      }
    }
    return records;
  }

  function parseMovement(workbook, XLSX) {
    const records = [];
    for (const { rows } of workbookRows(workbook, XLSX)) {
      const h = findHeader(rows, ['신고종류', '성명', '신고구분']);
      if (h < 0) continue;
      const head = rows[h].map(clean), ix = key => head.findIndex(v => v.includes(key));
      const dateCol = ix('접수기간') >= 0 ? ix('접수기간') : ix('신청일자');
      for (let i = h + 1; i < rows.length; i++) {
        const r = rows[i], name = clean(r[ix('성명')]), no = clean(r[ix('번호')]);
        const d = date(r[dateCol]), cat = category(`${r[ix('신고구분')] || ''}${r[ix('신고종류')] || ''}`);
        if (name && d && cat) records.push({ no, name, date: d, category: cat, sourceRow: i + 1 });
      }
    }
    return records;
  }

  function parseExperience(workbook, XLSX) {
    const records = [];
    for (const { rows } of workbookRows(workbook, XLSX)) {
      const h = findHeader(rows, ['성명', '신청서체험기간']);
      if (h < 0) continue;
      const head = rows[h].map(clean), ix = key => head.findIndex(v => v.includes(key));
      for (let i = h + 1; i < rows.length; i++) {
        const r = rows[i], name = clean(r[ix('성명')]), no = clean(r[ix('번호')]);
        if (!name) continue;
        for (const d of schoolDates(expandRange(r[ix('신청서체험기간')]))) records.push({ no, name, date: d, category: '결석|인정', sourceRow: i + 1 });
      }
    }
    return records;
  }

  const decodeXml = value => String(value || '').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n)));
  const xmlText = value => clean(decodeXml(String(value || '').replace(/<[^>]+>/g, ' ')));
  const odtPlainText = xml => decodeXml(String(xml || '').replace(/<text:p\b[^>]*>/g, '\n').replace(/<text:tab\s*\/>/g, ' ').replace(/<[^>]+>/g, ' ')).replace(/[ \t]+/g, ' ').replace(/ *\n */g, '\n');
  function odtRows(xml) {
    const rows = [];
    const rowPattern = /<table:table-row\b[^>]*>([\s\S]*?)<\/table:table-row>/g;
    let row;
    while ((row = rowPattern.exec(String(xml || '')))) {
      const cells = [], cellPattern = /<table:table-cell\b[^>]*>([\s\S]*?)<\/table:table-cell>|<table:covered-table-cell\b[^>]*\/>/g;
      let cell;
      while ((cell = cellPattern.exec(row[1]))) cells.push(xmlText(cell[1] || ''));
      if (cells.length) rows.push(cells);
    }
    return rows;
  }
  function parseOfficialOdt(xml, targetClass) {
    const text = odtPlainText(xml);
    if (!/출석\s*인정\s*결석|출석인정결석/.test(text)) return [];
    const yearMatch = text.match(/(20\d{2})\s*[.년]/), year = yearMatch ? Number(yearMatch[1]) : new Date().getFullYear();
    const periodMatch = text.match(/출석\s*인정\s*결석\s*일수\s*:\s*([^\n]+)/) || text.match(/출석인정결석\s*일수\s*:\s*([^\n]+)/);
    if (!periodMatch) return [];
    const period = periodMatch[1];
    const start = period.match(/(?:(20\d{2})\s*[.년]\s*)?(\d{1,2})\s*[.월]\s*(\d{1,2})\s*일?/);
    const rest = start ? period.slice((start.index || 0) + start[0].length) : '';
    const end = rest.match(/(?:~|∼|-)\s*(?:(20\d{2})\s*[.년]\s*)?(?:(\d{1,2})\s*[.월]\s*)?(\d{1,2})\s*일?/);
    if (!start || !end) return [];
    const sy = Number(start[1] || year), sm = Number(start[2]), sd = Number(start[3]);
    const ey = Number(end[1] || sy), em = Number(end[2] || sm), ed = Number(end[3]);
    const dateRange = schoolDates(expandRange(`${sy}-${sm}-${sd} ~ ${ey}-${em}-${ed}`));
    const studentMatch = text.match(/참가\s*학생\s*:\s*([\s\S]*?)(?=\n[가-힣]\.\s|$)/);
    if (!studentMatch) return [];
    const records = [], studentPattern = /([가-힣]{2,4})\s*\((\d{4,6})\)/g;
    let student;
    while ((student = studentPattern.exec(studentMatch[1]))) {
      const code = student[2], classNo = Number(code.slice(1, -2));
      if (targetClass && classNo !== Number(targetClass)) continue;
      const no = String(Number(code.slice(-2)));
      for (const date of dateRange) records.push({ no, name: student[1], date, category: '결석|인정' });
    }
    return records;
  }
  function parseOdtContent(xml, targetClass) {
    const rows = odtRows(xml);
    const absenceHeader = findHeader(rows, ['성명', '결석기간', '결석신고구분']);
    if (absenceHeader >= 0) {
      const head = rows[absenceHeader].map(clean), ix = key => head.findIndex(v => v.includes(key)), records = [];
      for (const r of rows.slice(absenceHeader + 1)) {
        const name = clean(r[ix('성명')]), no = clean(r[ix('번호')]), cat = category(r[ix('결석신고구분')]);
        if (name && cat) for (const d of schoolDates(expandRange(r[ix('결석기간')]))) records.push({ no, name, date: d, category: cat });
      }
      return { type: 'absence', records };
    }
    const movementHeader = findHeader(rows, ['신고종류', '성명', '신고구분']);
    if (movementHeader >= 0) {
      const head = rows[movementHeader].map(clean), ix = key => head.findIndex(v => v.includes(key)), dateCol = ix('접수기간') >= 0 ? ix('접수기간') : ix('신청일자'), records = [];
      for (const r of rows.slice(movementHeader + 1)) {
        const name = clean(r[ix('성명')]), no = clean(r[ix('번호')]), d = date(r[dateCol]), cat = category(`${r[ix('신고구분')] || ''}${r[ix('신고종류')] || ''}`);
        if (name && d && cat) records.push({ no, name, date: d, category: cat });
      }
      return { type: 'movement', records };
    }
    const experienceHeader = findHeader(rows, ['성명', '신청서체험기간']);
    if (experienceHeader >= 0) {
      const head = rows[experienceHeader].map(clean), ix = key => head.findIndex(v => v.includes(key)), records = [];
      for (const r of rows.slice(experienceHeader + 1)) {
        const name = clean(r[ix('성명')]), no = clean(r[ix('번호')]);
        if (name) for (const d of schoolDates(expandRange(r[ix('신청서체험기간')]))) records.push({ no, name, date: d, category: '결석|인정' });
      }
      return { type: 'experience', records };
    }
    const officialRecords = parseOfficialOdt(xml, targetClass);
    if (officialRecords.length) return { type: 'official', records: officialRecords };
    return { type: 'generic', records: [] };
  }

  function audit(inputs, XLSX) {
    const issues = [], parsed = { monthly: [], summary: [], evidence: [] }, detected = [];
    for (const input of inputs) {
      if (input.odtContent) {
        const result = parseOdtContent(input.odtContent, input.classNo);
        detected.push({ name: input.name, slot: input.slot, type: `odt-${result.type}` });
        if (result.records.length) parsed.evidence.push(...result.records.map(r => ({ ...r, file: input.name, slot: input.slot, sourceType: result.type })));
        else issues.push({ severity: 'warning', code: '문서확인', message: `${input.name}에서 자동 대조할 출결 표를 찾지 못했습니다.`, detail: 'ODT의 표에 성명·날짜·출결 구분이 있는지 확인해 주세요.' });
        continue;
      }
      if (input.pdfText) {
        const records = parseSummaryPdfText(input.pdfText);
        detected.push({ name: input.name, slot: input.slot, type: records.length ? 'summary-pdf' : 'pdf-unreadable' });
        if (input.slot !== 'manager' || !records.length) issues.push({ severity: 'error', code: '기준파일형식', message: `${input.name}에서 출결업무 담당자 기준 집계를 읽지 못했습니다.`, detail: '학급별출결현황 표의 열 구조와 총계를 확인해 주세요. 읽지 못한 값을 0으로 간주하거나 학생별 집계 오류로 판단하지 않습니다.' });
        else parsed.summary.push(...records);
        continue;
      }
      if (input.manual) {
        const record = { no: clean(input.no), name: clean(input.name), date: date(input.date), category: clean(input.category), file: clean(input.file) || '수기 기록' };
        detected.push({ name: record.file, slot: input.slot || 'manual', type: 'manual' });
        if (!record.name || !record.date || !LABELS[record.category]) {
          issues.push({ severity: 'error', code: '수기기록형식', message: '수기 기록에 학생 이름·날짜·출결 구분을 모두 입력해 주세요.', detail: record.file });
        } else parsed.evidence.push({ ...record, slot: input.slot || 'manual' });
        continue;
      }
      if (!/\.(xlsx?|csv)$/i.test(input.name)) {
        detected.push({ name: input.name, slot: input.slot, type: 'document' });
        issues.push({ severity: 'warning', code: '문서확인', message: `${input.name}은 업로드되었지만 자동 표 대조 대상은 아닙니다.`, detail: 'PDF/HWP/HWPX/ODT 공문·체험학습 자료는 사람이 내용을 확인해 주세요.' });
        continue;
      }
      let wb;
      try { wb = XLSX.read(input.data, { type: 'array', cellDates: true }); }
      catch (e) { issues.push({ severity: 'error', code: '파일읽기', message: `${input.name} 파일을 열 수 없습니다.`, detail: e.message }); continue; }
      const type = detect(wb, XLSX);
      detected.push({ name: input.name, slot: input.slot, type });
      if (type === 'monthly') {
        const result = parseMonthly(wb, XLSX); parsed.monthly.push(...result.records); issues.push(...result.warnings);
      } else if (type === 'summary') parsed.summary.push(...parseSummary(wb, XLSX));
      else if (type === 'absence') parsed.evidence.push(...parseAbsence(wb, XLSX).map(r => ({ ...r, file: input.name, slot: input.slot, sourceType: type })));
      else if (type === 'movement') parsed.evidence.push(...parseMovement(wb, XLSX).map(r => ({ ...r, file: input.name, slot: input.slot, sourceType: type })));
      else if (type === 'experience') parsed.evidence.push(...parseExperience(wb, XLSX).map(r => ({ ...r, file: input.name, slot: input.slot, sourceType: type })));
      else issues.push({ severity: 'warning', code: '형식미지원', message: `${input.name}에서 비교 가능한 표를 찾지 못했습니다.`, detail: '보관은 가능하지만 자동 대조에서는 제외됩니다.' });
    }
    parsed.monthly = [...new Map(parsed.monthly.map(record => [rowKey(record), record])).values()];
    if (!parsed.summary.length) issues.push({ severity: 'error', code: '기준파일없음', message: '학급별 출결현황 파일이 없습니다.', detail: '번호·성명과 결석·지각·조퇴·결과 집계가 있는 PDF 또는 엑셀 파일을 올려 주세요.' });
    if (!parsed.monthly.length) issues.push({ severity: 'error', code: '반별현황없음', message: '대조할 반별 월결 출결 현황 파일이 없습니다.', detail: '일자·번호·성명·출결구분 열이 있는 반별 파일을 올려 주세요.' });

    const monthlyCounts = new Map();
    for (const r of parsed.monthly) {
      const key = r.no || r.name;
      if (!monthlyCounts.has(key)) monthlyCounts.set(key, { no: r.no, name: r.name, counts: Object.fromEntries(Object.keys(LABELS).map(k => [k, 0])) });
      monthlyCounts.get(key).counts[r.category]++;
    }
    const summaryByStudent = new Map(parsed.summary.map(r => [r.no || r.name, r]));
    if (parsed.summary.length) {
      for (const [key, classReport] of monthlyCounts) {
        const managerBase = summaryByStudent.get(key);
        if (!managerBase) { issues.push({ severity: 'error', code: '담당자명단누락', message: `${classReport.no}번 ${classReport.name}이 출결업무 담당자 기준 파일에 없습니다.`, detail: '' }); continue; }
        for (const cat of managerBase.comparedCategories || Object.keys(LABELS)) if (classReport.counts[cat] !== managerBase.counts[cat]) {
          issues.push({ severity: 'error', code: '집계불일치', message: `${classReport.no}번 ${classReport.name}의 ${LABELS[cat]} 횟수가 다릅니다.`, detail: `담당자 기준 ${managerBase.counts[cat]}회 · 반별 월결 현황 ${classReport.counts[cat]}회` });
        }
      }
      for (const [key, managerBase] of summaryByStudent) if (!monthlyCounts.has(key) && Object.values(managerBase.counts).some(Boolean)) issues.push({ severity: 'error', code: '기준명단누락', message: `${managerBase.no}번 ${managerBase.name}의 출결이 담당자 기준 파일에만 있습니다.`, detail: '' });
      if (parsed.summary.some(r => r.comparedCategories && !r.comparedCategories.includes('결석|인정')) && parsed.monthly.some(r => r.category.endsWith('|인정'))) issues.push({ severity: 'warning', code: '집계대조범위', message: '기준 PDF에 인정 출결 집계 열이 없습니다.', detail: '질병·미인정·기타 집계를 대조했습니다. 인정 출결은 0회로 간주하지 않으며, 신고서·증빙과의 날짜별 대조는 계속합니다.' });
    }

    const monthlyMap = new Map(parsed.monthly.map(r => [rowKey(r), r]));
    const evidenceMap = new Map(parsed.evidence.map(r => [rowKey(r), r]));
    const baselineMonths = new Set(parsed.monthly.map(r => r.date.slice(0, 7)));
    if (parsed.evidence.length) {
      for (const r of monthlyMap.values()) {
        const needed = requiredEvidence(r);
        if (!needed) continue;
        const matched = parsed.evidence.some(e => rowKey(e) === rowKey(r) && acceptsEvidence(needed, e));
        if (!matched) {
          const comparable = parsed.evidence.some(e => e.sourceType && acceptsEvidence(needed, e));
          issues.push(comparable
            ? { severity: 'error', code: needed.code, message: `${r.no}번 ${r.name} ${r.date} ${needed.label}의 일치 기록을 찾지 못했습니다.`, detail: `읽은 대조 자료와 날짜·출결 구분을 확인해 주세요. 사유: ${r.evidenceReason || r.reason || LABELS[r.category]}` }
            : { severity: 'warning', code: needed.code, message: `${r.no}번 ${r.name} ${r.date} ${needed.label} 대조를 완료하지 못했습니다.`, detail: '해당 종류의 자료에서 읽어 낸 대조 기록이 없습니다. 자료의 업로드·읽기 여부를 확인해 주세요. 실제 서류 누락으로 확정한 결과가 아닙니다.' });
        }
      }
      for (const [key, r] of evidenceMap) if (requiresParentNice(r) && !monthlyMap.has(key) && baselineMonths.has(r.date.slice(0, 7))) {
        const same = parsed.monthly.find(m => (m.no === r.no || m.name === r.name) && m.date === r.date);
        issues.push({ severity: 'error', code: same ? '구분불일치' : '기준기록누락', message: `${r.no}번 ${r.name} ${r.date} ${LABELS[r.category]} 기록이 기준과 맞지 않습니다.`, detail: same ? `월별 현황: ${LABELS[same.category]} · 신고서: ${LABELS[r.category]}` : `${r.file}에는 있으나 월별 현황에는 없습니다.` });
      }
    } else if (parsed.monthly.length) issues.push({ severity: 'warning', code: '신고서없음', message: '상세 신고서가 없어 날짜별 대조를 건너뛰었습니다.', detail: '' });

    const menstrual = new Map();
    for (const r of parsed.monthly.filter(r => /생리|생리통/.test(r.reason))) {
      const key = r.no || r.name;
      if (!menstrual.has(key)) menstrual.set(key, { no: r.no, name: r.name, dates: [] });
      menstrual.get(key).dates.push(r.date);
    }
    for (const m of menstrual.values()) if (m.dates.length >= 2) issues.push({ severity: 'error', code: '생리중복', message: `${m.no}번 ${m.name}의 생리/생리통 사유가 ${m.dates.length}회입니다.`, detail: `2회 이상 오류 · ${m.dates.join(', ')}` });

    const errors = issues.filter(i => i.severity === 'error').length, warnings = issues.filter(i => i.severity === 'warning').length;
    return { issues, detected, stats: { monthly: parsed.monthly.length, summaryStudents: parsed.summary.length, evidence: parsed.evidence.length, menstrualStudents: menstrual.size, errors, warnings } };
  }

  return { audit, detect, parseMonthly, parseSummary, parseSummaryPdfText, parseAbsence, parseMovement, parseExperience, parseOfficialOdt, parseOdtContent, requiresParentNice, LABELS };
});
