(function (root, factory) {
  const api = factory();
  if (typeof module === 'object' && module.exports) module.exports = api;
  root.AttendanceAudit = api;
})(typeof globalThis !== 'undefined' ? globalThis : this, function () {
  const EVENT_TYPES = ['결석', '지각', '조퇴', '결과'];
  const REASONS = ['질병', '미인정', '기타', '인정'];
  const LABELS = Object.fromEntries(EVENT_TYPES.flatMap(e => REASONS.map(r => [`${e}|${r}`, `${r}${e}`])));

  const clean = value => value == null ? '' : String(value).normalize('NFKC').replace(/\s+/g, '').trim();
  const studentNo = value => clean(value).replace(/^(\d+)[번반]$/, '$1').replace(/^0+(?=\d+$)/, '');
  const number = value => Number(clean(value).replace(/[^0-9.-]/g, '')) || 0;
  const FULL_DATE = /(20\d{2})[.\-/년\s]+(\d{1,2})[.\-/월\s]+(\d{1,2})(?!\d)/;
  const date = value => {
    if (value instanceof Date) return Number.isNaN(+value) ? '' : value.toISOString().slice(0, 10);
    const m = String(value ?? '').normalize('NFKC').match(FULL_DATE);
    if (!m) return '';
    const iso = `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
    const parsed = new Date(`${iso}T00:00:00Z`);
    return !Number.isNaN(+parsed) && parsed.toISOString().slice(0, 10) === iso ? iso : '';
  };
  const category = value => {
    const v = clean(value).replace('출석인정', '인정').replace('인정결석', '인정결석');
    const event = EVENT_TYPES.find(x => v.includes(x));
    let reason = REASONS.find(x => v.includes(x));
    if (!reason && v.includes('인정')) reason = '인정';
    return event && reason ? `${event}|${reason}` : '';
  };
  const studentKey = row => `${row.no}|${row.name}`;
  const rowKey = row => `${studentKey(row)}|${row.date}|${row.category}`;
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
  const EVIDENCE_TYPES = { parent: ['absence'], recognized: ['movement'], experience: ['experience'], official: ['official'] };
  const acceptsEvidence = (needed, evidence) => evidence.slot === 'manual' || needed.slots.some(slot => (EVIDENCE_TYPES[slot] || []).includes(evidence.sourceType));
  const subjectParticle = value => {
    const code = String(value || '').trim().charCodeAt(String(value || '').trim().length - 1) - 0xAC00;
    return code >= 0 && code < 11172 && code % 28 ? '이' : '가';
  };

  function workbookRows(workbook, XLSX) {
    return workbook.SheetNames.map(name => {
      const sheet = workbook.Sheets[name];
      const start = sheet['!ref'] ? XLSX.utils.decode_range(sheet['!ref']).s : { r: 0, c: 0 };
      const rows = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: null, raw: false });
      rows.forEach((row, r) => row.forEach((_, c) => {
        const value = sheet[XLSX.utils.encode_cell({ r: r + start.r, c: c + start.c })]?.v;
        if (value instanceof Date) row[c] = value.toISOString().slice(0, 10);
      }));
      return { name, rows, merges: sheet['!merges'] || [], rowOffset: start.r, colOffset: start.c };
    });
  }

  function detect(workbook, XLSX) {
    const sheets = workbookRows(workbook, XLSX);
    const hasHeader = words => sheets.some(({ rows }) => findHeader(rows, words) >= 0);
    if (hasHeader(['일자', '성명', '출결구분'])) return 'monthly';
    if (hasHeader(['번호', '성명', ...EVENT_TYPES])) return 'summary';
    if (hasHeader(['성명', '결석기간', '결석신고구분'])) return 'absence';
    if (hasHeader(['성명', '신고종류', '신고구분'])) return 'movement';
    if (hasHeader(['성명', '신청서체험기간'])) return 'experience';
    return 'generic';
  }

  function findHeader(rows, required) {
    return rows.findIndex(row => required.every(word => row.some(cell => clean(cell).includes(word))));
  }

  function parseMonthly(workbook, XLSX) {
    const records = [], warnings = [];
    for (const { name: sheet, rows, merges, rowOffset, colOffset } of workbookRows(workbook, XLSX)) {
      const h = findHeader(rows, ['일자', '성명', '출결구분']);
      if (h < 0) continue;
      const head = rows[h].map(clean);
      const idx = key => head.findIndex(v => v.includes(key));
      const cols = { date: idx('일자'), no: idx('번호'), name: idx('성명'), type: idx('출결구분'), period: idx('결시교시'), reason: idx('사유') };
      // Only a real merged cell inherits its top-left value. An ordinary
      // empty category is not another occurrence of the preceding category.
      const cell = (row, col) => {
        if (col < 0) return undefined;
        const merged = merges.find(m => m.s.r <= row + rowOffset && m.e.r >= row + rowOffset && m.s.c <= col + colOffset && m.e.c >= col + colOffset);
        return merged ? rows[merged.s.r - rowOffset]?.[merged.s.c - colOffset] : rows[row]?.[col];
      };
      let currentNo = '', currentName = '';
      for (let i = h + 1; i < rows.length; i++) {
        const r = rows[i];
        const d = date(r[cols.date]);
        if (!d) continue;
        const nextNo = studentNo(cell(i, cols.no)), nextName = clean(cell(i, cols.name)), currentType = clean(cell(i, cols.type));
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
      const noCol = top.indexOf('번호'), nameCol = top.indexOf('성명');
      const comparedCategories = [...new Set(Object.values(mapping))];
      if (noCol < 0 || nameCol < 0 || !comparedCategories.length) continue;
      for (let i = h + 2; i < rows.length; i++) {
        const r = rows[i], no = studentNo(r[noCol]), name = clean(r[nameCol]);
        if (!/^\d+$/.test(no) || !name) continue;
        const counts = Object.fromEntries(Object.keys(LABELS).map(k => [k, 0]));
        for (const [c, cat] of Object.entries(mapping)) counts[cat] = number(r[Number(c)]);
        records.push({ no, name, counts, comparedCategories });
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
      records.push({ no: studentNo(tokens[0]), name: clean(tokens[1]), counts, comparedCategories: EVENT_TYPES.flatMap(event => reasons.map(reason => `${event}|${reason}`)) });
    }
    return records;
  }

  function expandRange(text) {
    const matches = String(text ?? '').normalize('NFKC').match(new RegExp(FULL_DATE.source, 'g')) || [];
    const start = date(matches[0]), end = date(matches[1] || matches[0]);
    if (!start || !end) return [];
    const [sy, sm, sd] = start.split('-').map(Number), [ey, em, ed] = end.split('-').map(Number);
    const out = [], d = new Date(Date.UTC(sy, sm - 1, sd)), limit = new Date(Date.UTC(ey, em - 1, ed));
    while (d <= limit && out.length < 370) { out.push(d.toISOString().slice(0, 10)); d.setUTCDate(d.getUTCDate() + 1); }
    return out;
  }
  // School closure confirmed by the school; keep dates specific to their year.
  const SCHOOL_CLOSURES = new Set(['2026-11-19']);
  const schoolDates = dates => dates.filter(value => { const day = new Date(`${value}T00:00:00Z`).getUTCDay(); return day !== 0 && day !== 6 && !SCHOOL_CLOSURES.has(value); });

  function evidenceStudent(row, ix, targetClass) {
    const name = clean(row[ix('성명')]), no = studentNo(row[ix('번호')]);
    const classNo = studentNo(row[ix('반')]), grade = clean(row[ix('학년')]).replace(/학년$/, '');
    if (!name || (targetClass && classNo && Number(classNo) !== Number(targetClass)) || (targetClass && grade && Number(grade) !== 2)) return null;
    return { name, no };
  }

  function parseAbsence(workbook, XLSX, targetClass) {
    return parseAbsenceRows(workbookRows(workbook, XLSX), targetClass);
  }
  function parseAbsenceRows(sheets, targetClass) {
    const records = [];
    for (const { rows } of sheets) {
      const h = findHeader(rows, ['성명', '결석기간', '결석신고구분']);
      if (h < 0) continue;
      const head = rows[h].map(clean), ix = key => head.findIndex(v => v.includes(key));
      for (let i = h + 1; i < rows.length; i++) {
        const r = rows[i], student = evidenceStudent(r, ix, targetClass), cat = category(r[ix('결석신고구분')]);
        if (!student || !cat) continue;
        for (const d of schoolDates(expandRange(r[ix('결석기간')]))) records.push({ ...student, date: d, category: cat, sourceRow: i + 1 });
      }
    }
    return records;
  }

  function parseMovement(workbook, XLSX, targetClass) {
    return parseMovementRows(workbookRows(workbook, XLSX), targetClass);
  }
  function parseMovementRows(sheets, targetClass) {
    const records = [];
    for (const { rows } of sheets) {
      const h = findHeader(rows, ['신고종류', '성명', '신고구분']);
      if (h < 0) continue;
      const head = rows[h].map(clean), ix = key => head.findIndex(v => v.includes(key));
      const acceptedCol = ix('접수기간'), reportedCol = ix('신고기간');
      for (let i = h + 1; i < rows.length; i++) {
        const r = rows[i], student = evidenceStudent(r, ix, targetClass);
        const period = clean(r[acceptedCol]) ? r[acceptedCol] : r[reportedCol];
        const cat = category(`${r[ix('신고구분')] || ''}${r[ix('신고종류')] || ''}`);
        if (!student || !cat) continue;
        for (const d of schoolDates(expandRange(period))) records.push({ ...student, date: d, category: cat, sourceRow: i + 1 });
      }
    }
    return records;
  }

  function parseExperience(workbook, XLSX, targetClass) {
    return parseExperienceRows(workbookRows(workbook, XLSX), targetClass);
  }
  function parseExperienceRows(sheets, targetClass) {
    const records = [];
    for (const { rows } of sheets) {
      const h = findHeader(rows, ['성명', '신청서체험기간']);
      if (h < 0) continue;
      const head = rows[h].map(clean), ix = key => head.findIndex(v => v.includes(key));
      for (let i = h + 1; i < rows.length; i++) {
        const r = rows[i], student = evidenceStudent(r, ix, targetClass);
        if (!student) continue;
        const report = r[ix('보고서체험기간')], application = r[ix('신청서체험기간')];
        for (const d of schoolDates(expandRange(clean(report) ? report : application))) records.push({ ...student, date: d, category: '결석|인정', sourceRow: i + 1 });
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
    return parseOfficialText(odtPlainText(xml), targetClass);
  }
  function parseOfficialText(text, targetClass) {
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
    for (const [type, header, parse] of [
      ['absence', ['성명', '결석기간', '결석신고구분'], parseAbsenceRows],
      ['movement', ['신고종류', '성명', '신고구분'], parseMovementRows],
      ['experience', ['성명', '신청서체험기간'], parseExperienceRows]
    ]) {
      if (findHeader(rows, header) >= 0) return { type, records: parse([{ rows }], targetClass) };
    }
    const officialRecords = parseOfficialOdt(xml, targetClass);
    if (officialRecords.length) return { type: 'official', records: officialRecords };
    return { type: 'generic', records: [] };
  }

  function audit(inputs, XLSX) {
    const issues = [], parsed = { monthly: [], summary: [], evidence: [] }, detected = [];
    const evidenceChecks = { absence: parseAbsence, movement: parseMovement, experience: parseExperience };
    const unreadableSlots = new Set();
    for (const input of inputs) {
      const note = (type, records, status = records.length ? 'read' : 'empty', detail = '') => {
        const months = [...new Set(records.filter(r => r.date).map(r => r.date.slice(0, 7)))].sort();
        detected.push({ name: input.manual ? input.file || '수기 기록' : input.name, slot: input.slot, type, status, detail, count: records.length, months });
      };
      if (input.readError) {
        unreadableSlots.add(input.slot);
        note('unreadable', [], 'failed', input.readError);
        issues.push({ severity: input.slot === 'manager' || input.slot === 'monthly' ? 'error' : 'warning', code: '파일읽기', message: `${input.name} 파일을 읽지 못했습니다.`, detail: input.readError });
        continue;
      }
      if ('odtContent' in input) {
        const result = parseOdtContent(input.odtContent, input.classNo);
        const otherClass = !result.records.length && input.classNo && parseOdtContent(input.odtContent).records.length;
        note(result.type, result.records, otherClass ? 'otherClass' : result.type === 'generic' ? 'unsupported' : undefined);
        if (result.records.length) parsed.evidence.push(...result.records.map(r => ({ ...r, file: input.name, slot: input.slot, sourceType: result.type })));
        else {
          unreadableSlots.add(input.slot);
          issues.push({ severity: 'warning', code: '문서확인', message: `${input.name}에서 자동 대조할 출결 기록을 찾지 못했습니다.`, detail: 'ODT에 학생 정보, 출결일과 출결 구분이 있는지 확인해 주세요.' });
        }
        continue;
      }
      if ('pdfText' in input) {
        if (input.slot === 'official') {
          const records = parseOfficialText(input.pdfText, input.classNo);
          note('official', records);
          if (records.length) parsed.evidence.push(...records.map(r => ({ ...r, file: input.name, slot: input.slot, sourceType: 'official' })));
          else {
            unreadableSlots.add(input.slot);
            issues.push({ severity: 'warning', code: '문서확인', message: `${input.name}에서 공문 출결 기록을 읽지 못했습니다.`, detail: '텍스트로 된 출석인정결석 기간과 참가 학생 명단을 확인해 주세요.' });
          }
          continue;
        }
        const records = parseSummaryPdfText(input.pdfText);
        note('summary', records);
        if (input.slot !== 'manager' || !records.length) issues.push({ severity: 'error', code: '기준파일형식', message: `${input.name}에서 출결업무 담당자 기준 집계를 읽지 못했습니다.`, detail: '학급별출결현황 표의 열 구조와 총계를 확인해 주세요. 읽지 못한 값을 0으로 간주하거나 학생별 집계 오류로 판단하지 않습니다.' });
        else parsed.summary.push(...records);
        continue;
      }
      if (input.manual) {
        const record = { no: studentNo(input.no), name: clean(input.name), date: date(input.date), category: clean(input.category), file: String(input.file || '').trim() || '수기 기록' };
        if (!record.name || !record.date || !LABELS[record.category]) {
          note('manual', [], 'empty');
          issues.push({ severity: 'error', code: '수기기록형식', message: '수기 기록에 학생 이름·날짜·출결 구분을 모두 입력해 주세요.', detail: record.file });
        } else {
          note('manual', [record]);
          parsed.evidence.push({ ...record, slot: input.slot || 'manual' });
        }
        continue;
      }
      if (!/\.(xlsx?|csv)$/i.test(input.name)) {
        unreadableSlots.add(input.slot);
        note('document', [], 'unsupported');
        issues.push({ severity: 'warning', code: '문서확인', message: `${input.name}은 업로드되었지만 자동 표 대조 대상은 아닙니다.`, detail: 'PDF/HWP/HWPX/ODT 공문·체험학습 자료는 사람이 내용을 확인해 주세요.' });
        continue;
      }
      let wb;
      try { wb = XLSX.read(input.data, { type: 'array', cellDates: true }); }
      catch (e) {
        unreadableSlots.add(input.slot);
        note('unreadable', [], 'failed', e.message);
        issues.push({ severity: input.slot === 'manager' || input.slot === 'monthly' ? 'error' : 'warning', code: '파일읽기', message: `${input.name} 파일을 열 수 없습니다.`, detail: e.message });
        continue;
      }
      const type = detect(wb, XLSX);
      if (type === 'monthly') {
        const result = parseMonthly(wb, XLSX);
        note(type, result.records);
        parsed.monthly.push(...result.records);
        issues.push(...result.warnings);
      } else if (type === 'summary') {
        const records = parseSummary(wb, XLSX);
        note(type, records);
        parsed.summary.push(...records);
      } else if (evidenceChecks[type]) {
        const records = evidenceChecks[type](wb, XLSX, input.classNo);
        const otherClass = !records.length && input.classNo && evidenceChecks[type](wb, XLSX).length;
        note(type, records, otherClass ? 'otherClass' : undefined);
        parsed.evidence.push(...records.map(r => ({ ...r, file: input.name, slot: input.slot, sourceType: type })));
      } else {
        unreadableSlots.add(input.slot);
        note(type, [], 'unsupported');
        issues.push({ severity: 'warning', code: '형식미지원', message: `${input.name}에서 비교 가능한 표를 찾지 못했습니다.`, detail: '올바른 출결 자료인지 확인해 주세요.' });
      }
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
    if (parsed.summary.length && parsed.monthly.length && !unreadableSlots.has('monthly')) {
      for (const [key, classReport] of monthlyCounts) {
        const managerBase = summaryByStudent.get(key);
        if (!managerBase) { issues.push({ severity: 'error', code: '담당자명단누락', message: `${classReport.no}번 ${classReport.name}이 출결업무 담당자 기준 파일에 없습니다.`, detail: '' }); continue; }
        if (managerBase.name !== classReport.name) {
          issues.push({ severity: 'error', code: '학생정보불일치', message: `${classReport.no}번의 성명이 기준 자료와 다릅니다.`, detail: `기준: ${managerBase.name} · 상세: ${classReport.name}` });
          continue;
        }
        for (const cat of managerBase.comparedCategories || Object.keys(LABELS)) if (classReport.counts[cat] !== managerBase.counts[cat]) {
          issues.push({ severity: 'error', code: '집계불일치', message: `${classReport.no}번 ${classReport.name}의 ${LABELS[cat]} 횟수가 다릅니다.`, detail: `담당자 기준 ${managerBase.counts[cat]}회 · 반별 월결 현황 ${classReport.counts[cat]}회` });
        }
      }
      for (const [key, managerBase] of summaryByStudent) if (!monthlyCounts.has(key) && Object.values(managerBase.counts).some(Boolean)) issues.push({ severity: 'error', code: '기준명단누락', message: `${managerBase.no}번 ${managerBase.name}의 출결이 담당자 기준 파일에만 있습니다.`, detail: '' });
      if (parsed.summary.some(r => r.comparedCategories && !r.comparedCategories.includes('결석|인정')) && parsed.monthly.some(r => r.category.endsWith('|인정'))) issues.push({ severity: 'warning', code: '집계대조범위', message: '기준 파일에 인정 출결 집계 열이 없습니다.', detail: '기준 파일에 있는 항목은 집계를 대조했고, 인정 출결은 신고서·증빙과 날짜별로 대조합니다.' });
    }

    const evidenceMap = new Map(parsed.evidence.map(r => [rowKey(r), r]));
    const baselineMonths = new Set(parsed.monthly.map(r => r.date.slice(0, 7)));
    const numbersByName = new Map();
    for (const { no, name } of [...parsed.summary, ...parsed.monthly, ...parsed.evidence]) {
      if (!no) continue;
      if (!numbersByName.has(name)) numbersByName.set(name, new Set());
      numbersByName.get(name).add(no);
    }
    const sameStudent = (a, b) => a.name === b.name && (a.no && b.no ? a.no === b.no : numbersByName.get(a.name)?.size === 1);
    const sameDay = (a, b) => a.date === b.date && sameStudent(a, b);
    const isMatch = (a, b) => a.category === b.category && sameDay(a, b);
    const unverified = new Map();
    for (const r of parsed.monthly) {
      const needed = requiredEvidence(r);
      if (!needed || parsed.evidence.some(e => acceptsEvidence(needed, e) && isMatch(e, r))) continue;
      const month = r.date.slice(0, 7);
      const comparable = !needed.slots.some(slot => unreadableSlots.has(slot)) &&
        parsed.evidence.some(e => e.sourceType && acceptsEvidence(needed, e) && e.date.startsWith(month));
      if (comparable) {
        issues.push({ severity: 'error', code: needed.code, message: `${r.no}번 ${r.name} ${r.date} ${needed.label}의 일치 기록을 찾지 못했습니다.`, detail: `읽은 대조 자료와 날짜·출결 구분을 확인해 주세요. 사유: ${r.evidenceReason || r.reason || LABELS[r.category]}` });
      } else {
        const key = `${needed.label}|${month}`;
        if (!unverified.has(key)) unverified.set(key, { ...needed, month, count: 0 });
        unverified.get(key).count++;
      }
    }
    for (const { code, label, month, count, slots } of unverified.values()) {
      const related = detected.filter(file => slots.some(slot => EVIDENCE_TYPES[slot].includes(file.type)) ||
        (file.status !== 'read' && slots.includes(file.slot)));
      const descriptions = [];
      const readableMonths = [...new Set(related.flatMap(file => file.months))].sort();
      if (!related.length) descriptions.push('이 항목에 해당하는 증빙 파일이 올라와 있지 않습니다.');
      if (readableMonths.length && !readableMonths.includes(month)) descriptions.push(`읽힌 증빙의 출결 월은 ${readableMonths.join(', ')}입니다.`);
      for (const [status, message] of [
        ['failed', '열 수 없는 파일'],
        ['unsupported', '자동 대조 형식을 찾지 못한 파일'],
        ['otherClass', '다른 학급 기록만 있는 파일'],
        ['empty', '선택한 반에서 대조할 출결 기록을 찾지 못한 파일']
      ]) {
        const names = related.filter(file => file.status === status).map(file => file.name);
        if (names.length) descriptions.push(`${message} — ${names.join(', ')}.`);
      }
      issues.push({ severity: 'warning', code, displayCode: '증빙대조보류', message: `${month} ${label} ${count}건 대조 보류`, detail: descriptions.join(' ') });
    }
    if (!unreadableSlots.has('monthly')) for (const r of evidenceMap.values()) {
      if (!requiresParentNice(r) || !baselineMonths.has(r.date.slice(0, 7)) || parsed.monthly.some(m => isMatch(m, r))) continue;
      const same = parsed.monthly.find(m => sameDay(m, r));
      const student = r.no ? `${r.no}번 ${r.name}` : r.name;
      issues.push({ severity: 'error', code: same ? '구분불일치' : '기준기록누락', message: `${student} ${r.date} ${LABELS[r.category]} 기록이 기준과 맞지 않습니다.`, detail: same ? `월별 현황: ${LABELS[same.category]} · 신고서: ${LABELS[r.category]}` : `${r.file}에는 있으나 월별 현황에는 없습니다.` });
    }

    const menstrual = new Map(), menstrualStudents = new Set();
    for (const r of parsed.monthly.filter(r => /생리|생리통/.test(r.reason))) {
      const student = studentKey(r), month = r.date.slice(0, 7), key = `${student}|${month}`;
      menstrualStudents.add(student);
      if (!menstrual.has(key)) menstrual.set(key, { no: r.no, name: r.name, month, dates: new Set() });
      menstrual.get(key).dates.add(r.date);
    }
    for (const m of menstrual.values()) if (m.dates.size >= 2) issues.push({ severity: 'error', code: '생리중복', message: `${m.no}번 ${m.name}의 ${m.month} 생리/생리통 사유가 ${m.dates.size}회입니다.`, detail: `2회 이상 오류 · ${[...m.dates].sort().join(', ')}` });

    const errors = issues.filter(i => i.severity === 'error').length, warnings = issues.filter(i => i.severity === 'warning').length;
    return { issues, detected, stats: { monthly: parsed.monthly.length, summaryStudents: parsed.summary.length, evidence: parsed.evidence.length, menstrualStudents: menstrualStudents.size, errors, warnings } };
  }

  return { audit, detect, parseMonthly, parseSummary, parseSummaryPdfText, parseAbsence, parseMovement, parseExperience, parseOfficialOdt, parseOdtContent, requiresParentNice, LABELS };
});
