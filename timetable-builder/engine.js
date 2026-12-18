/* 시수배정(HWPX) ↔ 시간표(XLSX) 연동 엔진
 * 브라우저와 Node 양쪽에서 동작. 외부 의존: JSZip, SheetJS(XLSX), DOMParser
 */
(function (root, factory) {
  if (typeof module === 'object' && module.exports) module.exports = factory();
  else root.TTEngine = factory();
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';

  const DAYS = ['월', '화', '수', '목', '금'];
  const PERIODS = 6;
  const HP = 'http://www.hancom.co.kr/hwpml/2011/paragraph';

  /* ---------------- 과목 표준화 (편집 가능한 기본값) ---------------- */
  const DEFAULT_SUBJECT_ALIASES = {
    '의사': '의사소통', '의사소통': '의사소통',
    '신체': '일상(신체)', '일상(신체)': '일상(신체)',
    '자립': '일상(자립)', '일상(자립)': '일상(자립)', '자립생활': '일상(자립)', '일상생활': '일상(자립)',
    '일상자립': '일상(자립)', '일상': '일상(자립)',
    '여가': '일상(여가)', '일상(여가)': '일상(여가)',
    '창체': '체험', '체험': '체험', '월1창체': '월1창체', '동아리': '동아리',
    '체육': '체육', '체욱': '체육', '체육(영양)': '체육', '체육(보건)': '보건',
    '공체': '공동체육', '공동체육': '공동체육', '스포츠': '스포츠클럽',
    '직준': '직업준비', '직업준비': '직업준비',
    '직탐': '직업탐색', '직업탐색': '직업탐색',
    '직생': '직업생활', '직업생활': '직업생활', '직업과생활': '직업생활',
    '정보': '정보통신', '정보통신': '정보통신', '정보통신활용': '정보통신',
    '기초작업': '기초작업기술', '기초작업기술': '기초작업기술',
    '외식': '외식서비스', '외식서비스': '외식서비스',
    '생산': '생산운반', '생산운반': '생산운반',
    '직업자립': '직업과자립', '직업과자립': '직업과자립',
    '진로준비': '진로준비', '전문교과(진로준비)': '진로준비',
    '체헌': '체험', '일상여가': '일상(여가)', '일상신체': '일상(신체)', '건강': '건강과여가',
    '과': '과학', '바생': '바른생활', '슬생': '슬기로운생활', '즐생': '즐거운생활',
  };
  function normSubject(s, aliases) {
    if (!s) return '';
    let t = String(s).replace(/\s+/g, '').replace(/[◆‣•]/g, '');
    const a = aliases || DEFAULT_SUBJECT_ALIASES;
    return a[t] || t;
  }
  function normTeacher(s) {
    if (!s) return '';
    return String(s).split(/\n|\//)[0].replace(/^\(순\)/, '').replace(/[*#@\s]/g, '').replace(/\(.*?\)/g, '');
  }

  /* ---------------- HWPX 표 읽기 ---------------- */
  async function readHwpxTables(zip, DOMParserImpl) {
    const DP = DOMParserImpl || DOMParser;
    const names = Object.keys(zip.files).filter(n => /^Contents\/section\d+\.xml$/.test(n)).sort();
    const tables = [];
    for (const n of names) {
      const xml = await zip.file(n).async('string');
      const doc = new DP().parseFromString(xml, 'text/xml');
      const tbls = doc.getElementsByTagNameNS(HP, 'tbl');
      for (let i = 0; i < tbls.length; i++) {
        const tbl = tbls[i];
        const cells = [];
        const tcs = tbl.getElementsByTagNameNS(HP, 'tc');
        for (let j = 0; j < tcs.length; j++) {
          const tc = tcs[j];
          // 직계 셀만 (tc → tr → tbl)
          if (!tc.parentNode || tc.parentNode.parentNode !== tbl) continue;
          const addr = tc.getElementsByTagNameNS(HP, 'cellAddr')[0];
          const span = tc.getElementsByTagNameNS(HP, 'cellSpan')[0];
          const ps = tc.getElementsByTagNameNS(HP, 'p');
          const lines = [];
          for (let k = 0; k < ps.length; k++) {
            const ts = ps[k].getElementsByTagNameNS(HP, 't');
            let s = '';
            for (let m = 0; m < ts.length; m++) s += ts[m].textContent || '';
            lines.push(s);
          }
          cells.push({
            r: +addr.getAttribute('rowAddr'), c: +addr.getAttribute('colAddr'),
            rs: +span.getAttribute('rowSpan'), cs: +span.getAttribute('colSpan'),
            text: lines.join('\n').trim(),
          });
        }
        tables.push({ section: n, rows: +tbl.getAttribute('rowCnt'), cols: +tbl.getAttribute('colCnt'), cells });
      }
    }
    return tables;
  }

  // 병합셀을 펼친 격자 (각 칸에 원래 셀 참조)
  function gridOf(t) {
    const g = Array.from({ length: t.rows }, () => Array(t.cols).fill(null));
    for (const c of t.cells)
      for (let r = c.r; r < c.r + c.rs && r < t.rows; r++)
        for (let k = c.c; k < c.c + c.cs && k < t.cols; k++)
          g[r][k] = { cell: c, origin: r === c.r && k === c.c };
    return g;
  }

  /* ---------------- 내역 문자열 → 배정 항목 ---------------- */
  const LEVEL_RE = /^(초|중|고|전공)/;
  function parseTarget(raw, ctx) {
    // "[중1-2,1-3]" "[중3-1.3-2]" "[고3-2, 3-3]" "[5-1]" "[초6]" → [{level, grade, cls|null}]
    const parts = raw.replace(/\s/g, '').split(/[,.·]/).filter(Boolean);
    const out = [];
    let level = ctx.level;
    for (let p of parts) {
      const m = p.match(LEVEL_RE);
      if (m) { level = m[1]; p = p.slice(m[1].length); }
      const g = p.match(/^(\d)(?:-(\d))?$/);
      if (!g) { ctx.warn(`대상 표기 해석 불가: [${raw}]`); continue; }
      out.push({ level, grade: +g[1], cls: g[2] ? +g[2] : null });
    }
    return out;
  }

  function expandTargets(targets, classList) {
    const res = [];
    for (const t of targets) {
      if (t.cls) res.push(`${t.level}${t.grade}-${t.cls}`);
      else {
        const pre = `${t.level}${t.grade}-`;
        const found = classList.filter(c => c.startsWith(pre));
        if (found.length) res.push(...found);
        else res.push(`${t.level}${t.grade}`);
      }
    }
    return [...new Set(res)];
  }

  // 한 줄(또는 셀 전체)의 내역 파싱
  function parseDetail(text, ctx) {
    // 반환: [{classes:[..], subject, hours, raw, mirror}]
    const items = [];
    let s = String(text || '').replace(/\r/g, '');
    // 설명성 문구 제거
    s = s.replace(/※[^\n,]*/g, ' ');
    let targets = ctx.defaultTargets; // 담임행이면 자기 학급
    let mirror = false, group = false;
    // 토큰: 지원마커 | 이동수업마커 | 대상 [..] | 과목(시수)
    const re = /(♥|♣|★)|([◆‣])|\[([^\]]+)\]|(월1창체|[가-힣]+(?:\([가-힣]+\))?)\s*(?:\(\s*(\d+)(?:\s*-\s*(\d+))?\s*\)|(\d+))?/g;
    let m;
    while ((m = re.exec(s))) {
      if (m[1]) { mirror = true; continue; }
      if (m[2]) { group = true; continue; }
      if (m[3] != null) {
        targets = parseTarget(m[3], ctx);
        // 담임행에서 같은 학년 '다른 한 학급'만 지정 → 복사·붙여넣기 오타로 보고 자기 학급으로 보정
        const own = ctx.defaultTargets && ctx.defaultTargets[0];
        if (own && ctx.fixHomeroomTypos && targets.length === 1 && targets[0].cls && targets[0].level === own.level &&
            targets[0].grade === own.grade && targets[0].cls !== own.cls) {
          ctx.warn(`담임 학급은 ${own.level}${own.grade}-${own.cls}인데 [${m[3]}]로 적혀 있음 → 오타로 보고 ${own.level}${own.grade}-${own.cls}로 보정`, 'fix');
          targets = [own];
        }
        continue;
      }
      let subj = m[4];
      if (!subj || subj === '초' && !m[5] && !m[7]) continue; // "♥초[초2-1]" 의 잡음
      const isGroup = group; group = false;
      let hours = null, clsOverride = null;
      if (m[5] && m[6]) { // 미술(2-2) → 학급 지정, 시수 불명
        clsOverride = { level: ctx.level, grade: +m[5], cls: +m[6] };
        ctx.warn(`'${m[0].trim()}' → ${ctx.level}${m[5]}-${m[6]} 학급 지정으로 해석, 시수 미기재(2로 가정)`);
        hours = 2;
      } else if (m[5]) hours = +m[5];
      else if (m[7]) hours = +m[7];
      if (hours == null) {
        ctx.warn(`'${subj}' 시수 미기재 (${ctx.teacher}) → 같은 줄 앞 항목과 같은 시수로 가정`);
        const prev = items[items.length - 1];
        hours = prev ? prev.hoursPerClass : 0; // 학급당 시수로 바로 지정
        const cls = expandTargets(targets || [], ctx.classList);
        items.push({ classes: cls, subject: subj, hoursPerClass: hours, total: hours * cls.length, raw: m[0].trim(), mirror, assumed: true });
        continue;
      }
      const tg = clsOverride ? [clsOverride] : targets;
      if (!tg || !tg.length) { ctx.warn(`대상 학급 없음: '${m[0].trim()}' (${ctx.teacher})`); continue; }
      let cls = expandTargets(tg, ctx.classList);
      // ◆전문교과·‣선택교과 = 학년 전체 이동수업 → 학급으로 나누지 않고 학년 묶음으로 기록
      if (isGroup && tg.every(t => !t.cls)) {
        const grades = [...new Set(tg.map(t => `${t.level}${t.grade}`))];
        items.push({ classes: grades.map(g => g + '(이동)'), subject: subj, hoursPerClass: hours, total: hours, raw: m[0].trim(), mirror, group: true });
        continue;
      }
      let per = hours / cls.length;
      if (!Number.isInteger(per) && ctx.ownClass) {
        ctx.warn(`'${m[0].trim()}' ${hours}시수를 ${cls.length}개 학급에 나눌 수 없음 → 담당 학급 ${ctx.ownClass}의 수업으로 보정`, 'fix');
        cls = [ctx.ownClass]; per = hours;
      } else if (!Number.isInteger(per)) ctx.warn(`'${m[0].trim()}' ${hours}시수를 ${cls.join(',')} ${cls.length}개 학급에 나누면 ${per.toFixed(1)} — 확인 필요`);
      items.push({ classes: cls, subject: subj, hoursPerClass: per, total: hours, raw: m[0].trim(), mirror });
    }
    return items;
  }

  /* ---------------- HWPX → 배정 레코드 ---------------- */
  function levelOfTable(t) {
    const txt = t.cells.map(c => c.text).join(' ');
    if (/전공과|전공 과정/.test(txt) && /전공1/.test(txt)) return '전공';
    if (/고등학교/.test(txt) && /고1/.test(txt)) return '고';
    if (/중학교/.test(txt) && /중1/.test(txt)) return '중';
    if (/초등학교/.test(txt)) return '초';
    return null;
  }

  function extractAssignments(tables, opts = {}) {
    const classList = opts.classList || [];
    const warnings = [];
    const records = [];       // 실제 수업 (교사, 학급, 과목, 시수)
    const mirrors = [];       // 지원 받는 쪽에 다시 적힌 항목 (중복 확인용)
    const teachers = {};      // 교사별 표기 시수
    const summary = [];       // 과정 요약 (필요시수 등)
    const specialNames = {};  // 영양교사/보건교사 → 실명

    // 먼저 '※영양 곽지은' 같은 행에서 실명 확보
    for (const t of tables) for (const c of t.cells) {
      if (/^※?\s*영양$/.test(c.text)) specialNames['영양교사'] = null;
    }

    for (const t of tables) {
      const level = levelOfTable(t);
      if (!level) continue;
      const g = gridOf(t);
      const headerRow = g.findIndex(row => row.some(x => x && /이름/.test(x.cell.text)) && row.some(x => x && /과목별/.test(x.cell.text)));
      if (headerRow < 0) continue;
      // 과정 요약
      const need = t.cells.find(c => c.r === 1 && /^\d+$/.test(c.text));
      summary.push({ level, need: need ? +need.text : null, raw: t.cells.filter(c => c.r === 1).map(c => c.text).join(' | ') });

      // 이름 실명 보정용
      for (let r = headerRow + 1; r < t.rows; r++) {
        const lab = g[r][0] && g[r][0].cell.text;
        const nm = g[r][3] && g[r][3].cell.text;
        if (/영양/.test(lab || '') && nm && !/교사/.test(nm)) specialNames['영양교사'] = normTeacher(nm);
        if (/보건/.test(lab || '') && nm && !/교사/.test(nm)) specialNames['보건교사'] = normTeacher(nm);
      }

      for (let r = headerRow + 1; r < t.rows; r++) {
        const row = g[r];
        const col = k => (row[k] ? row[k].cell.text : '');
        const label0 = col(0);
        if (/소계|총계/.test(label0)) continue;
        if (/^※/.test(label0) || /순회/.test(label0)) continue; // 설명행(순회·보건·영양 요약)
        const detailCell = row[7];
        if (!detailCell) continue;
        // 같은 내역셀이 여러 행에 걸치면 첫 행에서만 처리
        if (!detailCell.origin) continue;
        const detail = detailCell.cell.text;
        if (!detail) continue;
        let teacherRaw = col(3);
        let teacher = normTeacher(teacherRaw);
        if (/영양교사|보건교사/.test(teacherRaw)) teacher = specialNames[teacherRaw.trim()] || teacherRaw.trim();
        if (!teacher) continue;
        const role = col(2) || (/교과/.test(label0) ? '교과' : /지원/.test(label0) ? '지원' : '');
        // 지원 '받는' 행: 타학년지원 칸이 + 이거나, 지원 블록이면서 - 가 아님 (- 는 보내는 교사 본인 행)
        const supVal = parseFloat(col(6).replace(/[^\d.-]/g, ''));
        const inSupportBlock = /지원/.test(label0) || (row[1] && /지원/.test(row[1].cell.text)) || /지원/.test(role);
        const isSupportRow = supVal > 0 || (inSupportBlock && !(supVal < 0));
        // 담임행 기본 대상
        let defaultTargets = null;
        const gradeTxt = (label0.match(/(\d)/) || [])[1];
        const clsTxt = (col(1).match(/^(\d)$/) || [])[1];
        if (/담임/.test(role) && gradeTxt && clsTxt) defaultTargets = [{ level, grade: +gradeTxt, cls: +clsTxt }];
        const ownClass = (/담임|부/.test(role) && gradeTxt && clsTxt) ? `${level}${gradeTxt}-${clsTxt}` : null;

        // 교사 표기 시수 (교사의 첫 행에서)
        if (row[5] && row[5].origin && /^\d+$/.test(col(5))) {
          teachers[teacher] = teachers[teacher] || { teacher, level, roles: new Set(), declared: 0, rowsText: [] };
          teachers[teacher].declared += +col(5);
        }
        teachers[teacher] = teachers[teacher] || { teacher, level, roles: new Set(), declared: 0, rowsText: [] };
        if (role) teachers[teacher].roles.add(role === '부' ? '부담임' : role);
        teachers[teacher].rowsText.push(detail);

        const ctx = {
          level, teacher, classList, defaultTargets, ownClass, fixHomeroomTypos: opts.fixHomeroomTypos !== false,
          warn: (msg, kind) => warnings.push({ level, teacher, msg, detail, kind: kind || 'check' }),
        };
        const items = parseDetail(detail, ctx);
        for (const it of items) {
          // 지원행의 ♥♣★ 항목은 보내는 교사 쪽에 이미 있으므로 중복 → mirror
          const target = (isSupportRow && it.mirror) ? mirrors : records;
          for (const cls of it.classes) {
            const subject = normSubject(it.subject, opts.aliases);
            const roleN = role === '부' ? '부담임' : role;
            target.push({
              level, teacher, role: roleN, class: cls,
              subjectRaw: it.subject, subject,
              hours: it.hoursPerClass, support: it.mirror, assumed: !!it.assumed, raw: it.raw,
              group: !!it.group,
              // 담임과 함께 들어가는 수업(산행 체험·동시건강) — 시간표에는 담임 이름만 남음
              coteach: (subject === '체험' && roleN !== '담임') || /^동시/.test(subject),
            });
          }
        }
      }
    }
    for (const k in teachers) teachers[k].roles = [...teachers[k].roles];
    return { records, mirrors, teachers, warnings, summary };
  }

  /* ---------------- XLSX 시간표 DB 읽기 ---------------- */
  function readTimetableDB(wb, XLSX, sheetName) {
    const name = sheetName || wb.SheetNames.find(n => /입력\s*DB/.test(n)) || wb.SheetNames[0];
    const ws = wb.Sheets[name];
    const rows = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null, blankrows: true });
    const slots = [];
    const classes = [];
    for (let r = 0; r < rows.length; r++) {
      const row = rows[r] || [];
      if (String(row[2] || '').trim() !== '과목') continue;
      const cls = String(row[1] || '').trim();
      if (!cls) continue;
      classes.push(cls);
      const roomRow = rows[r + 1] || [], tRow = rows[r + 2] || [];
      for (let i = 0; i < 30; i++) {
        const c = 3 + i;
        const subj = row[c];
        if (subj == null || String(subj).trim() === '') continue;
        slots.push({
          class: cls, day: DAYS[Math.floor(i / 6)], period: (i % 6) + 1, idx: i,
          subjectRaw: String(subj).trim(),
          room: roomRow[c] ? String(roomRow[c]).trim() : '',
          teacher: normTeacher(tRow[c] ? String(tRow[c]) : ''),
          cell: XLSX.utils.encode_cell({ r, c }),
        });
      }
    }
    return { sheet: name, classes, slots };
  }

  /* ---------------- 대조 ---------------- */
  function levelOfClass(c) { const m = c.match(LEVEL_RE); return m ? m[1] : ''; }

  function reconcile(plan, tt, opts = {}) {
    const aliases = opts.aliases || DEFAULT_SUBJECT_ALIASES;
    // 엑셀 슬롯 과목 표준화 (월 1교시 창체 → 월1창체)
    for (const s of tt.slots) {
      let sub = normSubject(s.subjectRaw, aliases);
      if (sub === '체험' && s.day === '월' && s.period === 1 && /창체/.test(s.subjectRaw)) sub = '월1창체';
      s.subject = sub;
    }
    const key = (...a) => a.join('|');
    // 이동수업: (학년, 교사, 과목)이 배정표에 '학년(이동)'으로 있으면 시간표 슬롯도 학년 묶음으로 집계
    const groupKeys = new Set(plan.records.filter(r => r.group).map(r => key(r.class.replace('(이동)', ''), r.teacher, r.subject)));
    for (const s of tt.slots) {
      const grade = s.class.replace(/-\d+$/, '');
      s.rclass = groupKeys.has(key(grade, s.teacher, s.subject)) ? grade + '(이동)' : s.class;
    }
    const main = plan.records.filter(r => !r.coteach);
    const cot = plan.records.filter(r => r.coteach);
    const planCT = {}, ttCT = {}, planCS = {}, ttCS = {}, planCTS = {}, ttCTS = {};
    const add = (o, k, v) => { o[k] = (o[k] || 0) + v; };
    for (const r of main) {
      add(planCT, key(r.class, r.teacher), r.hours);
      add(planCS, key(r.class, r.subject), r.hours);
      add(planCTS, key(r.class, r.teacher, r.subject), r.hours);
    }
    for (const s of tt.slots) {
      add(ttCT, key(s.rclass, s.teacher), 1);
      add(ttCS, key(s.rclass, s.subject), 1);
      add(ttCTS, key(s.rclass, s.teacher, s.subject), 1);
    }
    // 동시수업 확인: 그 학급 시간표에 해당 과목(체험 / 건강과여가) 칸이 시수 이상 있는지
    const coteach = cot.map(r => {
      const subj = /^동시/.test(r.subject) ? '건강과여가' : r.subject;
      const have = tt.slots.filter(s => s.class === r.class && s.subject === subj);
      return { class: r.class, teacher: r.teacher, subject: r.subject, hours: r.hours, slotsInClass: have.length,
        when: have.map(s => s.day + s.period).join(' '), ok: have.length >= r.hours };
    });
    const diff = (a, b) => {
      const ks = new Set([...Object.keys(a), ...Object.keys(b)]);
      const out = [];
      for (const k of ks) {
        const p = a[k] || 0, t = b[k] || 0;
        out.push({ key: k.split('|'), plan: +p.toFixed(2), tt: t, diff: +(t - p).toFixed(2) });
      }
      return out.sort((x, y) => x.key.join().localeCompare(y.key.join(), 'ko'));
    };
    const byClassTeacher = diff(planCT, ttCT);
    const byClassSubject = diff(planCS, ttCS);
    const byDetail = diff(planCTS, ttCTS);

    // 교사별 합계: 표기 시수 vs 배정표 내역 합 vs 시간표 실제
    const tPlan = {}, tTT = {}, tAll = {};
    const tCo = {};
    for (const r of main) add(tPlan, r.teacher, r.hours);
    for (const r of cot) add(tCo, r.teacher, r.hours);
    for (const r of plan.records) add(tAll, r.teacher, r.hours);
    for (const s of tt.slots) if (s.teacher) add(tTT, s.teacher, 1);
    const names = new Set([...Object.keys(plan.teachers), ...Object.keys(tTT)]);
    const byTeacher = [...names].map(n => ({
      teacher: n, level: (plan.teachers[n] || {}).level || '',
      roles: ((plan.teachers[n] || {}).roles || []).join(','),
      declared: (plan.teachers[n] || {}).declared || 0,
      planAll: +(tAll[n] || 0).toFixed(2), coteach: +(tCo[n] || 0).toFixed(2),
      planSum: +(tPlan[n] || 0).toFixed(2), tt: tTT[n] || 0,
    })).map(x => ({ ...x, diffDeclared: +(x.planAll - x.declared).toFixed(2), diffTT: +(x.tt - x.planSum).toFixed(2) }))
      .sort((a, b) => ('초중고전'.indexOf((a.level || '?')[0]) - '초중고전'.indexOf((b.level || '?')[0])) || a.teacher.localeCompare(b.teacher, 'ko'));

    // 같은 교사 같은 시각 두 학급 (동시수업이거나 입력 오류)
    const teacherAt = {};
    for (const s of tt.slots) if (s.teacher) (teacherAt[key(s.teacher, s.idx)] = teacherAt[key(s.teacher, s.idx)] || []).push(s);
    const teacherClash = Object.values(teacherAt).filter(a => a.length > 1).map(a => ({
      teacher: a[0].teacher, day: a[0].day, period: a[0].period,
      classes: a.map(s => `${s.class}(${s.subjectRaw})`).join(', '),
      sameSubject: new Set(a.map(s => s.subject)).size === 1,
    })).sort((x, y) => x.teacher.localeCompare(y.teacher, 'ko') || x.day.localeCompare(y.day) || x.period - y.period);

    // 특별실 겹침
    const roomAt = {};
    const shared = new Set((opts.sharedRooms || ['강당', '도서관']).map(normRoom));
    for (const s of tt.slots) if (s.room && !/^교실$/.test(s.room)) {
      const rk = normRoom(s.room);
      if (shared.has(rk)) continue;
      (roomAt[key(rk, s.idx)] = roomAt[key(rk, s.idx)] || []).push(s);
    }
    const roomClash = Object.entries(roomAt).filter(([, a]) => a.length > 1 && new Set(a.map(s => s.teacher)).size > 1).map(([k, a]) => ({
      room: k.split('|')[0], day: a[0].day, period: a[0].period,
      classes: a.map(s => `${s.class}(${s.teacher})`).join(', '),
      crossLevel: new Set(a.map(s => levelOfClass(s.class))).size > 1,
    }));

    // 학급별 주간 시수
    const classTotals = {};
    for (const c of tt.classes) classTotals[c] = { class: c, tt: 0, plan: 0 };
    for (const s of tt.slots) if (classTotals[s.class]) { classTotals[s.class].tt++; if (s.rclass !== s.class) classTotals[s.class].group = (classTotals[s.class].group || 0) + 1; }
    for (const r of main) { if (r.group) continue; classTotals[r.class] = classTotals[r.class] || { class: r.class, tt: 0, plan: 0 }; classTotals[r.class].plan += r.hours; }
    for (const c of Object.values(classTotals)) { c.group = c.group || 0; c.diff = c.tt - c.group - c.plan; }

    // 시간표에만 있는 교사명 / 배정표에만 있는 교사
    const onlyTT = [...new Set(tt.slots.map(s => s.teacher))].filter(n => n && !plan.teachers[n]);
    const onlyPlan = Object.keys(plan.teachers).filter(n => !tTT[n]);

    return { byClassTeacher, byClassSubject, byDetail, byTeacher, teacherClash, roomClash, coteach, classTotals: Object.values(classTotals), onlyTT, onlyPlan };
  }

  const ROOM_ALIASES = {
    '운동': '운동놀이실', '운동놀이실': '운동놀이실', '온동': '운동놀이실',
    '트램': '트램폴린', '트램폴린': '트램폴린', '트램플린': '트램폴린',
    '상상': '상상체험교실', '상상체험교실': '상상체험교실',
    '교과실': '초등교과실', '초등교과실': '초등교과실',
    '체력': '체력단련실', '체단': '체력단련실', '체단실': '체력단련실', '체력단련실': '체력단련실',
    '컴1': '컴퓨터실1', '컴2': '컴퓨터실2', '아이온': '아이온교실', '아이온실': '아이온교실',
    '도서실': '도서관', '도서관': '도서관', '제과': '제과제빵실', '직교실': '직업교과실', '직교': '직업교과실',
  };
  function normRoom(r) { const t = String(r).replace(/\s/g, ''); return ROOM_ALIASES[t] || t; }

  /* ---------------- 표준 배정표(내년 입력용) ↔ 레코드 ---------------- */
  const STD_HEADERS = ['과정', '학급', '과목', '주당시수', '교사', '역할', '타과정지원', '비고'];
  function recordsToStdRows(records) {
    // 같은 교사·과목·시수로 여러 학급이면 한 줄로 묶지 않고 학급별 1줄 (필터·피벗이 쉬움)
    return records.map(r => [r.level, r.class, r.subject, r.hours, r.teacher, r.role || '', r.support ? 'Y' : '', r.assumed ? '시수 가정값' : '']);
  }
  function stdRowsToRecords(rows) {
    const out = [];
    for (const row of rows) {
      if (!row || !row[1] || !row[4]) continue;
      out.push({ level: row[0] || levelOfClass(String(row[1])), class: String(row[1]).trim(), subject: normSubject(row[2]), subjectRaw: row[2],
        hours: +row[3] || 0, teacher: normTeacher(row[4]), role: row[5] || '', support: row[6] === 'Y' });
    }
    return out;
  }
  function planFromStdRecords(records) {
    const teachers = {};
    for (const r of records) {
      const t = teachers[r.teacher] = teachers[r.teacher] || { teacher: r.teacher, level: r.level, roles: [], declared: 0 };
      t.declared += r.hours;
      if (r.role && !t.roles.includes(r.role)) t.roles.push(r.role);
    }
    return { records, mirrors: [], teachers, warnings: [], summary: [] };
  }

  /* ---------------- 시간표 DB 뼈대 생성 (내년) ---------------- */
  // 학급별로 "넣어야 할 수업 카드" 목록: 과목·교사·시수
  function lessonCards(records) {
    const m = {};
    for (const r of records) {
      const k = [r.class, r.subject, r.teacher].join('|');
      m[k] = m[k] || { class: r.class, subject: r.subject, teacher: r.teacher, hours: 0 };
      m[k].hours += r.hours;
    }
    return Object.values(m).sort((a, b) => a.class.localeCompare(b.class, 'ko', { numeric: true }) || b.hours - a.hours);
  }


  /* ---------------- 구조화 데이터 → 한글 배정표 내역 문자열 ---------------- */
  // 같은 학년 모든 학급에 같은 과목·같은 시수면 "[초1] 수학(6)"(학년 합계)로, 아니면 학급별로 묶음
  function formatTeacherLine(recs, classList) {
    const parts = [];
    const own = recs.filter(r => !r.support), sup = recs.filter(r => r.support);
    const fmt = (rs) => {
      const out = [];
      const grade = c => c.replace(/-\d+$/, '').replace('(이동)', '');
      const used = new Set();
      // 1) 학년 단위로 묶을 수 있는 것
      const bySG = {};
      rs.forEach((r, i) => { if (r.group) return; const k = grade(r.class) + '|' + r.subject + '|' + r.hours; (bySG[k] = bySG[k] || []).push(i); });
      const gradeItems = {};
      for (const k in bySG) {
        const [g, subj, h] = k.split('|');
        const all = classList.filter(c => c.startsWith(g + '-'));
        const mine = bySG[k].map(i => rs[i].class);
        if (all.length > 1 && all.every(c => mine.includes(c))) {
          (gradeItems[g] = gradeItems[g] || []).push(`${subj}(${+h * all.length})`);
          bySG[k].forEach(i => used.add(i));
        }
      }
      for (const g in gradeItems) out.push(`[${g}] ${gradeItems[g].join(', ')}`);
      // 2) 이동수업
      const grp = rs.filter(r => r.group);
      const gg = {};
      grp.forEach(r => { const g = grade(r.class); (gg[g] = gg[g] || []).push(`◆${r.subject}(${r.hours})`); });
      for (const g in gg) out.push(`[${g}] ${gg[g].join(', ')}`);
      // 3) 학급별
      const byC = {};
      rs.forEach((r, i) => { if (used.has(i) || r.group) return; (byC[r.class] = byC[r.class] || []).push(`${r.subject}(${r.hours})`); });
      Object.keys(byC).sort((a, b) => a.localeCompare(b, 'ko', { numeric: true })).forEach(c => out.push(`[${c}] ${byC[c].join(', ')}`));
      return out;
    };
    parts.push(...fmt(own));
    const s2 = fmt(sup);
    if (s2.length) parts.push('♥' + s2.join(', '));
    return parts.join(' / ');
  }

  function teacherSummaryRows(records, classList) {
    const by = {};
    for (const r of records) (by[r.teacher] = by[r.teacher] || []).push(r);
    const order = '초중고전';
    return Object.keys(by).map(t => {
      const rs = by[t];
      const home = rs.find(r => r.role === '담임');
      const sub = rs.find(r => r.role === '부담임');
      const lv = rs[0].level;
      const role = home ? `${home.class} 담임` : sub ? `${sub.class} 부담임` : (rs[0].role || '교과');
      const total = rs.reduce((a, r) => a + r.hours * (r.group ? 1 : 1), 0);
      return { level: lv, teacher: t, role, total: +total.toFixed(2), line: formatTeacherLine(rs, classList) };
    }).sort((a, b) => (order.indexOf(a.level[0]) - order.indexOf(b.level[0])) || a.role.localeCompare(b.role, 'ko', { numeric: true }) || a.teacher.localeCompare(b.teacher, 'ko'));
  }

  return {
    DAYS, PERIODS, formatTeacherLine, teacherSummaryRows, DEFAULT_SUBJECT_ALIASES, ROOM_ALIASES, STD_HEADERS,
    normSubject, normTeacher, normRoom,
    readHwpxTables, gridOf, parseDetail, extractAssignments,
    readTimetableDB, reconcile, recordsToStdRows, stdRowsToRecords, planFromStdRecords, lessonCards,
  };
});
