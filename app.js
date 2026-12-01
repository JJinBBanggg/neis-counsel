/* 나이스 상담 실적 도우미 — 화면 로직
 * 모든 상담 기록은 메모리(이 탭)에만 있으며, 서버로 보내거나 브라우저 저장소에 저장하지 않습니다. */
(function () {
  'use strict';
  const X = window.NeisXlsx;
  const IND = '개인상담', PAR = '학부모상담';
  const $ = (s, r = document) => r.querySelector(s);
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const pad = (n) => String(n).padStart(2, '0');
  const iso = (d) => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const parseIso = (s) => { const [y, m, d] = s.split('-').map(Number); return new Date(y, m - 1, d); };
  const ymd = (s) => (s || '').replace(/-/g, '');
  const DOW = ['일', '월', '화', '수', '목', '금', '토'];
  const fmtDate = (s) => { if (!s) return ''; const d = parseIso(s); return `${d.getMonth() + 1}/${d.getDate()}(${DOW[d.getDay()]})`; };

  const I = {
    upload: '<svg viewBox="0 0 24 24" width="30" height="30" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="M17 8l-5-5-5 5"/><path d="M12 3v12"/></svg>',
    file: '<svg viewBox="0 0 24 24" width="26" height="26" fill="none" stroke="#0f9d6b" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round"><path d="M14 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V8z"/><path d="M14 2v6h6"/><path d="M8 13l3 3 5-5"/></svg>',
    info: '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2"><circle cx="12" cy="12" r="10"/><path d="M12 16v-4M12 8h.01"/></svg>',
    warn: '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2"><path d="M10.3 3.9L1.8 18a2 2 0 0 0 1.7 3h17a2 2 0 0 0 1.7-3L13.7 3.9a2 2 0 0 0-3.4 0z"/><path d="M12 9v4M12 17h.01"/></svg>',
    ok: '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><path d="M20 6L9 17l-5-5"/></svg>',
    x: '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round"><path d="M18 6L6 18M6 6l12 12"/></svg>',
    left: '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><path d="M15 18l-6-6 6-6"/></svg>',
    right: '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><path d="M9 18l6-6-6-6"/></svg>',
    refresh: '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 12a9 9 0 1 1-2.6-6.4L21 8"/><path d="M21 3v5h-5"/></svg>',
    trash: '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M3 6h18M8 6V4h8v2M19 6l-1 14H6L5 6"/></svg>',
    copy: '<svg viewBox="0 0 24 24" width="15" height="15" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="9" y="9" width="13" height="13" rx="2"/><path d="M5 15H4a2 2 0 0 1-2-2V4a2 2 0 0 1 2-2h9a2 2 0 0 1 2 2v1"/></svg>',
    download: '<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><path d="M7 10l5 5 5-5M12 15V3"/></svg>',
    plus: '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round"><path d="M12 5v14M5 12h14"/></svg>',
    ai: '<svg viewBox="0 0 24 24" width="16" height="16" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3l1.9 5.1L19 10l-5.1 1.9L12 17l-1.9-5.1L5 10l5.1-1.9z"/><path d="M19 15l.8 2.2L22 18l-2.2.8L19 21l-.8-2.2L16 18l2.2-.8z"/></svg>',
    minus: '<svg viewBox="0 0 24 24" width="12" height="12" fill="none" stroke="currentColor" stroke-width="3" stroke-linecap="round"><path d="M5 12h14"/></svg>',
  };

  // ---------------- 상태 ----------------
  function defaultCfg() {
    const now = new Date();
    const year = now.getMonth() + 1 <= 2 ? now.getFullYear() - 1 : now.getFullYear();
    const lastFeb = new Date(year + 1, 2, 0);
    return {
      year, grade: 1, nInd: 30, nPar: 10,
      start: `${year}-03-02`, end: iso(lastFeb),
      mediaInd: '면담', mediaPar: '사이버상담', people: 1,
      genderMode: 'each', timeMode: 'type', minInd: 10, minPar: 20,
      semester: 'auto',
    };
  }
  let S;
  function resetState() {
    S = {
      step: 1, maxStep: 1, cfg: defaultCfg(), an: null, records: [], closures: new Set(),
      mode: IND, allowOff: false, view: null, filter: 'all', selected: new Set(), positive: true,
      copied: new Set(), lastBuild: null, seq: 1,
    };
  }
  resetState();

  const counts = () => {
    let i = 0, p = 0;
    for (const r of S.records) r.type === IND ? i++ : p++;
    return { ind: i, par: p, all: i + p };
  };
  const target = () => ({ ind: +S.cfg.nInd || 0, par: +S.cfg.nPar || 0, all: (+S.cfg.nInd || 0) + (+S.cfg.nPar || 0) });

  // ---------------- 공통 UI ----------------
  let toastTimer;
  function toast(msg, kind = '') {
    const t = $('#toast');
    t.textContent = msg;
    t.className = 'toast show ' + kind;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => (t.className = 'toast ' + kind), 2600);
  }
  function confirmBox(title, body, okLabel = '확인', danger = false) {
    return new Promise((res) => {
      const m = $('#modal');
      m.innerHTML = `<div class="box" role="dialog" aria-modal="true"><h3>${esc(title)}</h3><div>${body}</div>
        <div class="btns"><button class="btn" data-a="no">취소</button><button class="btn ${danger ? 'navy' : 'primary'}" data-a="yes">${esc(okLabel)}</button></div></div>`;
      m.hidden = false;
      m.onclick = (e) => {
        const a = e.target.closest('[data-a]')?.dataset.a || (e.target === m ? 'no' : null);
        if (!a) return;
        m.hidden = true; m.innerHTML = '';
        res(a === 'yes');
      };
      m.querySelector('[data-a="yes"]').focus();
    });
  }
  const alertBox = (kind, html) => `<div class="alert ${kind}">${I[kind === 'err' ? 'warn' : kind === 'ok' ? 'ok' : kind === 'warn' ? 'warn' : 'info']}<div>${html}</div></div>`;

  function renderStepper() {
    const names = ['기본 정보', '상담일자 선택', '상담 기록 작성', '파일 저장·복사'];
    $('#stepper').innerHTML = names.map((n, i) => {
      const k = i + 1;
      const cls = k === S.step ? 'active' : k < S.step || k <= S.maxStep ? 'done' : '';
      return `<button type="button" class="${cls}" data-go="${k}" ${k > S.maxStep ? 'disabled' : ''}><span class="num">${k < S.step || (k <= S.maxStep && k !== S.step) ? '✓' : k}</span><span class="lbl">${n}</span></button>`;
    }).join('');
  }

  function go(step) {
    if (step > S.maxStep) return;
    if (step === 3) prepareRecords();
    S.step = step;
    for (let k = 1; k <= 4; k++) $('#step' + k).hidden = k !== step;
    renderStepper();
    render();
    window.scrollTo({ top: 0 });
  }
  function render() {
    ({ 1: renderStep1, 2: renderStep2, 3: renderStep3, 4: renderStep4 })[S.step]();
  }

  // ======================= STEP 1 =======================
  function renderStep1() {
    const c = S.cfg, t = target();
    const mediaOpts = X.optionsFor(S.an, '상담매체구분') || X.DEFAULT_LISTS['상담매체구분'];
    const opt = (list, v) => list.map((o) => `<option ${String(o) === String(v) ? 'selected' : ''}>${esc(o)}</option>`).join('');
    $('#step1').innerHTML = `
      <div class="step-head"><div><h1>기본 정보 설정</h1><p>학년과 상담 건수를 정하고, 나이스에서 받은 원본 양식을 올려 주세요.</p></div></div>
      <div class="grid2">
        <div class="card">
          <h2>상담 기본 정보</h2>
          <div class="fields">
            <div class="field"><label for="f-year">학년도</label><input class="input" id="f-year" type="number" min="2000" max="2100" value="${c.year}" data-cfg="year"></div>
            <div class="field"><label>학교급</label><input class="input" value="초등학교" disabled></div>
            <div class="field"><label for="f-grade">학년</label><select class="input" id="f-grade" data-cfg="grade">${[1, 2, 3, 4, 5, 6].map((g) => `<option value="${g}" ${+c.grade === g ? 'selected' : ''}>${g}학년</option>`).join('')}</select></div>
            <div class="field"><label for="f-nind">개인상담 건수</label><div class="input-unit"><input class="input" id="f-nind" type="number" min="0" max="3000" value="${c.nInd}" data-cfg="nInd"><span>건</span></div></div>
            <div class="field"><label for="f-npar">학부모상담 건수</label><div class="input-unit"><input class="input" id="f-npar" type="number" min="0" max="3000" value="${c.nPar}" data-cfg="nPar"><span>건</span></div></div>
            <div class="field"><label for="f-people">상담인원</label><div class="input-unit"><input class="input" id="f-people" type="number" min="1" max="99" value="${c.people}" data-cfg="people"><span>명</span></div></div>
            <div class="field"><label for="f-start">상담기간 시작일</label><input class="input" id="f-start" type="date" value="${c.start}" data-cfg="start"></div>
            <div class="field"><label for="f-end">상담기간 종료일</label><input class="input" id="f-end" type="date" value="${c.end}" data-cfg="end"></div>
            <div class="field"><label for="f-sem">학기 (상담 문구 기준)</label><select class="input" id="f-sem" data-cfg="semester">
              <option value="auto" ${c.semester === 'auto' ? 'selected' : ''}>날짜로 자동 (3~8월 1학기)</option>
              <option value="1" ${c.semester === '1' ? 'selected' : ''}>1학기</option>
              <option value="2" ${c.semester === '2' ? 'selected' : ''}>2학기</option>
            </select></div>
          </div>
          <div class="total-box"><div><div class="hint">전체 상담 건수</div><b id="totalN">${t.all}</b> <span>건</span></div>
            <div class="split"><span class="badge ind">개인 ${t.ind}</span> <span class="badge par">학부모 ${t.par}</span></div></div>

          <div class="sub-title">기록 기본값 · 3단계에서 행별로 바꿀 수 있어요</div>
          <div class="fields">
            <div class="field"><label for="f-mi">개인상담 매체</label><select class="input" id="f-mi" data-cfg="mediaInd">${opt(mediaOpts, c.mediaInd)}</select></div>
            <div class="field"><label for="f-mp">학부모상담 매체</label><select class="input" id="f-mp" data-cfg="mediaPar">${opt(mediaOpts, c.mediaPar)}</select></div>
            <div class="field"><label for="f-gm">성별 입력 방식</label><select class="input" id="f-gm" data-cfg="genderMode">
              <option value="each" ${c.genderMode === 'each' ? 'selected' : ''}>기록마다 직접 선택</option>
              ${['남', '여', '혼성'].map((g) => `<option value="${g}" ${c.genderMode === g ? 'selected' : ''}>모두 '${g}'(으)로 시작</option>`).join('')}
            </select></div>
            <div class="field"><label for="f-tm">상담시간 입력 방식</label><select class="input" id="f-tm" data-cfg="timeMode">
              <option value="type" ${c.timeMode === 'type' ? 'selected' : ''}>유형별 같은 시간</option>
              <option value="each" ${c.timeMode === 'each' ? 'selected' : ''}>기록마다 직접 입력</option>
            </select></div>
            ${c.timeMode === 'type' ? `
            <div class="field"><label for="f-mini">개인상담 시간</label><div class="input-unit"><input class="input" id="f-mini" type="number" min="1" max="600" value="${c.minInd}" data-cfg="minInd"><span>분</span></div></div>
            <div class="field"><label for="f-minp">학부모상담 시간</label><div class="input-unit"><input class="input" id="f-minp" type="number" min="1" max="600" value="${c.minPar}" data-cfg="minPar"><span>분</span></div></div>` : ''}
          </div>
          <p class="hint" style="margin:12px 0 0">상담시간은 분 단위로 입력하면 나이스 형식(시·분)으로 자동 환산됩니다. 예) 90분 → 1시 30분</p>
        </div>

        <div class="card">
          <h2>나이스 원본 양식 <span class="badge">${S.an ? '업로드됨' : '선택 사항'}</span></h2>
          <div id="tplArea">${tplHtml()}</div>
        </div>
      </div>
      <div class="footer-nav"><span class="msg" id="s1msg"></span><button class="btn primary lg" id="toStep2">상담일자 선택하기 ${I.right}</button></div>`;
    updateS1Msg();
  }

  function tplHtml() {
    const a = S.an;
    const fileInput = `<input type="file" id="tplFile" accept=".xlsx,.xls,.cell,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" hidden>`;
    if (!a) {
      return `${fileInput}
        <div class="drop" id="drop" tabindex="0" role="button" aria-label="원본 양식 파일 선택">
          <div style="color:var(--blue)">${I.upload}</div>
          <div class="big">파일을 끌어다 놓거나 클릭해서 선택</div>
          <div class="hint">나이스에서 받은 '상담관리 업로드서식' (.xlsx)</div>
        </div>
        ${alertBox('info', 'XLS·CELL 파일은 한셀/엑셀에서 <b>다른 이름으로 저장 → Excel 통합 문서(.xlsx)</b>로 바꾼 뒤 올려 주세요. 원본이 없어도 4단계의 <b>열별 복사</b>는 사용할 수 있습니다.')}`;
    }
    const exist = a.existingRows.length;
    const draw = a.drawings.filter((d) => d.to >= a.dataStart);
    const fields = X.FIELDS.map((f) => a.colMap[f]).join('');
    return `${fileInput}
      <div class="file-chip">${I.file}<div><div class="name">${esc(a.fileName)}</div><div class="hint">시트 '${esc(a.sheet.name)}' · 열 제목 ${a.headerRow}행 · 입력 시작 ${a.dataStart}행</div></div>
        <div class="actions"><button class="btn sm" id="tplChange">변경</button><button class="btn sm danger" id="tplRemove">삭제</button></div></div>
      <div class="facts">
        <div class="fact"><b>${a.capacity.toLocaleString()}행</b>입력 가능 (${a.dataStart}~${a.capEnd}행)</div>
        <div class="fact"><b>16개 열 확인</b>${fields === 'ABCDEFGHIJKLMNOP' ? 'A~P 표준 순서' : '열 위치 자동 대응'}</div>
        <div class="fact"><b>${a.validationCount}개</b>콤보박스(유효성 검사)</div>
        <div class="fact"><b>${a.hiddenSheets.length ? esc(a.hiddenSheets.join(', ')) : '없음'}</b>숨김 시트 · 이름 정의 ${Object.keys(a.definedNames).length}개</div>
      </div>
      ${alertBox('ok', '원본 서식을 그대로 두고 데이터 칸만 채웁니다. 상담구분 목록도 원본의 콤보박스 목록을 따릅니다.')}
      ${exist ? alertBox('warn', `입력 영역에 기존 데이터 ${exist}행이 있습니다. 결과 파일에서는 새 기록으로 바뀝니다(원본 파일은 그대로).`) : ''}
      ${draw.map((d) => alertBox('info', `시트 위 안내 상자(${d.from}~${d.to}행 위치): “${esc(d.text.slice(0, 40))}” — 셀 값과 별개인 도형이라 그대로 둡니다.`)).join('')}
      ${a.warnings.map((w) => alertBox('warn', esc(w))).join('')}`;
  }

  function updateS1Msg() {
    const t = target(), c = S.cfg;
    const el = $('#s1msg'), btn = $('#toStep2');
    if (!el) return;
    let msg = '';
    if (t.all <= 0) msg = '상담 건수를 1건 이상 입력해 주세요.';
    else if (!c.start || !c.end || c.start > c.end) msg = '상담기간을 확인해 주세요.';
    else if (S.an && t.all > S.an.capacity) msg = `원본 입력 가능 행(${S.an.capacity})보다 많아 파일을 나누어 저장합니다.`;
    el.textContent = msg;
    btn.disabled = t.all <= 0 || !c.start || !c.end || c.start > c.end;
    $('#totalN').textContent = t.all;
    const sp = $('.total-box .split');
    if (sp) sp.innerHTML = `<span class="badge ind">개인 ${t.ind}</span> <span class="badge par">학부모 ${t.par}</span>`;
  }

  async function loadTemplate(file) {
    if (!file) return;
    if (/\.(xls|cell)$/i.test(file.name)) {
      toast('XLS·CELL 형식은 지원하지 않습니다. XLSX로 저장해 주세요.', 'err');
      $('#tplArea').insertAdjacentHTML('beforeend', alertBox('err', `<b>${esc(file.name)}</b>: 한셀/엑셀에서 <b>다른 이름으로 저장 → Excel 통합 문서(*.xlsx)</b>로 저장한 뒤 다시 올려 주세요.`));
      return;
    }
    try {
      const an = await X.analyze(await file.arrayBuffer(), file.name);
      S.an = an;
      S.lastBuild = null;
      // 원본 목록에 없는 매체 기본값 보정
      const media = X.optionsFor(an, '상담매체구분');
      if (media && !media.includes(S.cfg.mediaInd)) S.cfg.mediaInd = media[0];
      if (media && !media.includes(S.cfg.mediaPar)) S.cfg.mediaPar = media.includes('사이버상담') ? '사이버상담' : media[0];
      renderStep1();
      toast('원본 양식을 확인했습니다.', 'ok');
    } catch (e) {
      console.error(e);
      toast(e.user ? '양식을 확인할 수 없습니다.' : '파일을 읽는 중 오류가 발생했습니다.', 'err');
      $('#tplArea').insertAdjacentHTML('beforeend', alertBox('err', esc(e.user ? e.message : '파일을 읽는 중 오류: ' + e.message)));
    }
  }

  // ======================= STEP 2 =======================
  const holidayName = (s) => window.KR_HOLIDAYS[s] || '';
  const dayInfo = (s) => {
    const d = parseIso(s);
    const dow = d.getDay();
    const hol = holidayName(s);
    const closed = S.closures.has(s);
    return { dow, hol, closed, off: dow === 0 || dow === 6 || !!hol || closed };
  };
  function monthsInRange() {
    const out = [];
    if (!S.cfg.start || !S.cfg.end) return out;
    const s = parseIso(S.cfg.start), e = parseIso(S.cfg.end);
    for (let d = new Date(s.getFullYear(), s.getMonth(), 1); d <= e; d.setMonth(d.getMonth() + 1)) out.push(`${d.getFullYear()}-${pad(d.getMonth() + 1)}`);
    return out;
  }

  function renderStep2() {
    const months = monthsInRange();
    if (!S.view || !months.includes(S.view)) {
      const today = iso(new Date()).slice(0, 7);
      S.view = months.includes(today) ? today : months[0];
    }
    $('#step2').innerHTML = `
      <div class="step-head"><div><h1>상담일자 선택</h1><p>상담 유형을 고른 뒤 실제 상담한 날짜를 누르세요. 같은 날을 여러 번 누르면 건수가 늘어납니다.</p></div>
        <div style="display:flex;gap:8px;flex-wrap:wrap"><button class="btn" id="btnPaste">날짜 목록 붙여넣기</button><button class="btn danger" id="btnClearDates">${I.trash} 날짜 전체 초기화</button></div></div>
      <div class="progress-grid" id="progGrid"></div>
      <div class="card">
        <div class="cal-top">
          <div class="mode-toggle" role="radiogroup" aria-label="선택 유형">
            <button type="button" class="ind ${S.mode === IND ? 'on' : ''}" data-mode="${IND}"><span class="dot" style="background:var(--blue)"></span>개인상담</button>
            <button type="button" class="par ${S.mode === PAR ? 'on' : ''}" data-mode="${PAR}"><span class="dot" style="background:var(--green)"></span>학부모상담</button>
            <button type="button" class="off ${S.mode === 'close' ? 'on' : ''}" data-mode="close"><span class="dot" style="background:#7b8799"></span>재량휴업일 지정</button>
          </div>
          <label class="switch"><input type="checkbox" id="allowOff" ${S.allowOff ? 'checked' : ''}> 주말·공휴일·휴업일도 선택</label>
        </div>
        <div class="cal-layout">
          <div id="calArea"></div>
          <aside class="side card" style="box-shadow:none;padding:14px" id="sideArea"></aside>
        </div>
      </div>
      <div class="footer-nav"><button class="btn lg" data-go="1">${I.left} 이전</button><span class="msg" id="s2msg"></span><button class="btn primary lg" id="toStep3">상담 문구 만들기 ${I.right}</button></div>`;
    renderCalendar();
  }

  function renderCalendar() {
    const months = monthsInRange();
    const [y, m] = S.view.split('-').map(Number);
    const first = new Date(y, m - 1, 1);
    const days = new Date(y, m, 0).getDate();
    const byDate = {};
    for (const r of S.records) { const b = (byDate[r.date] = byDate[r.date] || { [IND]: 0, [PAR]: 0 }); b[r.type]++; }
    const monthCount = {};
    for (const r of S.records) monthCount[r.date.slice(0, 7)] = (monthCount[r.date.slice(0, 7)] || 0) + 1;
    const today = iso(new Date());
    let cells = DOW.map((d, i) => `<div class="dow ${i === 0 ? 'sun' : i === 6 ? 'sat' : ''}">${d}</div>`).join('');
    for (let i = 0; i < first.getDay(); i++) cells += '<div class="day out"></div>';
    for (let d = 1; d <= days; d++) {
      const s = `${y}-${pad(m)}-${pad(d)}`;
      const inf = dayInfo(s);
      const inRange = s >= S.cfg.start && s <= S.cfg.end;
      const b = byDate[s];
      const cls = ['day', inf.dow === 0 ? 'sun' : '', inf.dow === 6 ? 'sat' : '', inf.hol ? 'hol' : '', inf.closed ? 'closed' : '', inf.off ? 'off' : '',
        inf.off && !S.allowOff && S.mode !== 'close' ? 'locked' : '', !inRange ? 'outrange' : '', s === today ? 'today' : ''].join(' ');
      const label = inf.closed ? '재량휴업일' : inf.hol;
      cells += `<div class="${cls}" data-date="${s}" role="button" tabindex="${inRange ? 0 : -1}" aria-label="${m}월 ${d}일 ${label}">
        <span class="d">${d}</span>${label ? `<span class="hname">${esc(label)}</span>` : ''}
        ${b && b[IND] ? `<span class="chip ind">개인 ${b[IND]}<button type="button" data-dec="${IND}" data-date="${s}" aria-label="개인상담 1건 빼기">${I.minus}</button></span>` : ''}
        ${b && b[PAR] ? `<span class="chip par">학부모 ${b[PAR]}<button type="button" data-dec="${PAR}" data-date="${s}" aria-label="학부모상담 1건 빼기">${I.minus}</button></span>` : ''}
      </div>`;
    }
    const idx = months.indexOf(S.view);
    $('#calArea').innerHTML = `
      <div class="cal-nav">
        <button class="icon-btn" data-month="${months[idx - 1] || ''}" ${idx <= 0 ? 'disabled' : ''} aria-label="이전 달">${I.left}</button>
        <h3>${y}년 ${m}월</h3>
        <button class="icon-btn" data-month="${months[idx + 1] || ''}" ${idx >= months.length - 1 ? 'disabled' : ''} aria-label="다음 달">${I.right}</button>
        <div class="month-chips">${months.map((mm) => `<button type="button" data-month="${mm}" class="${mm === S.view ? 'on' : ''}">${+mm.slice(5)}월${monthCount[mm] ? `<span class="n">${monthCount[mm]}</span>` : ''}</button>`).join('')}</div>
      </div>
      <div class="cal">${cells}</div>
      <div class="legend"><span><i style="background:var(--blue)"></i>개인상담</span><span><i style="background:var(--green)"></i>학부모상담</span><span><i style="background:#f6f7fa;border:1px solid #ddd"></i>주말·공휴일</span><span><i style="background:#e3e6ec"></i>재량휴업일</span></div>`;
    renderSide();
    renderProgress();
  }

  function renderSide() {
    const byDate = {};
    for (const r of S.records) { const b = (byDate[r.date] = byDate[r.date] || { [IND]: 0, [PAR]: 0 }); b[r.type]++; }
    const dates = Object.keys(byDate).sort();
    $('#sideArea').innerHTML = `<h4>선택한 날짜 ${dates.length}일</h4>
      ${dates.length ? `<div class="list">${dates.map((d) => `<div class="row"><span class="date">${fmtDate(d)}</span>
        ${byDate[d][IND] ? `<span class="badge ind">개인 ${byDate[d][IND]}</span>` : ''}${byDate[d][PAR] ? `<span class="badge par">학부모 ${byDate[d][PAR]}</span>` : ''}</div>`).join('')}</div>`
        : '<p class="hint">달력에서 날짜를 누르면 여기에 표시됩니다.</p>'}
      ${S.closures.size ? `<h4 style="margin-top:14px">재량휴업일 ${S.closures.size}일</h4><div class="list">${[...S.closures].sort().map((d) => `<div class="row"><span class="date">${fmtDate(d)}</span><button class="icon-btn" data-unclose="${d}" aria-label="휴업일 해제">${I.x}</button></div>`).join('')}</div>` : ''}`;
  }

  function renderProgress() {
    const c = counts(), t = target();
    const box = (cls, label, v, tv) => `<div class="prog ${cls} ${v === tv && tv ? 'full' : ''}"><div class="top"><span>${label}</span><span>${v === tv && tv ? '완료' : tv - v > 0 ? `${tv - v}건 남음` : v > tv ? `${v - tv}건 초과` : ''}</span></div>
      <div class="val">${v}<small> / ${tv}건</small></div><div class="bar"><i style="width:${tv ? Math.min(100, (v / tv) * 100) : 0}%"></i></div></div>`;
    $('#progGrid').innerHTML = box('', '전체 선택', c.all, t.all) + box('ind', '개인상담', c.ind, t.ind) + box('par', '학부모상담', c.par, t.par);
    const ok = c.ind === t.ind && c.par === t.par;
    $('#toStep3').disabled = !ok;
    $('#s2msg').textContent = ok ? '모든 상담일자를 선택했습니다.' : '설정한 건수를 모두 선택하면 다음 단계로 갈 수 있어요.';
  }

  function newRecord(type, date) {
    return { id: S.seq++, type, date, sub: '', gender: '', minutes: '', media: '', people: S.cfg.people, title: '', content: '', topic: '', pairKey: '', genTitle: '', genContent: '', confirmed: false, fresh: true };
  }

  function addOnDate(date, type, silent) {
    const c = counts(), t = target();
    if (type === IND ? c.ind >= t.ind : c.par >= t.par) {
      if (!silent) toast(`${type} ${type === IND ? t.ind : t.par}건을 모두 선택했습니다. 1단계에서 건수를 늘릴 수 있어요.`, 'err');
      return false;
    }
    S.records.push(newRecord(type, date));
    return true;
  }
  function removeOnDate(date, type) {
    for (let i = S.records.length - 1; i >= 0; i--) if (S.records[i].date === date && S.records[i].type === type) { S.records.splice(i, 1); return; }
  }

  function parseDates(text) {
    const out = [];
    const bad = [];
    const sy = +S.cfg.year;
    for (const raw of text.split(/\r?\n|,|;/)) {
      const line = raw.trim();
      if (!line) continue;
      let y, m, d, mm;
      if ((mm = /(\d{4})\s*[.\-/년]\s*(\d{1,2})\s*[.\-/월]\s*(\d{1,2})/.exec(line))) [y, m, d] = [+mm[1], +mm[2], +mm[3]];
      else if ((mm = /(?<!\d)(\d{4})(\d{2})(\d{2})(?!\d)/.exec(line))) [y, m, d] = [+mm[1], +mm[2], +mm[3]];
      else if ((mm = /(?<!\d)(\d{1,2})\s*[.\-/월]\s*(\d{1,2})/.exec(line))) { m = +mm[1]; d = +mm[2]; y = m >= 3 ? sy : sy + 1; }
      else { bad.push(line); continue; }
      const dt = new Date(y, m - 1, d);
      if (dt.getMonth() !== m - 1 || dt.getDate() !== d) { bad.push(line); continue; }
      const type = /학부모|부모|보호자/.test(line) ? PAR : /개인|학생/.test(line) ? IND : null;
      const nm = /[x×*]\s*(\d+)|(\d+)\s*건/.exec(line.replace(/\d{4}\s*[.\-/년]\s*\d{1,2}\s*[.\-/월]\s*\d{1,2}|\d{8}/, ''));
      const n = nm ? Math.min(50, +(nm[1] || nm[2])) : 1;
      for (let k = 0; k < n; k++) out.push({ date: iso(dt), type });
    }
    return { out, bad };
  }

  async function openPaste() {
    window.__pasteCache = '';
    const ok = await confirmBox('날짜 목록 붙여넣기', `
      <p class="hint" style="margin:0 0 8px">한 줄에 하나씩 붙여넣으세요. 줄에 '학부모'가 있으면 학부모상담, 없으면 현재 선택한 유형(<b>${S.mode === 'close' ? '재량휴업일' : S.mode}</b>)으로 추가됩니다. '2건'처럼 쓰면 여러 건이 추가됩니다.</p>
      <textarea class="input" id="pasteText" rows="8" placeholder="2026-09-02&#10;2026.9.2 학부모&#10;20260903&#10;9/4 2건"></textarea>`, '추가하기');
    if (!ok) return;
    const { out, bad } = parseDates(document.getElementById('pasteText')?.value || window.__pasteCache || '');
    let added = 0, skipped = 0, outside = 0;
    for (const it of out) {
      if (it.date < S.cfg.start || it.date > S.cfg.end) { outside++; continue; }
      if (S.mode === 'close' && !it.type) { S.closures.add(it.date); added++; continue; }
      if (addOnDate(it.date, it.type || (S.mode === 'close' ? IND : S.mode), true)) added++; else skipped++;
    }
    renderCalendar();
    const parts = [`${added}건 추가`];
    if (skipped) parts.push(`건수 초과 ${skipped}건 제외`);
    if (outside) parts.push(`기간 밖 ${outside}건 제외`);
    if (bad.length) parts.push(`인식 못 한 줄 ${bad.length}개`);
    toast(parts.join(' · '), bad.length || skipped || outside ? 'err' : 'ok');
  }

  // ======================= STEP 3 =======================
  const subOpts = (type) => X.subOptions(S.an, type);
  const mediaOpts = () => X.optionsFor(S.an, '상담매체구분') || X.DEFAULT_LISTS['상담매체구분'];
  const genderOpts = () => X.optionsFor(S.an, '성별') || X.DEFAULT_LISTS['성별'];

  function usedKeys(exceptId) {
    const s = new Set();
    for (const r of S.records) if (r.id !== exceptId && r.pairKey) s.add(r.pairKey);
    return s;
  }
  const recSemester = (r) => (S.cfg.semester === 'auto' ? window.Phrases.semesterOf(r.date) : +S.cfg.semester);
  const unedited = (r) => r.title === r.genTitle && r.content === r.genContent;
  const topicsOf = (r) => (r.sub ? window.Phrases.topics(S.cfg.grade, r.type, recSemester(r), r.sub) : []);

  /** 선생님이 고른 상담구분·세부 주제와 메모로 기본 문구 채우기
   *  - 메모가 있으면 상담내용은 메모를 그대로 문장으로 다듬어 사용(없는 사실을 만들지 않음)
   *  - 자동 문구가 없는 상담구분(민감 사안 등)은 메모나 직접 작성·AI로 채움 */
  function applyPhrase(r) {
    r.sem = recSemester(r);
    if (!r.sub) return false;
    const memoContent = window.Phrases.memoToContent(r.memo);
    const g = window.Phrases.generate(S.cfg.grade, r.type, { e: r.sub, topic: r.topic, positive: S.positive, semester: r.sem, avoid: usedKeys(r.id) });
    if (!g && !memoContent) { r.title = r.genTitle = ''; r.content = r.genContent = ''; r.pairKey = ''; return false; }
    // 메모가 있으면 제목도 메모와 어긋나지 않게 고른 주제(없으면 상담구분)로
    r.title = r.genTitle = memoContent || !g ? `${r.topic || r.sub} 상담` : g.title;
    r.content = r.genContent = memoContent || g.content;
    r.pairKey = g && !memoContent ? g.pairKey : '';
    r.genTopic = g ? g.topic : '';
    r.source = 'template';
    return true;
  }
  function sortRecords() {
    S.records.sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : a.type === b.type ? a.id - b.id : a.type === IND ? -1 : 1));
  }
  function prepareRecords() {
    const c = S.cfg;
    for (const r of S.records) {
      if (!r.fresh) continue;
      r.fresh = false;
      r.media = r.type === IND ? c.mediaInd : c.mediaPar;
      r.gender = c.genderMode === 'each' ? '' : c.genderMode;
      r.minutes = c.timeMode === 'type' ? +(r.type === IND ? c.minInd : c.minPar) : '';
      r.people = c.people;
      // 상담 내용은 선생님이 상담구분·주제·메모를 고른 뒤에 채움 (임의 생성하지 않음)
      r.sub = ''; r.topic = ''; r.memo = ''; r.title = r.genTitle = ''; r.content = r.genContent = ''; r.source = '';
      r.sem = recSemester(r);
    }
    if (!S.sortedOnce) { sortRecords(); S.sortedOnce = true; }
  }

  function stats() {
    const st = { all: 0, ind: 0, par: 0, male: 0, female: 0, mixed: 0, noG: 0, minutes: 0, months: {}, unconfirmed: 0 };
    for (const r of S.records) {
      st.all++; r.type === IND ? st.ind++ : st.par++;
      if (r.gender === '남') st.male++; else if (r.gender === '여') st.female++; else if (r.gender) st.mixed++; else st.noG++;
      st.minutes += +r.minutes || 0;
      const mk = r.date ? +r.date.slice(5, 7) + '월' : '-';
      st.months[mk] = (st.months[mk] || 0) + 1;
      if (!r.confirmed) st.unconfirmed++;
    }
    return st;
  }
  const hm = (min) => { min = +min || 0; return `${Math.floor(min / 60)}시간 ${min % 60}분`; };

  function renderStep3() {
    $('#step3').innerHTML = `
      <div class="step-head"><div><h1>상담 기록 작성</h1><p>실제 상담에 맞게 <b>상담구분 → 주제</b>를 고르세요. <b>메모</b>를 적으면 그 내용으로 기록되고, AI로 문장을 다듬을 수도 있어요.</p></div>
        <div style="display:flex;gap:8px;flex-wrap:wrap;align-items:center">
          <label class="switch"><input type="checkbox" id="posFirst" ${S.positive ? 'checked' : ''}> 긍정적 문구 우선</label>
          <button class="btn" id="regenAll">${I.refresh} 기본 문구 다시 만들기</button>
          <button class="btn primary" data-confirm-all>${I.ok} 전체 확인</button>
        </div></div>
      <div class="stats" id="statsArea"></div>
      <div class="toolbar">
        <div class="seg" id="filterSeg">${[['all', '전체'], [IND, '개인상담'], [PAR, '학부모상담'], ['todo', '미확인']].map(([k, l]) => `<button type="button" data-filter="${k}" class="${S.filter === k ? 'on' : ''}">${l}</button>`).join('')}</div>
        <span class="sep"></span>
        <button class="btn sm" id="addRow">${I.plus} 기록 추가</button>
        <button class="btn sm" id="sortRows">날짜순 정렬</button>
        <button class="btn sm" id="confirmAll">${I.ok} 전체 확인 완료</button>
        <button class="btn sm" id="unconfirmAll">확인 해제</button>
      </div>
      <div class="bulk" id="bulkArea"></div>
      <details class="card ai-card" id="aiArea" ${S.aiOpen ? 'open' : ''}></details>
      <div class="table-wrap"><table class="rec"><thead><tr>
        <th style="width:34px"><input type="checkbox" id="selAll" aria-label="모두 선택"></th><th>번호</th><th style="width:150px">상담일자</th><th style="width:120px">중분류</th><th style="width:150px">상담구분</th>
        <th style="width:150px">세부 주제</th><th style="min-width:220px">상담 메모 <span class="hint" style="font-weight:500">(선택)</span></th><th style="width:82px">성별</th><th style="min-width:180px">상담제목</th><th style="min-width:300px">상담내용</th><th style="width:108px">상담시간(분)</th><th style="width:120px">상담매체</th><th style="width:64px"><label class="confirm-box">전체<input type="checkbox" id="confirmHead" aria-label="목록 전체 확인"></label></th><th style="width:70px"></th>
      </tr></thead><tbody id="recBody"></tbody></table></div>
      <div class="footer-nav"><button class="btn lg" data-go="2">${I.left} 이전</button><span class="msg" id="s3msg"></span><button class="btn primary lg" id="toStep4">검증하고 저장하기 ${I.right}</button></div>`;
    renderBulk();
    renderAi();
    renderRows();
    renderStats();
  }

  function renderBulk() {
    const sel = S.selected.size;
    const subSel = (id, type) => `<select class="input" id="${id}" aria-label="${type} 상담구분"><option value="">상담구분</option>${subOpts(type).map((o) => `<option>${esc(o)}</option>`).join('')}</select>`;
    $('#bulkArea').innerHTML = `
      <span>적용 대상: <span class="target">${sel ? `선택한 ${sel}건` : '현재 목록 전체'}</span> <span class="hint">(확인된 행 제외)</span></span>
      <div class="grp"><span>상담구분</span>${subSel('bulkSubInd', IND)}<span class="badge ind">개인</span>${subSel('bulkSubPar', PAR)}<span class="badge par">학부모</span><button class="btn xs" id="bulkSubBtn">적용</button></div>
      <div class="grp"><span>성별</span>${genderOpts().map((g) => `<button class="btn xs" data-bulk-gender="${esc(g)}">${esc(g)}</button>`).join('')}<button class="btn xs" data-bulk-gender="">비우기</button></div>
      <div class="grp"><span>시간</span><input class="input" type="number" min="1" max="600" id="bulkMin" style="width:80px" placeholder="분"><button class="btn xs" id="bulkMinBtn">적용</button></div>
      <div class="grp"><span>매체</span><select class="input" id="bulkMediaInd" aria-label="개인상담 매체">${mediaOpts().map((o) => `<option ${o === S.cfg.mediaInd ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select><span class="badge ind">개인</span>
        <select class="input" id="bulkMediaPar" aria-label="학부모상담 매체">${mediaOpts().map((o) => `<option ${o === S.cfg.mediaPar ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select><span class="badge par">학부모</span><button class="btn xs" id="bulkMediaBtn">유형별 적용</button></div>`;
  }

  function visibleRecords() {
    return S.records.filter((r) => S.filter === 'all' || (S.filter === 'todo' ? !r.confirmed : r.type === S.filter));
  }

  function rowHtml(r, idx) {
    const lock = r.confirmed ? 'disabled' : '';
    const subs = subOpts(r.type);
    const topics = topicsOf(r);
    const mOpts = mediaOpts();
    const xl = S.an ? S.an.dataStart + idx : idx + 2;
    const edited = (r.title !== r.genTitle) !== (r.content !== r.genContent);
    const inPeriod = r.date >= S.cfg.start && r.date <= S.cfg.end;
    return `<tr data-id="${r.id}" class="${r.type === IND ? 'ind' : 'par'} ${r.confirmed ? 'locked' : 'unconfirmed'}">
      <td><input type="checkbox" data-sel ${S.selected.has(r.id) ? 'checked' : ''} aria-label="${idx + 1}번 선택"></td>
      <td class="num">${idx + 1}<div class="xlrow">엑셀 ${xl}행</div></td>
      <td><input class="input" type="date" data-f="date" value="${r.date}" ${lock}><div class="xlrow">${ymd(r.date)} · ${r.date ? recSemester(r) + '학기' : ''}${r.date && dayInfo(r.date).off ? ' · <span style="color:var(--red)">휴일</span>' : ''}${!inPeriod ? ' · <span style="color:var(--red)">기간 밖</span>' : ''}</div></td>
      <td><select class="input" data-f="type" ${lock}><option ${r.type === IND ? 'selected' : ''}>${IND}</option><option ${r.type === PAR ? 'selected' : ''}>${PAR}</option></select></td>
      <td><select class="input" data-f="sub" ${lock} style="${r.sub ? '' : 'border-color:var(--amber)'}"><option value="">선택</option>${subs.map((o) => `<option ${o === r.sub ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select></td>
      <td><select class="input" data-f="topic" ${lock || (!r.sub ? 'disabled' : '')}>${!r.sub ? '<option value="">구분 먼저</option>'
        : topics.length ? `<option value="">아무 주제나</option>${topics.map((t) => `<option ${t === r.topic ? 'selected' : ''}>${esc(t)}</option>`).join('')}`
        : '<option value="">메모·직접 작성</option>'}</select></td>
      <td><textarea class="input" data-f="memo" rows="2" ${lock} placeholder="${idx === 0 ? '예) 수학 서술형 어려움, 풀이 과정 쓰기 연습 안내' : '실제 상담 내용 메모'}">${esc(r.memo || '')}</textarea></td>
      <td><select class="input" data-f="gender" ${lock} style="${r.gender ? '' : 'border-color:var(--amber)'}"><option value="">선택</option>${genderOpts().map((o) => `<option ${o === r.gender ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select></td>
      <td><input class="input" data-f="title" value="${esc(r.title)}" ${lock} placeholder="${r.sub ? '직접 입력' : ''}">${r.source === 'ai' ? '<div class="edited-mark" style="color:var(--blue)">AI 문구</div>' : edited ? '<div class="edited-mark">제목·내용 중 하나만 수정됨</div>' : ''}</td>
      <td><textarea class="input" data-f="content" rows="2" ${lock} placeholder="${r.sub ? '직접 입력하거나 메모·AI로 채우기' : '상담구분을 먼저 골라 주세요'}">${esc(r.content)}</textarea></td>
      <td><div class="time-cell"><input class="input" type="number" min="1" max="600" data-f="minutes" value="${r.minutes}" ${lock} style="${r.minutes ? '' : 'border-color:var(--amber)'}"><span class="conv">${r.minutes ? `${Math.floor(r.minutes / 60)}시 ${r.minutes % 60}분` : '입력 필요'}</span></div></td>
      <td><select class="input" data-f="media" ${lock}>${mOpts.map((o) => `<option ${o === r.media ? 'selected' : ''}>${esc(o)}</option>`).join('')}</select></td>
      <td><label class="confirm-box"><input type="checkbox" data-f="confirmed" ${r.confirmed ? 'checked' : ''}>${r.confirmed ? '확인' : '미확인'}</label></td>
      <td><div class="row-actions"><button class="icon-btn" data-regen title="이 행 기본 문구 다시 만들기" ${lock}>${I.refresh}</button><button class="icon-btn" data-ai-row title="이 행만 AI 요청문 복사" ${lock}>${I.ai}</button><button class="icon-btn danger" data-del title="이 기록 삭제" ${lock}>${I.trash}</button></div></td>
    </tr>`;
  }

  // ---------- AI로 문구 다듬기 (API 키 없이: 요청문 복사 → AI 사이트에 붙여넣기 → 답 붙여넣기) ----------
  const AI_SITES = { chatgpt: ['ChatGPT', 'https://chatgpt.com/'], claude: ['Claude', 'https://claude.ai/new'], gemini: ['Gemini', 'https://gemini.google.com/app'] };
  function aiTargets() {
    const base = S.selected.size ? S.records.filter((r) => S.selected.has(r.id)) : S.records;
    return base.filter((r) => !r.confirmed);
  }
  function renderAi() {
    const n = aiTargets().length;
    const noSub = aiTargets().filter((r) => !r.sub).length;
    const keep = $('#aiResult')?.value || '';
    $('#aiArea').innerHTML = `
      <summary><span class="ai-title">${I.ai} AI로 문구 다듬기</span> <span class="badge">선택 사항</span> <span class="hint">기본 문구가 식상할 때, ChatGPT·Claude·Gemini로 한 번에 다듬어요</span></summary>
      <ol class="ai-steps">
        <li><b>요청문 복사</b> — 대상: <b>${S.selected.size ? `선택한 기록 ${n}건` : `확인 안 한 기록 ${n}건`}</b>${noSub ? ` <span style="color:var(--amber)">(상담구분 미선택 ${noSub}건 포함)</span>` : ''}
          <div class="ai-btns">${Object.entries(AI_SITES).map(([k, [name]]) => `<button class="btn sm ai-${k}" data-ai="${k}">${I.copy} 복사 + ${name} 열기</button>`).join('')}<button class="btn sm" data-ai="copy">요청문만 복사</button></div></li>
        <li><b>AI 사이트에 붙여넣기</b> (Ctrl+V → Enter)</li>
        <li><b>AI 답을 아래에 붙여넣고 [결과 적용]</b>
          <textarea class="input" id="aiResult" rows="4" placeholder="AI가 준 답을 그대로 붙여넣으세요.&#10;예) 3 | 수학 학습 상담 | 수학 서술형 문제에서 풀이 과정을 쓰는 방법을 함께 연습하고 안내함."></textarea>
          <div class="ai-btns"><button class="btn primary sm" id="aiApply">${I.ok} 결과 적용</button><span class="hint">확인한 행은 바뀌지 않아요.</span></div></li>
      </ol>
      <p class="hint">🔒 이 앱은 아무것도 전송하지 않아요. 요청문은 선생님이 직접 AI 사이트에 붙여넣는 것이니, <b>메모에 학생·학부모 이름 등 개인정보는 쓰지 마세요.</b></p>`;
    $('#aiResult').value = keep;
  }
  document.addEventListener('toggle', (e) => { if (e.target.id === 'aiArea') S.aiOpen = e.target.open; }, true);
  function buildPrompt(list) {
    const grade = S.cfg.grade;
    const lines = list.map((r) => {
      const no = S.records.indexOf(r) + 1;
      const cat = [r.sub || '(미선택)', r.topic].filter(Boolean).join(' > ');
      return `${no} | ${r.date} (${recSemester(r)}학기) | ${r.type} | ${cat} | 메모: ${String(r.memo || '').replace(/[\r\n|]+/g, ' ').trim() || '(없음)'}`;
    });
    return `당신은 초등학교 ${grade}학년 담임교사의 나이스(NEIS) 상담 기록 작성을 돕는 도우미입니다.
아래 상담 기록마다 '상담제목'과 '상담내용'을 써 주세요.

[작성 규칙]
- 교사 메모에 적힌 실제 상담 내용만 바탕으로 쓰고, 메모에 없는 사실(사건, 진단, 가정 사정 등)은 절대 지어내지 마세요.
- 메모가 '(없음)'이면 상담구분과 주제에 맞는 일반적이고 무난한 표현으로 쓰세요.
- 상담제목: 15자 이내의 간결한 명사형
- 상담내용: 1~2문장, 줄바꿈 없이 한 줄, '~에 대해 상담함.', '~을 안내함.', '~하도록 격려함.', '~을 공유함.' 같은 형태로 끝내기
- 객관적이고 교사다운 표현을 쓰고, 지나치게 부정적이거나 자극적인 표현은 피하기
- 학생·학부모 이름 등 개인정보는 쓰지 않기
- ${grade}학년 학생 수준과 해당 학기에 어울리게 쓰기

[출력 형식]
설명이나 인사 없이, 기록마다 아래 형식으로 한 줄씩만 출력하세요. 번호는 그대로 유지하세요.
번호 | 상담제목 | 상담내용

[상담 기록]
번호 | 날짜 | 중분류 | 상담구분 > 주제 | 메모
${lines.join('\n')}`;
  }
  function parseAiResult(text) {
    const out = [];
    for (let line of String(text || '').split(/\r?\n/)) {
      line = line.replace(/[｜]/g, '|').replace(/^\s*[-*]\s+/, '').trim().replace(/^\|/, '').replace(/\|$/, '').trim();
      if (!line.includes('|')) continue;
      const parts = line.split('|').map((s) => s.replace(/\*\*/g, '').trim());
      const no = parseInt(parts[0], 10);
      if (!(no >= 1) || parts.length < 3) continue;
      const title = parts[1], content = parts.slice(2).join(' ').replace(/\s{2,}/g, ' ').trim();
      if (!title || !content || /^-+$/.test(title)) continue;
      out.push({ no, title, content });
    }
    return out;
  }

  function renderRows() {
    const list = visibleRecords();
    const indexOf = new Map(S.records.map((r, i) => [r.id, i]));
    $('#recBody').innerHTML = list.length ? list.map((r) => rowHtml(r, indexOf.get(r.id))).join('') : `<tr><td colspan="14" class="empty">표시할 기록이 없습니다.</td></tr>`;
    const sa = $('#selAll');
    if (sa) sa.checked = list.length > 0 && list.every((r) => S.selected.has(r.id));
    const ch = $('#confirmHead');
    if (ch) ch.checked = list.length > 0 && list.every((r) => r.confirmed);
    if ($('#aiArea') && $('#aiArea').innerHTML) renderAi();
  }
  function rerenderRow(r) {
    const tr = document.querySelector(`#recBody tr[data-id="${r.id}"]`);
    if (!tr) return;
    const idx = S.records.indexOf(r);
    tr.outerHTML = rowHtml(r, idx);
    if ($('#aiArea')) renderAi();
  }

  function renderStats() {
    const st = stats(), t = target();
    const months = Object.entries(st.months).sort((a, b) => (parseInt(a[0]) + (parseInt(a[0]) < 3 ? 12 : 0)) - (parseInt(b[0]) + (parseInt(b[0]) < 3 ? 12 : 0)));
    $('#statsArea').innerHTML = `
      <div class="stat"><div class="k">전체</div><div class="v">${st.all}<small> / ${t.all}건</small></div></div>
      <div class="stat"><div class="k">개인상담</div><div class="v" style="color:var(--blue)">${st.ind}<small> / ${t.ind}건</small></div></div>
      <div class="stat"><div class="k">학부모상담</div><div class="v" style="color:var(--green)">${st.par}<small> / ${t.par}건</small></div></div>
      <div class="stat"><div class="k">성별</div><div class="v" style="font-size:15px">남 ${st.male} · 여 ${st.female}${st.mixed ? ` · 혼성 ${st.mixed}` : ''}</div><div class="s">${st.noG ? `<span style="color:var(--amber)">미입력 ${st.noG}건</span>` : '모두 입력됨'}</div></div>
      <div class="stat"><div class="k">총 상담시간</div><div class="v" style="font-size:16px">${hm(st.minutes)}</div></div>
      <div class="stat"><div class="k">확인</div><div class="v">${st.all - st.unconfirmed}<small> / ${st.all}건</small></div><div class="s">${st.unconfirmed ? `<span style="color:var(--amber)">미확인 ${st.unconfirmed}건</span>` : '모두 확인됨'}</div></div>
      <div class="stat" style="grid-column:1/-1"><div class="k">월별 건수</div><div class="s" style="font-size:13px">${months.map(([k, v]) => `<span class="badge" style="margin:2px 4px 0 0">${k} ${v}건</span>`).join('') || '-'}</div></div>`;
    const msg = $('#s3msg');
    if (msg) msg.textContent = st.unconfirmed ? `미확인 ${st.unconfirmed}건 — 확인 후 저장할 수 있어요.` : '모든 기록을 확인했습니다.';
  }

  function bulkTargets() {
    const base = S.selected.size ? S.records.filter((r) => S.selected.has(r.id)) : visibleRecords();
    return base.filter((r) => !r.confirmed);
  }

  // ======================= 검증 · 행 데이터 =======================
  function gradeValue() {
    const list = X.optionsFor(S.an, '학년');
    const v = `${S.cfg.grade}학년`;
    return !list || list.includes(v) ? v : String(S.cfg.grade);
  }
  function toRow(r) {
    const min = +r.minutes || 0;
    const clean = (s) => String(s ?? '').replace(/[\r\n\t]+/g, ' ').replace(/\s{2,}/g, ' ').trim();
    return {
      상담분류: '일반상담', Wee클래스: '일반', 대분류: '상담', 중분류: r.type, 상담구분: r.sub,
      상담인원: String(r.people || 1), 학년도: String(S.cfg.year), 상담일자: ymd(r.date), 학년: gradeValue(), 성별: r.gender,
      상담제목: clean(r.title), 상담내용: clean(r.content), '상담시간(시)': String(Math.floor(min / 60)), '상담시간(분)': String(min % 60),
      상담사소속: '교사', 상담매체구분: r.media,
    };
  }

  function validate() {
    const errs = [], warns = [], infos = [];
    const t = target(), c = counts(), an = S.an;
    const start = an ? an.dataStart : 2;
    if (c.all !== t.all) errs.push({ msg: `상담 기록이 ${c.all}건입니다. 설정한 전체 건수는 ${t.all}건입니다.`, fix: '3단계에서 기록을 추가·삭제하거나 1단계 건수를 고쳐 주세요.' });
    if (c.ind !== t.ind) errs.push({ msg: `개인상담이 ${c.ind}건입니다(설정 ${t.ind}건).`, fix: '상담 유형 또는 건수를 맞춰 주세요.' });
    if (c.par !== t.par) errs.push({ msg: `학부모상담이 ${c.par}건입니다(설정 ${t.par}건).`, fix: '상담 유형 또는 건수를 맞춰 주세요.' });
    if (an && c.all > an.capacity) warns.push({ msg: `상담 ${c.all}건이 원본 입력 가능 행(${an.capacity}행)을 넘습니다.`, fix: `파일 ${Math.ceil(c.all / an.capacity)}개로 나누어 저장합니다. 안내 문구와 기존 구조는 덮어쓰지 않습니다.` });

    const lists = {};
    for (const f of ['상담분류', 'Wee클래스', '대분류', '학년', '성별', '상담사소속', '상담매체구분']) lists[f] = X.optionsFor(an, f);
    const dupDates = {};
    S.records.forEach((r, i) => {
      const row = toRow(r);
      const at = `엑셀 ${start + i}행`;
      for (const f of X.FIELDS) if (row[f] === '' || row[f] == null) {
        const fixMap = { 성별: '성별을 선택해 주세요.', 상담제목: '상담제목을 입력해 주세요.', 상담내용: '상담내용을 입력해 주세요.', 상담일자: '상담일자를 선택해 주세요.', 상담구분: '상담구분을 선택해 주세요.' };
        errs.push({ msg: `${at}: '${f}'이(가) 비어 있습니다.`, fix: fixMap[f] || '값을 입력해 주세요.' });
      }
      const subs = subOpts(r.type);
      if (r.sub && !subs.includes(r.sub)) {
        const sug = r.type === PAR ? (['학업', '진로'].includes(r.sub) ? '학습' : ['대인관계', '성격', '가정 및 가족관계'].includes(r.sub) ? '학생관련상담' : '기타') : '기타';
        errs.push({ msg: `${at}: ${r.type}의 하위 분류에 '${r.sub}'이(가) 입력되었습니다.`, fix: `'${subs.includes(sug) ? sug : subs[0]}'(으)로 변경해 주세요. (${r.type} 허용: ${subs.join(', ')})` });
      }
      if (!/^\d{8}$/.test(row.상담일자) || isNaN(parseIso(r.date || '0-0-0'))) errs.push({ msg: `${at}: 상담일자 형식이 YYYYMMDD가 아닙니다.`, fix: '날짜를 다시 선택해 주세요.' });
      else {
        if (r.date < S.cfg.start || r.date > S.cfg.end) warns.push({ msg: `${at}: 상담일자 ${row.상담일자}이(가) 상담기간 밖입니다.`, fix: '실제 상담일이 맞는지 확인해 주세요.' });
        const inf = dayInfo(r.date);
        if (inf.off) warns.push({ msg: `${at}: ${row.상담일자}은(는) ${inf.closed ? '재량휴업일' : inf.hol || '주말'}입니다.`, fix: '실제 상담한 날이 맞는지 확인해 주세요.' });
        if (String(+S.cfg.year) !== row.학년도 || (r.date < `${S.cfg.year}-03-01` || r.date > `${+S.cfg.year + 1}-02-29`)) warns.push({ msg: `${at}: 상담일자 ${row.상담일자}이(가) ${S.cfg.year}학년도(3월~다음 해 2월) 밖입니다.`, fix: '학년도 또는 날짜를 확인해 주세요.' });
        dupDates[row.상담일자] = (dupDates[row.상담일자] || 0) + 1;
      }
      const min = +r.minutes;
      if (!(min >= 1) || !Number.isInteger(min)) errs.push({ msg: `${at}: 상담시간이 올바르지 않습니다.`, fix: '1 이상의 분 단위 정수로 입력해 주세요.' });
      else if (+row['상담시간(분)'] >= 60 || Math.floor(min / 60) * 60 + (+row['상담시간(분)']) !== min) errs.push({ msg: `${at}: 상담시간 환산 오류`, fix: '상담시간을 다시 입력해 주세요.' });
      for (const f of Object.keys(lists)) if (lists[f] && row[f] && !lists[f].includes(row[f])) errs.push({ msg: `${at}: '${f}' 값 '${row[f]}'이(가) 원본 양식 목록에 없습니다.`, fix: `허용 값: ${lists[f].join(', ')}` });
      if (an) for (const [f, dep] of Object.entries(an.depends)) {
        if (f === '상담구분') continue; // 위에서 상세 안내
        const allowed = an.named[row[dep]];
        if (allowed && !allowed.includes(row[f])) errs.push({ msg: `${at}: '${dep}'이(가) '${row[dep]}'일 때 '${f}'에 '${row[f]}'은(는) 입력할 수 없습니다.`, fix: `허용 값: ${allowed.join(', ')}` });
      }
      if ((r.title !== r.genTitle) !== (r.content !== r.genContent)) warns.push({ msg: `${at}: 상담제목과 상담내용 중 하나만 수정되었습니다.`, fix: '제목과 내용이 서로 맞는지 확인해 주세요.' });
      if (/\n/.test(r.content || '') || /\n/.test(r.title || '')) infos.push({ msg: `${at}: 줄바꿈은 공백으로 바뀌어 저장됩니다.` });
      if (!r.confirmed) errs.push({ msg: `${at}: 실제 상담 기록과 일치하는지 아직 확인하지 않았습니다.`, fix: '3단계에서 내용을 확인하고 [확인]에 체크해 주세요.', confirm: true });
    });
    const dups = Object.entries(dupDates).filter(([, n]) => n > 1);
    if (dups.length) infos.push({ msg: `같은 날짜 기록 ${dups.length}일(${dups.reduce((s, [, n]) => s + n, 0)}건)을 삭제하지 않고 그대로 유지했습니다.` });
    return { errs, warns, infos };
  }

  // ======================= STEP 4 =======================
  function renderStep4() {
    const v = validate();
    const confirmErrs = v.errs.filter((e) => e.confirm);
    const otherErrs = v.errs.filter((e) => !e.confirm);
    const ok = v.errs.length === 0;
    const n = S.records.length;
    const an = S.an;
    const parts = an ? Math.max(1, Math.ceil(n / an.capacity)) : 0;
    const errList = [...otherErrs.slice(0, 50), ...(confirmErrs.length ? [{ msg: `미확인 기록 ${confirmErrs.length}건 (${confirmErrs.slice(0, 5).map((e) => e.msg.split(':')[0]).join(', ')}${confirmErrs.length > 5 ? ' …' : ''})`, fix: confirmErrs[0].fix }] : [])];
    $('#step4').innerHTML = `
      <div class="step-head"><div><h1>검증 · 파일 저장 · 열별 복사</h1><p>오류가 없으면 원본 양식에 자동 입력된 파일을 받을 수 있습니다.</p></div></div>
      <div class="verdict ${ok ? 'ok' : 'err'}">${ok ? I.ok : I.warn}<div><div class="t">${ok ? `검증 통과 — ${n}건 모두 정상입니다` : `오류 ${otherErrs.length + confirmErrs.length}건 — 수정이 필요합니다`}</div>
        <div class="s">${ok ? '경고 항목이 있다면 한 번 더 확인해 주세요.' : '아래 오류를 해결해야 파일을 저장할 수 있습니다.'}</div></div>
        ${ok ? '' : `<button class="btn sm" data-go="3" style="margin-left:auto">${I.left} 기록 고치러 가기</button>`}</div>
      <div class="grid2">
        <div class="card"><h2>검증 결과 <span class="badge ${ok ? 'ok' : 'err'}">${ok ? '통과' : '오류'}</span></h2>
          <div class="check-list">
            ${errList.map((e) => `<div class="check err"><span class="ic" style="color:var(--red)">${I.x}</span><div>${esc(e.msg)}<div class="fix">→ ${esc(e.fix)}</div></div></div>`).join('')}
            ${otherErrs.length > 50 ? `<div class="check err">… 외 ${otherErrs.length - 50}건</div>` : ''}
            ${v.warns.slice(0, 30).map((e) => `<div class="check warn"><span class="ic" style="color:var(--amber)">${I.warn}</span><div>${esc(e.msg)}<div class="fix">→ ${esc(e.fix)}</div></div></div>`).join('')}
            ${v.infos.map((e) => `<div class="check"><span class="ic" style="color:var(--blue)">${I.info}</span><div>${esc(e.msg)}</div></div>`).join('')}
            ${['상담 건수 일치', '필수 데이터', '중분류·상담구분 관계', '날짜 YYYYMMDD', '상담시간 시·분 환산', '원본 콤보박스 목록 값'].map((l) => `<div class="check ok"><span class="ic" style="color:var(--green)">${I.ok}</span><div>${l} 검사 ${v.errs.some((e) => !e.confirm) ? '실행됨' : '통과'}</div></div>`).join('')}
          </div>
        </div>
        <div class="card"><h2>원본 양식에 입력해 저장</h2>
          ${an ? `
            <div class="file-chip">${I.file}<div><div class="name">${esc(an.fileName)}</div><div class="hint">${an.dataStart}행부터 ${n}행 입력 · 가능 ${an.capacity.toLocaleString()}행</div></div></div>
            ${parts > 1 ? alertBox('warn', `입력 가능 행을 넘어 <b>${parts}개 파일</b>로 나누어 저장합니다. 각 파일을 나이스에 차례로 올려 주세요.`) : ''}
            <div style="margin-top:14px;display:flex;gap:8px;flex-wrap:wrap"><button class="btn primary lg" id="btnBuild" ${ok ? '' : 'disabled'}>${I.download} 완성 파일 받기${parts > 1 ? ` (${parts}개)` : ''}</button></div>
            <p class="hint">파일명: ${esc(fileName(n, 1, parts))}</p>
            <div id="buildResult">${S.lastBuild ? buildResultHtml(S.lastBuild) : ''}</div>`
            : `${alertBox('info', '원본 양식을 올리지 않았습니다. 1단계에서 나이스 원본(.xlsx)을 올리면 서식·콤보박스를 그대로 둔 채 자동 입력된 파일을 받을 수 있습니다. 지금은 아래 <b>열별 복사</b>를 사용하세요.')}
               <button class="btn" data-go="1" style="margin-top:12px">원본 양식 올리러 가기</button>`}
        </div>
      </div>
      <div class="card" style="margin-top:16px"><h2>열별 복사 <span class="badge" id="copyProg"></span></h2>
        <p class="hint" style="margin-top:-8px">버튼을 누르면 해당 열의 ${n}개 값이 줄바꿈으로 복사됩니다. 엑셀의 ${an ? an.dataStart : 2}행 해당 열 첫 칸을 선택하고 붙여넣으세요.${ok ? '' : ' <b style="color:var(--red)">검증 오류가 남아 있으니 확인 후 사용하세요.</b>'}</p>
        <div class="bar" style="margin:4px 0 14px"><i id="copyBar" style="width:0"></i></div>
        <div class="copy-grid" id="copyGrid"></div>
        <details style="margin-top:14px"><summary class="hint" style="cursor:pointer">입력될 데이터 미리보기</summary><div class="preview-table">${previewTable()}</div></details>
      </div>
      <div class="footer-nav"><button class="btn lg" data-go="3">${I.left} 이전</button><span></span></div>`;
    renderCopyGrid();
  }

  function fileName(n, part, parts) {
    return `${S.cfg.year}학년도_${S.cfg.grade}학년_상담실적_${n}건${parts > 1 ? `_${part}of${parts}` : ''}.xlsx`;
  }
  const letters = () => X.FIELDS.map((f, i) => (S.an ? S.an.colMap[f] : X.numToCol(i + 1)));

  function renderCopyGrid() {
    const L = letters();
    const order = X.FIELDS.map((f, i) => ({ f, l: L[i] })).sort((a, b) => (a.l.length - b.l.length) || (a.l < b.l ? -1 : 1));
    $('#copyGrid').innerHTML = order.map(({ f, l }) => `
      <div class="copy-item ${S.copied.has(f) ? 'done' : ''}"><span class="letter">${l}</span>
        <div class="meta"><b>${esc(f)}</b><span>${S.records.length}개 · 예) ${esc(String(toRowSafe(0)[f] ?? '').slice(0, 14))}</span></div>
        <button class="btn sm" data-copy="${esc(f)}">${I.copy} 복사</button>
        <input type="checkbox" data-copied="${esc(f)}" ${S.copied.has(f) ? 'checked' : ''} aria-label="${esc(f)} 입력 완료"></div>`).join('');
    const pct = Math.round((S.copied.size / 16) * 100);
    $('#copyProg').textContent = `입력 완료 ${S.copied.size}/16`;
    $('#copyBar').style.width = pct + '%';
  }
  const toRowSafe = (i) => (S.records[i] ? toRow(S.records[i]) : {});

  function previewTable() {
    const L = letters();
    const rows = S.records.map(toRow);
    const start = S.an ? S.an.dataStart : 2;
    return `<table><thead><tr><th class="rn"></th>${X.FIELDS.map((f, i) => `<th>${L[i]} ${esc(f)}</th>`).join('')}</tr></thead><tbody>
      ${rows.map((r, i) => `<tr><td class="rn">${start + i}</td>${X.FIELDS.map((f) => `<td>${esc(r[f])}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
  }

  async function copyText(text) {
    try {
      if (navigator.clipboard && window.isSecureContext) { await navigator.clipboard.writeText(text); return true; }
    } catch (e) { /* 아래 대체 방식 */ }
    const ta = document.createElement('textarea');
    ta.value = text; ta.setAttribute('readonly', ''); ta.style.position = 'fixed'; ta.style.opacity = '0';
    document.body.appendChild(ta); ta.select();
    let ok = false;
    try { ok = document.execCommand('copy'); } catch (e) { ok = false; }
    ta.remove();
    return ok;
  }

  async function buildFiles() {
    const v = validate();
    if (v.errs.length) { toast('검증 오류를 먼저 해결해 주세요.', 'err'); return; }
    const an = S.an;
    const rows = S.records.map(toRow);
    const parts = Math.max(1, Math.ceil(rows.length / an.capacity));
    const btn = $('#btnBuild');
    btn.disabled = true; btn.textContent = '파일 만드는 중…';
    const result = { files: [], allOk: true };
    try {
      for (let p = 0; p < parts; p++) {
        const chunk = rows.slice(p * an.capacity, (p + 1) * an.capacity);
        const bytes = await X.fill(an, chunk);
        const checks = await X.verify(an, bytes, chunk);
        const ok = checks.every((c) => c.ok);
        if (!ok) result.allOk = false;
        result.files.push({ name: fileName(rows.length, p + 1, parts), bytes, checks, ok, count: chunk.length });
      }
      S.lastBuild = result;
      $('#buildResult').innerHTML = buildResultHtml(result);
      if (result.allOk) {
        for (const f of result.files) downloadBytes(f.bytes, f.name);
        toast(`${result.files.length}개 파일을 저장했습니다.`, 'ok');
      } else {
        toast('원본 구조 보존 검사에서 문제가 발견되었습니다.', 'err');
      }
    } catch (e) {
      console.error(e);
      $('#buildResult').innerHTML = alertBox('err', '파일을 만들지 못했습니다: ' + esc(e.message) + '<br>아래 열별 복사 방식을 사용해 주세요.');
    } finally {
      btn.disabled = false; btn.innerHTML = `${I.download} 완성 파일 받기${parts > 1 ? ` (${parts}개)` : ''}`;
    }
  }

  function buildResultHtml(res) {
    return res.files.map((f, i) => `
      <div style="margin-top:14px">
        <div style="display:flex;align-items:center;gap:8px;flex-wrap:wrap"><b>${esc(f.name)}</b><span class="badge ${f.ok ? 'ok' : 'err'}">${f.ok ? '원본 구조 보존 확인' : '구조 변경 감지'}</span>
          <button class="btn xs" data-redl="${i}">${I.download} 다시 받기</button></div>
        <div class="check-list" style="margin-top:8px">${f.checks.map((c) => `<div class="check ${c.ok ? 'ok' : 'err'}"><span class="ic" style="color:${c.ok ? 'var(--green)' : 'var(--red)'}">${c.ok ? I.ok : I.x}</span><div>${esc(c.label)}${c.detail ? `<div class="detail">${esc(c.detail)}</div>` : ''}</div></div>`).join('')}</div>
        ${f.ok ? '' : alertBox('err', '원본 구조가 완전히 보존되지 않았을 수 있어 자동 저장하지 않았습니다. 열별 복사를 권장합니다. 그래도 받으려면 [다시 받기]를 누르세요.')}
      </div>`).join('');
  }

  function downloadBytes(bytes, name) {
    const blob = new Blob([bytes], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = name;
    document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 4000);
  }

  // ======================= 이벤트 =======================
  document.addEventListener('click', async (e) => {
    const t = e.target;
    const goBtn = t.closest('[data-go]');
    if (goBtn && !goBtn.disabled) { go(+goBtn.dataset.go); return; }

    if (t.closest('#btnResetAll')) {
      if (await confirmBox('전체 초기화', '<p>입력한 기본 정보, 업로드한 양식, 선택한 날짜와 모든 상담 기록을 지웁니다. 되돌릴 수 없습니다.</p>', '모두 지우기', true)) {
        resetState(); go(1); toast('모든 기록을 지웠습니다.');
      }
      return;
    }

    // STEP 1
    if (S.step === 1) {
      if (t.closest('#drop') || t.closest('#tplChange')) { $('#tplFile').click(); return; }
      if (t.closest('#tplRemove')) { S.an = null; S.lastBuild = null; renderStep1(); toast('원본 양식을 삭제했습니다.'); return; }
      if (t.closest('#toStep2')) {
        const c = counts(), tg = target();
        S.maxStep = Math.max(S.maxStep, 2);
        go(2);
        if (c.ind > tg.ind || c.par > tg.par) toast('선택한 날짜가 설정 건수보다 많습니다. 일부를 빼 주세요.', 'err');
        return;
      }
    }

    // STEP 2
    if (S.step === 2) {
      const mb = t.closest('[data-mode]');
      if (mb) { S.mode = mb.dataset.mode; renderStep2(); return; }
      const mo = t.closest('[data-month]');
      if (mo && mo.dataset.month) { S.view = mo.dataset.month; renderCalendar(); return; }
      const dec = t.closest('[data-dec]');
      if (dec) { e.stopPropagation(); removeOnDate(dec.dataset.date, dec.dataset.dec); renderCalendar(); return; }
      const unc = t.closest('[data-unclose]');
      if (unc) { S.closures.delete(unc.dataset.unclose); renderCalendar(); return; }
      const day = t.closest('.day[data-date]');
      if (day) { clickDay(day.dataset.date); return; }
      if (t.closest('#btnPaste')) { openPaste(); return; }
      if (t.closest('#btnClearDates')) {
        if (S.records.length && await confirmBox('날짜 전체 초기화', `<p>선택한 상담일자 ${S.records.length}건과 그에 딸린 상담 기록을 모두 지웁니다.</p>`, '지우기', true)) {
          S.records = []; S.selected.clear(); S.sortedOnce = false; S.maxStep = 2; renderStepper(); renderCalendar();
        }
        return;
      }
      if (t.closest('#toStep3')) { S.sortedOnce = false; S.maxStep = Math.max(S.maxStep, 3); go(3); return; }
    }

    // STEP 3
    if (S.step === 3) {
      const fb = t.closest('[data-filter]');
      if (fb) { S.filter = fb.dataset.filter; S.selected.clear(); renderStep3(); return; }
      if (t.closest('#regenAll')) {
        let n = 0;
        for (const r of S.records) if (!r.confirmed && r.sub && r.source !== 'ai' && unedited(r) && applyPhrase(r)) n++;
        renderRows();
        toast(n ? `기본 문구 ${n}건을 다시 만들었습니다. (직접 고친 문구·AI 문구·확인한 행은 그대로)` : '다시 만들 기록이 없어요. 상담구분을 먼저 골라 주세요.', n ? '' : 'err');
        return;
      }
      const aiBtn = t.closest('[data-ai]');
      if (aiBtn) {
        const list = aiTargets();
        if (!list.length) { toast('요청할 기록이 없어요. (확인한 행은 제외돼요)', 'err'); return; }
        const ok = await copyText(buildPrompt(list));
        if (!ok) { toast('복사하지 못했어요. 다시 시도해 주세요.', 'err'); return; }
        const site = AI_SITES[aiBtn.dataset.ai];
        if (site) window.open(site[1], '_blank', 'noopener');
        toast(`${list.length}건 요청문을 복사했어요.${site ? ` ${site[0]}에 붙여넣기(Ctrl+V) 해 주세요.` : ''}`, 'ok');
        return;
      }
      if (t.closest('#aiApply')) {
        const items = parseAiResult($('#aiResult').value);
        if (!items.length) { toast("AI 답에서 '번호 | 제목 | 내용' 형식을 찾지 못했어요.", 'err'); return; }
        let n = 0, skipped = 0;
        for (const it of items) {
          const r = S.records[it.no - 1];
          if (!r || r.confirmed) { skipped++; continue; }
          r.title = r.genTitle = it.title; r.content = r.genContent = it.content; r.source = 'ai'; r.pairKey = '';
          n++;
        }
        $('#aiResult').value = '';
        renderRows(); renderStats();
        toast(`${n}건에 AI 문구를 적용했어요.${skipped ? ` (확인한 행·없는 번호 ${skipped}건 제외)` : ''} 내용을 꼭 확인해 주세요.`, n ? 'ok' : 'err');
        return;
      }
      if (t.closest('#bulkSubBtn')) {
        const si = $('#bulkSubInd').value, sp = $('#bulkSubPar').value;
        if (!si && !sp) { toast('적용할 상담구분을 골라 주세요.', 'err'); return; }
        let n = 0;
        for (const r of bulkTargets()) {
          const v = r.type === IND ? si : sp;
          if (!v) continue;
          r.sub = v; r.topic = '';
          if (!r.title && !r.content || (r.source === 'template' && unedited(r))) applyPhrase(r);
          n++;
        }
        renderRows(); renderStats(); toast(`${n}건의 상담구분을 바꾸고 기본 문구를 채웠어요.`); return;
      }
      if (t.closest('#addRow')) {
        const type = S.filter === PAR ? PAR : IND;
        const r = newRecord(type, S.records.at(-1)?.date || S.cfg.start);
        S.records.push(r); prepareRecords(); renderRows(); renderStats();
        toast(`${type} 기록을 추가했습니다. 설정 건수(${target().all})와 맞는지 확인하세요.`); return;
      }
      if (t.closest('#toStep4')) { S.maxStep = 4; go(4); return; }
      if (t.closest('#sortRows')) { sortRecords(); renderRows(); toast('날짜순으로 정렬했습니다.'); return; }
      if (t.closest('#confirmAll, [data-confirm-all]')) {
        const miss = S.records.filter((r) => !r.sub || !r.gender || !r.minutes || !r.title || !r.content).length;
        if (miss && !(await confirmBox('전체 확인 완료', `<p>상담구분·성별·시간·제목·내용이 비어 있는 기록이 ${miss}건 있습니다. 그래도 확인 처리할까요? (검증 단계에서 오류로 표시됩니다)</p>`, '확인 처리'))) return;
        if (!miss && !(await confirmBox('전체 확인 완료', '<p>모든 기록이 실제 상담 내용과 일치하는지 확인하셨나요? 확인된 행은 잠겨서 실수로 바뀌지 않습니다.</p>', '모두 확인'))) return;
        S.records.forEach((r) => (r.confirmed = true)); renderRows(); renderStats(); toast(`${S.records.length}건을 모두 확인 처리했습니다.`, 'ok'); return;
      }
      if (t.closest('#unconfirmAll')) { S.records.forEach((r) => (r.confirmed = false)); renderRows(); renderStats(); return; }
      const bg = t.closest('[data-bulk-gender]');
      if (bg) { const list = bulkTargets(); list.forEach((r) => (r.gender = bg.dataset.bulkGender)); renderRows(); renderStats(); toast(`${list.length}건의 성별을 ${bg.dataset.bulkGender ? `'${bg.dataset.bulkGender}'(으)로 바꿨습니다` : '비웠습니다'}.`); return; }
      if (t.closest('#bulkMinBtn')) {
        const v = +$('#bulkMin').value;
        if (!(v >= 1) || !Number.isInteger(v)) { toast('1 이상의 분 단위 정수를 입력해 주세요.', 'err'); return; }
        const list = bulkTargets(); list.forEach((r) => (r.minutes = v)); renderRows(); renderStats(); toast(`${list.length}건의 상담시간을 ${Math.floor(v / 60)}시 ${v % 60}분으로 바꿨습니다.`); return;
      }
      if (t.closest('#bulkMediaBtn')) {
        const mi = $('#bulkMediaInd').value, mp = $('#bulkMediaPar').value;
        const list = bulkTargets(); list.forEach((r) => (r.media = r.type === IND ? mi : mp));
        S.cfg.mediaInd = mi; S.cfg.mediaPar = mp; renderRows(); toast(`${list.length}건의 상담매체를 바꿨습니다.`); return;
      }
      const tr = t.closest('tr[data-id]');
      if (tr) {
        const r = S.records.find((x) => x.id === +tr.dataset.id);
        if (t.closest('[data-regen]')) {
          if (!r.sub) { toast('상담구분을 먼저 골라 주세요.', 'err'); return; }
          if (!applyPhrase(r)) toast('이 상담구분은 자동 문구가 없어요. 메모를 적거나 직접 쓰거나 AI로 채워 주세요.', 'err');
          rerenderRow(r); return;
        }
        if (t.closest('[data-ai-row]')) {
          const ok = await copyText(buildPrompt([r]));
          toast(ok ? `${S.records.indexOf(r) + 1}번 요청문을 복사했어요. AI 답을 위쪽 'AI로 문구 다듬기' 칸에 붙여넣어 주세요.` : '복사하지 못했어요.', ok ? 'ok' : 'err');
          if (ok) { S.aiOpen = true; $('#aiArea').open = true; }
          return;
        }
        if (t.closest('[data-del]')) {
          if (await confirmBox('기록 삭제', `<p>${fmtDate(r.date)} ${r.type} 기록을 삭제할까요?</p>`, '삭제', true)) {
            S.records.splice(S.records.indexOf(r), 1); S.selected.delete(r.id); renderRows(); renderStats();
          }
          return;
        }
      }
    }

    // STEP 4
    if (S.step === 4) {
      if (t.closest('#btnBuild')) { buildFiles(); return; }
      const rd = t.closest('[data-redl]');
      if (rd && S.lastBuild) { const f = S.lastBuild.files[+rd.dataset.redl]; downloadBytes(f.bytes, f.name); return; }
      const cb = t.closest('[data-copy]');
      if (cb) {
        const f = cb.dataset.copy;
        const vals = S.records.map((r) => String(toRow(r)[f] ?? '').replace(/[\r\n\t"]+/g, ' ').replace(/\s{2,}/g, ' ').trim());
        const ok = await copyText(vals.join('\n'));
        if (ok) { S.copied.add(f); renderCopyGrid(); toast(`${vals.length}개 데이터가 복사되었습니다.`, 'ok'); }
        else toast('복사하지 못했습니다. 미리보기 표에서 직접 복사해 주세요.', 'err');
        return;
      }
    }
  });

  function clickDay(date) {
    if (date < S.cfg.start || date > S.cfg.end) { toast('상담기간 밖의 날짜입니다. 1단계에서 기간을 바꿀 수 있어요.', 'err'); return; }
    const inf = dayInfo(date);
    if (S.mode === 'close') {
      if (S.closures.has(date)) S.closures.delete(date); else S.closures.add(date);
      renderCalendar(); return;
    }
    if (inf.off && !S.allowOff) { toast(`${inf.closed ? '재량휴업일' : inf.hol || '주말'}입니다. 실제 상담했다면 '주말·공휴일·휴업일도 선택'을 켜 주세요.`, 'err'); return; }
    if (addOnDate(date, S.mode)) renderCalendar();
  }

  document.addEventListener('keydown', (e) => {
    if (e.key === 'Escape' && !$('#modal').hidden) { $('#modal').querySelector('[data-a="no"]').click(); return; }
    if ((e.key === 'Enter' || e.key === ' ') && e.target.matches?.('.day[data-date], #drop')) { e.preventDefault(); e.target.click(); }
  });

  document.addEventListener('input', (e) => {
    const t = e.target;
    if (S.step === 1 && t.dataset.cfg) {
      const k = t.dataset.cfg;
      S.cfg[k] = t.type === 'number' ? (t.value === '' ? '' : +t.value) : t.value;
      updateS1Msg();
      return;
    }
    if (t.id === 'pasteText') { window.__pasteCache = t.value; return; }
    if (S.step === 3) {
      const tr = t.closest('tr[data-id]');
      if (!tr || !t.dataset.f) return;
      const r = S.records.find((x) => x.id === +tr.dataset.id);
      const f = t.dataset.f;
      if (f === 'title' || f === 'content' || f === 'memo') { r[f] = t.value; return; }
      if (f === 'minutes') {
        r.minutes = t.value === '' ? '' : Math.max(0, Math.round(+t.value));
        const conv = tr.querySelector('.conv');
        conv.textContent = r.minutes ? `${Math.floor(r.minutes / 60)}시 ${r.minutes % 60}분` : '입력 필요';
        t.style.borderColor = r.minutes ? '' : 'var(--amber)';
        renderStats();
      }
    }
  });

  document.addEventListener('change', (e) => {
    const t = e.target;
    if (t.id === 'tplFile') { loadTemplate(t.files[0]); t.value = ''; return; }
    if (S.step === 1 && t.dataset.cfg) {
      if (['grade'].includes(t.dataset.cfg)) {
        // 학년이 바뀌면 아직 확인하지 않은 기록의 문구를 새 학년 기준으로 다시 생성
        let n = 0;
        S.records.forEach((r) => { if (!r.fresh && !r.confirmed && r.sub && r.source === 'template' && unedited(r) && applyPhrase(r)) n++; });
        if (n) toast(`학년 변경: 확인하지 않은 기본 문구 ${n}건을 다시 만들었습니다.`);
      }
      if (t.dataset.cfg === 'semester') {
        let n = 0;
        S.records.forEach((r) => { if (!r.fresh && !r.confirmed && r.sub && r.source === 'template' && unedited(r) && recSemester(r) !== r.sem && applyPhrase(r)) n++; });
        if (n) toast(`학기 변경: 확인하지 않은 ${n}건의 문구를 새 학기에 맞게 다시 만들었습니다.`);
      }
      if (t.dataset.cfg === 'timeMode' || t.dataset.cfg === 'genderMode') renderStep1();
      if (t.dataset.cfg === 'start' || t.dataset.cfg === 'end') S.view = null;
      return;
    }
    if (t.id === 'allowOff') { S.allowOff = t.checked; renderCalendar(); return; }
    if (t.id === 'posFirst') { S.positive = t.checked; return; }
    if (t.id === 'confirmHead') {
      const list = visibleRecords();
      list.forEach((r) => (r.confirmed = t.checked));
      renderRows(); renderStats();
      toast(t.checked ? `${list.length}건을 확인 처리했습니다.` : `${list.length}건의 확인을 해제했습니다.`, t.checked ? 'ok' : '');
      return;
    }
    if (t.id === 'selAll') { visibleRecords().forEach((r) => (t.checked ? S.selected.add(r.id) : S.selected.delete(r.id))); renderRows(); renderBulk(); renderAi(); return; }
    if (t.dataset.copied) { t.checked ? S.copied.add(t.dataset.copied) : S.copied.delete(t.dataset.copied); renderCopyGrid(); return; }
    if (S.step === 3) {
      const tr = t.closest('tr[data-id]');
      if (!tr) return;
      const r = S.records.find((x) => x.id === +tr.dataset.id);
      if (t.dataset.sel !== undefined) { t.checked ? S.selected.add(r.id) : S.selected.delete(r.id); renderBulk(); renderAi(); return; }
      const f = t.dataset.f;
      if (f === 'confirmed') { r.confirmed = t.checked; S.filter === 'todo' ? renderRows() : rerenderRow(r); renderStats(); return; }
      if (f === 'type') {
        const old = r.type;
        r.type = t.value;
        // 상담구분 자동 연동 + 매체·시간 기본값 전환 + 유형에 맞는 문구 재생성
        if (r.media === (old === IND ? S.cfg.mediaInd : S.cfg.mediaPar)) r.media = r.type === IND ? S.cfg.mediaInd : S.cfg.mediaPar;
        if (S.cfg.timeMode === 'type' && +r.minutes === +(old === IND ? S.cfg.minInd : S.cfg.minPar)) r.minutes = +(r.type === IND ? S.cfg.minInd : S.cfg.minPar);
        // 중분류가 바뀌면 상담구분 목록이 달라지므로 구분·주제를 다시 고르게 함 (메모는 유지)
        r.topic = '';
        if (!subOpts(r.type).includes(r.sub)) r.sub = '';
        if (r.source !== 'ai' && unedited(r)) { if (!r.sub || !applyPhrase(r)) { r.title = r.genTitle = ''; r.content = r.genContent = ''; } }
        rerenderRow(r); renderStats();
        toast(r.sub ? `${r.type}(으)로 바꿨습니다.` : `${r.type}(으)로 바꿨습니다. 상담구분을 다시 골라 주세요.`);
        return;
      }
      const canAuto = () => !r.title && !r.content || (r.source !== 'ai' && unedited(r));
      if (f === 'sub') { r.sub = t.value; r.topic = ''; if (canAuto()) { if (!applyPhrase(r)) { r.title = r.genTitle = ''; r.content = r.genContent = ''; } } rerenderRow(r); return; }
      if (f === 'topic') { r.topic = t.value; if (canAuto() || r.source === 'template') applyPhrase(r); rerenderRow(r); return; }
      if (f === 'memo') { r.memo = t.value; if (r.sub && canAuto()) applyPhrase(r); rerenderRow(r); return; }
      if (f === 'date') {
        const oldSem = r.sem;
        r.date = t.value;
        // 학기가 바뀌고 기본 문구를 고치지 않았다면 새 학기에 맞게 다시 만듦
        if (r.date && r.sub && recSemester(r) !== oldSem && r.source === 'template' && unedited(r) && !r.memo) { applyPhrase(r); toast(`${recSemester(r)}학기 날짜라 기본 문구를 ${recSemester(r)}학기에 맞게 다시 만들었습니다.`); }
        r.sem = recSemester(r);
        rerenderRow(r); renderStats(); return;
      }
      if (f === 'gender' || f === 'media') { r[f] = t.value; if (f === 'gender') { t.style.borderColor = r.gender ? '' : 'var(--amber)'; renderStats(); } return; }
      if (f === 'title' || f === 'content') { rerenderRow(r); return; }
    }
  });

  // 드래그 앤 드롭
  document.addEventListener('dragover', (e) => { if (S.step === 1) { e.preventDefault(); $('#drop')?.classList.add('over'); } });
  document.addEventListener('dragleave', (e) => { if (e.target.id === 'drop') e.target.classList.remove('over'); });
  document.addEventListener('drop', (e) => {
    if (S.step !== 1) return;
    e.preventDefault();
    $('#drop')?.classList.remove('over');
    const f = e.dataTransfer.files[0];
    if (f) loadTemplate(f);
  });

  // 페이지를 닫으면 기록이 사라짐을 알림 (저장하지 않음)
  window.addEventListener('beforeunload', (e) => { if (S.records.length) { e.preventDefault(); e.returnValue = ''; } });

  // 테스트·자동화용 최소 훅 (데이터는 이 탭 메모리에만 존재)
  window.__app = { get state() { return S; }, go, loadTemplateBuffer: async (buf, name) => { S.an = await X.analyze(buf, name); renderStep1(); }, validate, toRow };

  go(1);
})();
