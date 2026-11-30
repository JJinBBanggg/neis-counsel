/* 나이스 상담관리 업로드서식(XLSX) 분석 · 원본 보존 입력 · 결과 검증
 * 원칙: 워크북을 새로 만들지 않고, 원본 ZIP에서 '입력 시트 XML의 sheetData'와 'sharedStrings'만 수정합니다.
 * 나머지 파트(숨김 시트, 이름 정의, 데이터 유효성 검사, 메모, 도형, 서식 등)는 원본 바이트 그대로 복사합니다. */
(function (global) {
  'use strict';

  const FIELDS = ['상담분류', 'Wee클래스', '대분류', '중분류', '상담구분', '상담인원', '학년도', '상담일자', '학년', '성별', '상담제목', '상담내용', '상담시간(시)', '상담시간(분)', '상담사소속', '상담매체구분'];
  const NUMERIC_FIELDS = new Set(['상담인원', '학년도', '상담일자', '상담시간(시)', '상담시간(분)']);

  const DEFAULT_LISTS = {
    상담분류: ['일반상담', '전문상담', '순회상담'],
    Wee클래스: ['일반', 'Wee클래스'],
    대분류: ['상담', '의뢰'],
    중분류: ['학부모상담', '개인상담', '집단상담'],
    학년: ['해당없음', '1학년', '2학년', '3학년', '4학년', '5학년', '6학년', '혼합'],
    성별: ['남', '여', '혼성'],
    상담사소속: ['전문상담교사', '전문상담순회교사', 'Wee카운슬러', '학생상담자원봉사자', '교사', '전문상담사', '사회복지사', '교육복지사', '임상심리사', '그외'],
    상담매체구분: ['면담', '전화상담', '사이버상담'],
  };
  const DEFAULT_SUB = {
    개인상담: ['학업', '진로', '성격', '성', '대인관계', '가정 및 가족관계', '일탈 및 비행', '학교폭력 가해', '학교폭력 피해', '자해 및 자살', '정신건강', '컴퓨터 및 스마트폰 과사용', '정보제공', '기타'],
    학부모상담: ['학생관련상담', '교사관련상담', '학습', '기타'],
  };

  // ---------- 유틸 ----------
  const colToNum = (s) => s.split('').reduce((n, ch) => n * 26 + ch.charCodeAt(0) - 64, 0);
  const numToCol = (n) => { let s = ''; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; };
  const splitRef = (ref) => { const m = /^\$?([A-Z]+)\$?(\d+)$/.exec(ref); return m ? { c: colToNum(m[1]), r: +m[2] } : null; };
  const escXml = (s) => String(s).replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const normHeader = (s) => String(s || '').replace(/[\s*＊]/g, '');
  const parseXml = (txt) => {
    const d = new DOMParser().parseFromString(txt, 'application/xml');
    if (d.getElementsByTagName('parsererror').length) throw new Error('XML 구문 오류');
    return d;
  };
  const kids = (el, local) => Array.from(el.childNodes).filter((n) => n.nodeType === 1 && n.localName === local);
  const all = (el, local) => Array.from(el.getElementsByTagNameNS('*', local));
  const resolvePath = (base, target) => {
    if (target.startsWith('/')) return target.slice(1);
    const parts = base.split('/').slice(0, -1);
    for (const seg of target.split('/')) { if (seg === '..') parts.pop(); else if (seg !== '.') parts.push(seg); }
    return parts.join('/');
  };
  const relsPathOf = (p) => { const i = p.lastIndexOf('/'); return p.slice(0, i) + '/_rels/' + p.slice(i + 1) + '.rels'; };

  async function readRels(zip, partPath) {
    const t = await zip.text(relsPathOf(partPath));
    const map = {};
    if (!t) return map;
    for (const r of all(parseXml(t), 'Relationship')) map[r.getAttribute('Id')] = { target: resolvePath(partPath, r.getAttribute('Target')), type: r.getAttribute('Type') || '' };
    return map;
  }

  function siText(si) {
    let s = '';
    for (const n of si.childNodes) {
      if (n.nodeType !== 1) continue;
      if (n.localName === 't') s += n.textContent;
      else if (n.localName === 'r') kids(n, 't').forEach((t) => (s += t.textContent));
    }
    return s;
  }

  function cellValue(c, sst) {
    const t = c.getAttribute('t');
    if (t === 'inlineStr') { const is = kids(c, 'is')[0]; return is ? siText(is) : ''; }
    const v = kids(c, 'v')[0];
    if (!v) return '';
    if (t === 's') return sst[+v.textContent] ?? '';
    return v.textContent;
  }

  function readSheetCells(doc, sst) {
    const cells = new Map(); // "A2" -> value
    for (const c of all(doc, 'c')) {
      const val = cellValue(c, sst);
      if (val !== '') cells.set(c.getAttribute('r'), val);
    }
    return cells;
  }

  // ---------- 분석 ----------
  async function analyze(buffer, fileName) {
    const u8 = new Uint8Array(buffer);
    if (u8[0] === 0xd0 && u8[1] === 0xcf && u8[2] === 0x11 && u8[3] === 0xe0)
      throw userErr('XLS(구버전) 또는 CELL 형식으로 보입니다. 한셀/엑셀에서 [다른 이름으로 저장] → \'Excel 통합 문서(*.xlsx)\'로 저장한 뒤 다시 올려 주세요.');
    if (!(u8[0] === 0x50 && u8[1] === 0x4b)) throw userErr('XLSX 파일이 아닙니다. 나이스에서 내려받은 업로드 서식을 XLSX로 저장해 올려 주세요.');
    let zip;
    try { zip = await ZipArchive.read(buffer); } catch (e) { throw userErr('파일을 열 수 없습니다. 손상되었거나 암호가 걸린 파일인지 확인해 주세요.'); }
    if (!zip.has('xl/workbook.xml')) throw userErr('엑셀 통합 문서 구조(xl/workbook.xml)가 없습니다. XLSX로 다시 저장해 주세요.');

    const wbPath = 'xl/workbook.xml';
    const wbDoc = parseXml(await zip.text(wbPath));
    const wbRels = await readRels(zip, wbPath);
    const sheets = all(wbDoc, 'sheet').map((s) => ({
      name: s.getAttribute('name'),
      state: s.getAttribute('state') || 'visible',
      path: (wbRels[s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || s.getAttribute('r:id')] || {}).target,
    }));
    const definedNames = {};
    for (const d of all(wbDoc, 'definedName')) definedNames[d.getAttribute('name')] = d.textContent;

    let sst = [];
    let sstPath = null;
    for (const r of Object.values(wbRels)) if (/sharedStrings$/.test(r.type)) sstPath = r.target;
    if (sstPath && zip.has(sstPath)) sst = all(parseXml(await zip.text(sstPath)), 'si').map(siText);

    // 스타일: 셀서식별 표시형식(49 = 텍스트)
    const stylesPath = Object.values(wbRels).find((r) => /styles$/.test(r.type))?.target;
    let xfNumFmt = [];
    if (stylesPath && zip.has(stylesPath)) {
      const sd = parseXml(await zip.text(stylesPath));
      const cellXfs = all(sd, 'cellXfs')[0];
      if (cellXfs) xfNumFmt = kids(cellXfs, 'xf').map((x) => +(x.getAttribute('numFmtId') || 0));
    }

    const sheetCache = {};
    async function sheetDoc(path) {
      if (!sheetCache[path]) sheetCache[path] = parseXml(await zip.text(path));
      return sheetCache[path];
    }

    // 입력 시트 + 제목 행 찾기
    let best = null;
    for (const sh of sheets) {
      if (!sh.path || !zip.has(sh.path)) continue;
      const doc = await sheetDoc(sh.path);
      for (const row of all(doc, 'row')) {
        const r = +row.getAttribute('r');
        if (r > 30) break;
        const map = {};
        for (const c of kids(row, 'c')) {
          const h = normHeader(cellValue(c, sst));
          const f = FIELDS.find((x) => normHeader(x) === h);
          if (f && !map[f]) map[f] = c.getAttribute('r').replace(/\d+/g, '');
        }
        const n = Object.keys(map).length;
        if (n >= 10 && (!best || n > best.n || (n === best.n && sh.state === 'visible' && best.sheet.state !== 'visible'))) best = { sheet: sh, row: r, map, n };
      }
    }
    if (!best) throw userErr('상담 실적 업로드 서식의 열 제목(상담분류, 중분류, 상담구분, 상담일자 …)을 찾지 못했습니다. 나이스에서 내려받은 원본 서식인지 확인해 주세요.');
    const missing = FIELDS.filter((f) => !best.map[f]);
    if (missing.length) throw userErr('필수 열이 없습니다: ' + missing.join(', '));

    const sheet = best.sheet;
    const doc = await sheetDoc(sheet.path);
    const headerRow = best.row;
    const dataStart = headerRow + 1;
    const colMap = best.map; // 필드 -> 열 문자
    const letterToField = Object.fromEntries(Object.entries(colMap).map(([f, l]) => [l, f]));
    const dataCols = new Set(Object.values(colMap));
    const sheetOrder = FIELDS.map((f) => colMap[f]).join('');
    const warnings = [];
    if (sheetOrder !== 'ABCDEFGHIJKLMNOP') warnings.push('열 순서가 A~P 표준 순서와 다릅니다. 원본 열 위치에 맞추어 입력합니다.');

    // 열 기본 서식
    const colStyles = {};
    for (const col of all(doc, 'col')) {
      const s = col.getAttribute('style');
      if (s == null) continue;
      for (let c = +col.getAttribute('min'); c <= +col.getAttribute('max') && c <= 200; c++) colStyles[numToCol(c)] = +s;
    }

    // 데이터 유효성 검사
    const resolveCache = {};
    async function rangeValues(ref) {
      ref = ref.trim();
      if (definedNames[ref]) ref = definedNames[ref];
      if (resolveCache[ref]) return resolveCache[ref];
      const m = /^(?:'((?:[^']|'')+)'|([^!]+))!\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/.exec(ref);
      if (!m) return null;
      const sName = (m[1] || m[2]).replace(/''/g, "'");
      const sh = sheets.find((s) => s.name === sName);
      if (!sh) return null;
      const cells = readSheetCells(await sheetDoc(sh.path), sst);
      const c1 = colToNum(m[3]), r1 = +m[4], c2 = m[5] ? colToNum(m[5]) : c1, r2 = m[6] ? +m[6] : r1;
      const out = [];
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) { const v = cells.get(numToCol(c) + r); if (v != null && v !== '') out.push(v); }
      return (resolveCache[ref] = out);
    }

    const lists = {};
    const depends = {};
    let capEnd = Infinity;
    let validatedCols = 0;
    let validationCount = 0;
    const dvs = all(doc, 'dataValidation');
    for (const dv of dvs) {
      validationCount++;
      if ((dv.getAttribute('type') || '') !== 'list') continue;
      const sqEl = kids(dv, 'sqref')[0];
      const sqref = (sqEl ? sqEl.textContent : dv.getAttribute('sqref')) || '';
      const f1 = kids(dv, 'formula1')[0];
      if (!f1) continue;
      const fEl = kids(f1, 'f')[0];
      const formula = (fEl ? fEl.textContent : f1.textContent).trim();
      for (const part of sqref.split(/\s+/).filter(Boolean)) {
        const [a, b] = part.split(':');
        const p1 = splitRef(a), p2 = splitRef(b || a);
        if (!p1 || !p2) continue;
        for (let c = p1.c; c <= p2.c; c++) {
          const field = letterToField[numToCol(c)];
          if (!field) continue;
          if (p1.r <= dataStart && p2.r >= dataStart) { capEnd = Math.min(capEnd, p2.r); validatedCols++; }
          const ind = /^INDIRECT\(\$?([A-Z]+)\$?\d+\)$/i.exec(formula);
          if (ind) {
            const depLetter = numToCol(colToNum(ind[1].toUpperCase()) + (c - p1.c));
            if (letterToField[depLetter]) depends[field] = letterToField[depLetter];
          } else if (/^".*"$/.test(formula)) {
            lists[field] = formula.slice(1, -1).split(',').map((s) => s.trim()).filter(Boolean);
          } else {
            const v = await rangeValues(formula.replace(/^=/, ''));
            if (v && v.length) lists[field] = v;
          }
        }
      }
    }
    // 종속 목록(INDIRECT): 이름 정의 → 값 목록
    const named = {};
    for (const name of Object.keys(definedNames)) {
      if (name.startsWith('_xlnm')) continue;
      const v = await rangeValues(definedNames[name]);
      if (v) named[name] = v;
    }

    if (!validatedCols) {
      capEnd = dataStart + 999;
      warnings.push('데이터 유효성 검사(콤보박스) 범위를 찾지 못해 입력 가능 행을 1,000행으로 가정합니다.');
    }

    // 입력 영역 안의 기존 내용 / 병합 셀 / 안내 문구
    const existingRows = [];
    const rowCells = {};
    for (const c of all(doc, 'c')) {
      const p = splitRef(c.getAttribute('r') || '');
      if (!p || p.r < dataStart) continue;
      const letter = numToCol(p.c);
      if (!dataCols.has(letter)) continue;
      if (cellValue(c, sst) === '' && !kids(c, 'f').length) continue;
      (rowCells[p.r] = rowCells[p.r] || []).push(letter);
    }
    for (const r of Object.keys(rowCells).map(Number).sort((a, b) => a - b)) {
      if (rowCells[r].length >= 3) existingRows.push(r);
      else { capEnd = Math.min(capEnd, r - 1); warnings.push(`${r}행에 안내 문구 등 다른 내용이 있어 ${r - 1}행까지만 입력합니다.`); break; }
    }
    for (const mc of all(doc, 'mergeCell')) {
      const [a, b] = (mc.getAttribute('ref') || '').split(':');
      const p1 = splitRef(a), p2 = splitRef(b || a);
      if (!p1 || p2.r < dataStart) continue;
      let hit = false;
      for (let c = p1.c; c <= p2.c; c++) if (dataCols.has(numToCol(c))) hit = true;
      if (hit && p1.r - 1 < capEnd) { capEnd = Math.max(dataStart - 1, p1.r - 1); warnings.push(`${p1.r}행에 병합된 셀이 있어 그 위까지만 입력합니다.`); }
    }
    const capacity = Math.max(0, capEnd - dataStart + 1);

    // 시트 위에 떠 있는 도형(안내 상자)
    const drawings = [];
    const shRels = await readRels(zip, sheet.path);
    for (const rel of Object.values(shRels)) {
      if (!/\/drawing$/.test(rel.type) || !zip.has(rel.target)) continue;
      const dd = parseXml(await zip.text(rel.target));
      for (const anc of [...all(dd, 'twoCellAnchor'), ...all(dd, 'oneCellAnchor')]) {
        const from = kids(anc, 'from')[0], to = kids(anc, 'to')[0];
        const rowOf = (el) => (el ? +kids(el, 'row')[0].textContent + 1 : null);
        const text = all(anc, 't').map((t) => t.textContent).join('').trim();
        drawings.push({ from: rowOf(from), to: rowOf(to) || rowOf(from), text });
      }
    }

    const textCols = {};
    for (const l of dataCols) textCols[l] = xfNumFmt[colStyles[l] ?? 0] === 49;

    return {
      fileName, zip, sheets, sheet, sheetPath: sheet.path, sstPath, sst, headerRow, dataStart, capEnd, capacity, colMap,
      lists, depends, named, definedNames, colStyles, textCols, existingRows, drawings, warnings, validationCount,
      hiddenSheets: sheets.filter((s) => s.state !== 'visible').map((s) => s.name),
      mergeCount: all(doc, 'mergeCell').length,
    };
  }

  function userErr(msg) { const e = new Error(msg); e.user = true; return e; }

  /** 필드의 허용 목록 (원본 유효성 검사 우선, 없으면 기본 목록) */
  function optionsFor(an, field, rowObj) {
    if (an) {
      const dep = an.depends[field];
      if (dep) {
        const key = rowObj ? rowObj[dep] : null;
        if (key && an.named[key]) return an.named[key];
        if (!rowObj) return null;
      }
      if (an.lists[field]) return an.lists[field];
    }
    if (field === '상담구분') return rowObj ? DEFAULT_SUB[rowObj['중분류']] || [] : null;
    if (field === '중분류' && an && an.named && rowObj && an.named[rowObj['대분류']]) return an.named[rowObj['대분류']];
    return DEFAULT_LISTS[field] || null;
  }

  function subOptions(an, type) {
    if (an && an.depends['상담구분'] === '중분류' && an.named[type]) return an.named[type];
    return DEFAULT_SUB[type] || [];
  }

  // ---------- 원본 보존 입력 ----------
  const ROW_RE = /<row\b([^>]*?)(\/>|>([\s\S]*?)<\/row>)/g;
  const CELL_RE = /<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g;
  const attr = (s, n) => { const m = new RegExp('\\s' + n + '="([^"]*)"').exec(s); return m ? m[1] : null; };

  /** rows: [{필드명: 값}] → 새 XLSX 바이트 */
  async function fill(an, rows) {
    if (rows.length > an.capacity) throw new Error('입력 가능 행 수를 초과했습니다.');
    const zip = an.zip.clone();
    let xml = await zip.text(an.sheetPath);
    const sdM = /<sheetData(\s[^>]*)?(?:\/>|>([\s\S]*?)<\/sheetData>)/.exec(xml);
    if (!sdM) throw new Error('sheetData를 찾을 수 없습니다.');
    const inner = sdM[2] || '';
    const dataLetters = new Set(Object.values(an.colMap));

    // 공유 문자열
    let sstXml = an.sstPath ? await zip.text(an.sstPath) : null;
    const sstIndex = new Map();
    an.sst.forEach((s, i) => { if (!sstIndex.has(s)) sstIndex.set(s, i); });
    let sstNext = an.sst.length;
    const newSi = [];
    let refsAdded = 0;
    const strCell = (ref, s, val) => {
      if (sstXml != null) {
        let idx = sstIndex.get(val);
        if (idx == null) { idx = sstNext++; sstIndex.set(val, idx); newSi.push(`<si><t xml:space="preserve">${escXml(val)}</t></si>`); }
        refsAdded++;
        return `<c r="${ref}"${s}t="s"><v>${idx}</v></c>`;
      }
      return `<c r="${ref}"${s}t="inlineStr"><is><t xml:space="preserve">${escXml(val)}</t></is></c>`;
    };

    // 기존 행 파싱
    const rowMap = new Map(); // r -> {attrs, cells:[{col, xml}]}
    let m;
    ROW_RE.lastIndex = 0;
    while ((m = ROW_RE.exec(inner))) {
      const r = +attr(m[1], 'r');
      const cells = [];
      const body = m[3] || '';
      let cm;
      CELL_RE.lastIndex = 0;
      while ((cm = CELL_RE.exec(body))) cells.push({ col: colToNum((attr(cm[1], 'r') || '').replace(/\d+/g, '')), letter: (attr(cm[1], 'r') || '').replace(/\d+/g, ''), xml: cm[0], s: attr(cm[1], 's') });
      rowMap.set(r, { attrs: m[1], cells });
    }

    // 입력 영역의 기존 데이터 셀 제거(원본 서식은 유지)
    const keepStyle = {};
    for (const [r, row] of rowMap) {
      if (r < an.dataStart || r > an.capEnd) continue;
      row.cells = row.cells.filter((c) => {
        if (!dataLetters.has(c.letter)) return true;
        if (c.s != null) keepStyle[c.letter + r] = c.s;
        return false;
      });
    }

    rows.forEach((obj, i) => {
      const r = an.dataStart + i;
      const row = rowMap.get(r) || { attrs: ` r="${r}"`, cells: [] };
      for (const field of FIELDS) {
        const letter = an.colMap[field];
        const ref = letter + r;
        const sv = keepStyle[ref] ?? an.colStyles[letter];
        const s = sv != null ? ` s="${sv}" ` : ' ';
        const val = String(obj[field] ?? '').replace(/[\r\n\t]+/g, ' ').trim();
        if (val === '') continue;
        let x;
        if (NUMERIC_FIELDS.has(field) && !an.textCols[letter] && /^\d+$/.test(val)) x = `<c r="${ref}"${s.trimEnd()}><v>${val}</v></c>`;
        else x = strCell(ref, s, val);
        row.cells.push({ col: colToNum(letter), letter, xml: x });
      }
      rowMap.set(r, row);
    });

    let maxRow = 0, maxCol = 0, minCol = Infinity;
    const out = [...rowMap.entries()].sort((a, b) => a[0] - b[0]).map(([r, row]) => {
      row.cells.sort((a, b) => a.col - b.col);
      if (row.cells.length) { maxRow = Math.max(maxRow, r); maxCol = Math.max(maxCol, row.cells.at(-1).col); minCol = Math.min(minCol, row.cells[0].col); }
      let attrs = row.attrs.replace(/\sspans="[^"]*"/, '');
      if (!row.cells.length) return `<row${attrs}/>`;
      return `<row${attrs}>${row.cells.map((c) => c.xml).join('')}</row>`;
    }).join('');

    const sdOpen = `<sheetData${sdM[1] || ''}>`;
    xml = xml.slice(0, sdM.index) + sdOpen + out + '</sheetData>' + xml.slice(sdM.index + sdM[0].length);
    if (maxRow) xml = xml.replace(/<dimension ref="([^"]*)"\s*\/>/, (all0, ref) => {
      const first = splitRef(ref.split(':')[0]) || { c: 1, r: 1 };
      return `<dimension ref="${numToCol(Math.min(first.c, minCol))}${Math.min(first.r, an.headerRow)}:${numToCol(maxCol)}${maxRow}"/>`;
    });
    await zip.setText(an.sheetPath, xml);

    if (sstXml != null && newSi.length) {
      sstXml = sstXml.replace(/<\/sst>\s*$/, newSi.join('') + '</sst>');
      sstXml = sstXml.replace(/(<sst\b[^>]*?)\suniqueCount="\d+"/, `$1 uniqueCount="${sstNext}"`);
      sstXml = sstXml.replace(/(<sst\b[^>]*?)\scount="(\d+)"/, (a, p, n) => `${p} count="${+n + refsAdded}"`);
      await zip.setText(an.sstPath, sstXml);
    } else if (sstXml != null && refsAdded) {
      sstXml = sstXml.replace(/(<sst\b[^>]*?)\scount="(\d+)"/, (a, p, n) => `${p} count="${+n + refsAdded}"`);
      await zip.setText(an.sstPath, sstXml);
    }
    return zip.toUint8Array();
  }

  // ---------- 원본 ↔ 결과 구조 비교 ----------
  const stripSheetData = (x) => x.replace(/<sheetData[\s\S]*?(<\/sheetData>|\/>)/, '').replace(/<dimension[^>]*\/>/, '');
  const pick = (x, re) => (re.exec(x) || [''])[0];

  async function verify(an, outBytes, rows) {
    const checks = [];
    const add = (label, ok, detail) => checks.push({ label, ok, detail: detail || '' });
    let out;
    try { out = await ZipArchive.read(outBytes); } catch (e) { add('결과 파일 열기', false, e.message); return checks; }

    const origNames = an.zip.names(), outNames = out.names();
    add('파일 구성 요소(시트·메모·도형 등) 유지', origNames.length === outNames.length && origNames.every((n, i) => n === outNames[i]), `${outNames.length}개 파트`);

    let sameBytes = true, changed = [];
    for (const e of an.zip.entries) {
      const o = out.get(e.name);
      if (!o) { sameBytes = false; continue; }
      const same = o.crc === e.crc && o.size === e.size;
      if (!same) changed.push(e.name);
    }
    const allowed = new Set([an.sheetPath, an.sstPath]);
    add('입력 시트·공유 문자열 외 파트는 원본과 동일', sameBytes && changed.every((n) => allowed.has(n)), changed.length ? '변경: ' + changed.join(', ') : '');

    const ox = await an.zip.text(an.sheetPath), nx = await out.text(an.sheetPath);
    let wellFormed = true;
    try { parseXml(nx); if (an.sstPath) parseXml(await out.text(an.sstPath)); } catch (e) { wellFormed = false; }
    add('XML 구조 정상', wellFormed);
    add('데이터 유효성 검사(콤보박스) 유지', pick(ox, /<dataValidations[\s\S]*?<\/dataValidations>/) === pick(nx, /<dataValidations[\s\S]*?<\/dataValidations>/) && pick(ox, /<x14:dataValidations[\s\S]*?<\/x14:dataValidations>/) === pick(nx, /<x14:dataValidations[\s\S]*?<\/x14:dataValidations>/), `${an.validationCount}개 규칙`);
    add('열 너비·병합·도형·메모 등 시트 설정 유지', stripSheetData(ox) === stripSheetData(nx));

    const owb = await an.zip.text('xl/workbook.xml'), nwb = await out.text('xl/workbook.xml');
    add('시트 이름·순서·숨김 시트 유지', owb === nwb, an.sheets.map((s) => s.name + (s.state !== 'visible' ? '(숨김)' : '')).join(', '));
    add('이름 정의(종속 드롭다운 목록) 유지', owb === nwb, `${Object.keys(an.definedNames).length}개`);

    // 입력값 재확인
    try {
      const re = await analyze(outBytes.buffer.slice(outBytes.byteOffset, outBytes.byteOffset + outBytes.byteLength), 'out');
      const cells = readSheetCells(parseXml(nx), re.sst);
      let bad = 0, firstBad = '';
      rows.forEach((obj, i) => {
        for (const f of FIELDS) {
          const ref = an.colMap[f] + (an.dataStart + i);
          const want = String(obj[f] ?? '').replace(/[\r\n\t]+/g, ' ').trim();
          if ((cells.get(ref) ?? '') !== want) { bad++; if (!firstBad) firstBad = `${ref}: '${cells.get(ref) ?? ''}' ≠ '${want}'`; }
        }
      });
      add('입력한 값 다시 읽기 일치', bad === 0, bad ? `${bad}개 불일치 (${firstBad})` : `${rows.length}행 × 16열`);
    } catch (e) { add('입력한 값 다시 읽기 일치', false, e.message); }
    return checks;
  }

  global.NeisXlsx = { FIELDS, DEFAULT_LISTS, DEFAULT_SUB, analyze, fill, verify, optionsFor, subOptions, numToCol };
})(window);
