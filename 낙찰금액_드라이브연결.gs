/**
 * 킹콩 사이트 — 구글드라이브의 "2026_쿠팡 낙찰금액.xlsx" 를 읽어 주는 스크립트 (build 542)
 * 파일은 읽기만 합니다. 금액 칸은 보내지 않습니다(낙찰일자 · 입금코드 · 센터명 · NO. · PLT 수량 · 분류 · 출고지만).
 *
 * 설치(한 번만, 낙찰금액 파일이 있는 구글 계정으로):
 *  1. https://script.google.com → 새 프로젝트 → 이 내용 전부 붙여넣기 → 저장
 *  2. 위 함수 고르기 '주소보기' → 실행 → 권한 허용 (파일을 찾았는지 실행 기록에 나옴)
 *  3. 배포 → 새 배포 → 유형 '웹 앱' → 실행: 나 · 액세스: 모든 사용자 → 배포
 *  4. '주소보기' 다시 실행 → 실행 기록의 주소 전체 복사 → 킹콩 사이트 ④ 배차 요청 › ☁ 구글드라이브 연결에 붙여넣기
 *  주소에 비밀 열쇠(k=)가 들어 있습니다. 새 열쇠가 필요하면 '열쇠바꾸기' 실행 뒤 다시 연결
 */
const COLS = ['낙찰일자','낙찰일','낙찰날짜','입금코드','입차CODE','입차코드','BIDCODE','센터명','FC','출고센터','NO.','NO','낙찰NO','PLT 수량','PLT수량','PLT','파렛트','분류','카테.','카테','출고지','도착지','하차지'];

function 주소보기() {
  const f = file_(), k = key_(), u = ScriptApp.getService().getUrl();
  console.log(f ? '찾은 파일: ' + f.getName() + ' · 수정 ' + f.getLastUpdated() + ' · 종합 ' + grid_(f).length + '줄' : '드라이브에 "쿠팡 낙찰금액" 파일이 없습니다. 먼저 올려 주세요');
  console.log(u ? '사이트에 붙여넣을 주소:\n' + u.replace(/\/dev$/, '/exec') + '?k=' + k : '아직 배포 전 — 배포 → 새 배포 → 웹 앱 뒤에 다시 실행하세요');
}
function 열쇠바꾸기() { PropertiesService.getScriptProperties().deleteProperty('KEY'); 주소보기(); }

function doGet(e) {
  const p = e && e.parameter || {};
  let o;
  try {
    if (p.k !== key_()) o = { ok: false, error: '열쇠가 다름 — 다시 연결' };
    else {
      const f = file_();
      if (!f) o = { ok: false, error: '드라이브에 쿠팡 낙찰금액 파일이 없음' };
      else {
        const id = f.getId(), mtime = f.getLastUpdated().getTime();
        o = p.since === id + '|' + mtime ? { ok: true, same: true } : { ok: true, id: id, name: f.getName(), mtime: mtime, sheet: '종합', grid: grid_(f) };
      }
    }
  } catch (err) { o = { ok: false, error: String(err && err.message || err) }; }
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function key_() {
  const P = PropertiesService.getScriptProperties(); let k = P.getProperty('KEY');
  if (!k) { k = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); P.setProperty('KEY', k); }
  return k;
}
// 내 드라이브에서 이름에 '쿠팡 낙찰금액'이 든 파일 중 가장 최근에 고친 것(사본 · 백업 제외)
function file_() {
  const it = DriveApp.searchFiles("title contains '낙찰금액' and trashed = false and 'me' in owners"); let best = null;
  while (it.hasNext()) { const f = it.next(), n = f.getName();
    if (!/쿠팡\s*낙찰금액/.test(n) || /사본|복사|백업|^~\$/.test(n) || !(/\.xls[xm]$/i.test(n) || f.getMimeType() === 'application/vnd.google-apps.spreadsheet')) continue;
    if (!best || f.getLastUpdated() > best.getLastUpdated()) best = f; }
  return best;
}
function grid_(f) {
  let A;
  if (f.getMimeType() === 'application/vnd.google-apps.spreadsheet') {
    const sh = SpreadsheetApp.openById(f.getId()).getSheetByName('종합'); if (!sh) throw new Error("'종합' 시트가 없음");
    A = sh.getDataRange().getValues().map(r => r.map(v => v instanceof Date ? Utilities.formatDate(v, 'Asia/Seoul', 'yyyy-MM-dd') : v));
  } else A = xlsx_(f.getBlob());
  // 필요한 칸만 남김(금액 칸은 여기서 빠짐)
  let hr = -1; for (let i = 0; i < Math.min(10, A.length) && hr < 0; i++) { const t = (A[i] || []).map(c => String(c == null ? '' : c).trim()); if (t.some(x => /^(출고지|도착지|하차지)$/.test(x)) && t.some(x => /^(입금코드|입차CODE|입차코드|BIDCODE)$/.test(x))) hr = i; }
  if (hr < 0) throw new Error('종합 시트에서 머리글(입금코드 · 출고지)을 찾지 못함');
  const keep = []; A[hr].forEach((c, j) => { if (COLS.indexOf(String(c == null ? '' : c).trim()) >= 0) keep.push(j); });
  const out = A.map((r, i) => i < hr ? [] : keep.map(j => r && r[j] != null ? r[j] : ''));
  while (out.length && out[out.length - 1].every(v => v === '')) out.pop();
  return out;
}
// 엑셀(xlsx) 원본에서 '종합' 시트 값만 읽기 — 드라이브에 변환본을 만들지 않음
function xlsx_(blob) {
  const Z = {}; Utilities.unzip(blob.setContentType('application/zip')).forEach(b => { Z[b.getName()] = b; });
  const txt = n => Z[n] ? Z[n].getDataAsString('UTF-8') : '';
  const un = t => t.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&#x([0-9a-f]+);/gi, (_, h) => String.fromCodePoint(parseInt(h, 16))).replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d)).replace(/&amp;/g, '&');
  const texts = x => { let s = ''; x.replace(/<rPh[\s\S]*?<\/rPh>/g, '').replace(/<t(?:\s[^>]*)?>([\s\S]*?)<\/t>/g, (_, t) => { s += un(t); return ''; }); return s; };
  const at = (tag, k) => { const m = tag.match(new RegExp('(?:^|\\s)' + k + '="([^"]*)"')); return m ? un(m[1]) : ''; };
  const sh = (txt('xl/workbook.xml').match(/<sheet\s[^>]*>/g) || []).find(t => at(t, 'name').trim() === '종합'); if (!sh) throw new Error("'종합' 시트가 없음");
  const rel = (txt('xl/_rels/workbook.xml.rels').match(/<Relationship\s[^>]*>/g) || []).find(t => at(t, 'Id') === at(sh, 'r:id')); if (!rel) throw new Error('엑셀 구조를 읽지 못함');
  const tg = at(rel, 'Target'), SS = (txt('xl/sharedStrings.xml').match(/<si>[\s\S]*?<\/si>|<si\/>/g) || []).map(texts);
  const x = txt(tg.charAt(0) === '/' ? tg.slice(1) : 'xl/' + tg), A = []; let m, rn = 0;
  const reR = /<row(\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/row>)/g;
  while ((m = reR.exec(x))) {
    rn = +at(m[1] || '', 'r') || rn + 1; const row = []; let c, cn = -1; const reC = /<c(\s[^>]*?)?(?:\/>|>([\s\S]*?)<\/c>)/g;
    while ((c = reC.exec(m[2] || ''))) {
      const ref = at(c[1] || '', 'r').replace(/\d+/g, ''); cn = ref ? ref.split('').reduce((a, ch) => a * 26 + ch.charCodeAt(0) - 64, 0) - 1 : cn + 1;
      const t = at(c[1] || '', 't'), b = c[2] || '', v = (b.match(/<v(?:\s[^>]*)?>([\s\S]*?)<\/v>/) || [])[1];
      if (t === 'inlineStr') row[cn] = texts(b); else if (v == null || t === 'e') continue; else row[cn] = t === 's' ? SS[+v] : t === 'str' || t === 'd' ? un(v) : +v;
    }
    while (A.length < rn - 1) A.push([]); A[rn - 1] = Array.from(row, z => z === undefined ? null : z);
  }
  return A;
}
