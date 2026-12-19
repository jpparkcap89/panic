/**
 * 황야 은행 수비대 — 온라인 점수 기록 서버 (Google Apps Script)
 *
 * 설치 방법
 * 1. 구글 시트를 하나 만들고 [확장 프로그램] → [Apps Script]를 엽니다.
 * 2. 이 파일 내용을 Code.gs에 붙여 넣고 저장합니다.
 * 3. 함수 목록에서 setup 을 한 번 실행해 권한을 허용합니다. ('기록' 시트가 만들어집니다.)
 * 4. [배포] → [새 배포] → 유형: 웹 앱
 *      실행 사용자: 나 / 액세스 권한: 모든 사용자
 * 5. 웹 앱 URL(…/exec)을 index.html 의 SCORE_API 에 넣습니다.
 *    코드를 고친 뒤에는 [배포 관리] → 수정 → 버전: 새 버전 으로 다시 배포합니다.
 *
 * 기록을 지우려면 '기록' 시트에서 해당 행을 직접 삭제하면 됩니다.
 *
 * GET  → { ok, boards:{today,week,month,all}, counts:{…}, updated }
 * POST → body(JSON 문자열) {name(1~8자), score, stage(버틴 날), shots, hits}
 *        → { ok, rank:{today,all}, boards, counts, updated }
 */
const SHEET_NAME = '기록';
const TZ = 'Asia/Seoul';
const TOP_N = 10;
const DAY = 24 * 60 * 60 * 1000;

function setup() {
  sheet_();
}

function doGet() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get('boards');
  if (hit) return out_(hit);
  const res = JSON.stringify(Object.assign({ ok: true }, summary_(compute_())));
  cache.put('boards', res, 30);
  return out_(res);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const rec = validate_(body);
    lock.waitLock(10000);
    sheet_().appendRow([new Date(), rec.name, rec.score, rec.stage, rec.shots, rec.hits, rec.acc, Utilities.getUuid().slice(0, 8)]);
    SpreadsheetApp.flush();
    CacheService.getScriptCache().remove('boards');
    const all = compute_();
    const rankIn = list => 1 + list.filter(r => r.name !== rec.name && r.score > rec.score).length;
    return out_(JSON.stringify(Object.assign(
      { ok: true, rank: { today: rankIn(all.lists.today), all: rankIn(all.lists.all) } },
      summary_(all))));
  } catch (err) {
    return out_(JSON.stringify({ ok: false, error: String((err && err.message) || err) }));
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function validate_(d) {
  // 한글·영문·숫자·공백만, 앞뒤 공백 제거, 1~8자
  const name = String(d.name || '').replace(/\s+/g, ' ').trim();
  if (!/^[가-힣ㄱ-ㅎㅏ-ㅣA-Za-z0-9 ]{1,8}$/.test(name)) throw new Error('닉네임은 한글·영문·숫자로 1~8자여야 합니다.');
  if (/^[=+\-@]/.test(name)) throw new Error('닉네임을 다시 입력해 주세요.');
  const int = v => Math.floor(Number(v) || 0);
  const score = int(d.score), stage = int(d.stage), shots = int(d.shots), hits = int(d.hits);
  if (score <= 0 || score > 5000000) throw new Error('점수가 올바르지 않습니다.');
  if (stage < 1 || stage > 999) throw new Error('버틴 날이 올바르지 않습니다.');
  if (score > stage * 20000) throw new Error('기록을 확인할 수 없습니다.');
  if (shots < 0 || hits < 0 || hits > shots) throw new Error('명중 기록이 올바르지 않습니다.');
  const acc = shots ? Math.round(hits / shots * 1000) / 10 : 0;
  return { name, score, stage, shots, hits, acc };
}

/* 기간별로 닉네임마다 최고 기록 하나씩, 점수 순으로 정렬 */
function compute_() {
  const sh = sheet_();
  const n = sh.getLastRow() - 1;
  const rows = n > 0 ? sh.getRange(2, 1, n, 7).getValues() : [];
  const now = Date.now();
  const today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  const lists = {}, counts = {};
  const tests = {
    today: t => Utilities.formatDate(t, TZ, 'yyyy-MM-dd') === today,
    week: t => now - t.getTime() < 7 * DAY,
    month: t => now - t.getTime() < 30 * DAY,
    all: () => true,
  };
  Object.keys(tests).forEach(k => {
    const best = {};
    let c = 0;
    rows.forEach(r => {
      const t = r[0] instanceof Date ? r[0] : new Date(r[0]);
      if (isNaN(t) || !tests[k](t)) return;
      c++;
      const name = String(r[1]), score = Number(r[2]) || 0;
      if (!best[name] || score > best[name].score) {
        best[name] = { name, score, stage: Number(r[3]) || 0, acc: Number(r[6]) || 0,
          date: Utilities.formatDate(t, TZ, 'M.d') };
      }
    });
    lists[k] = Object.keys(best).map(x => best[x]).sort((a, b) => b.score - a.score);
    counts[k] = c;
  });
  return { lists, counts };
}

function summary_(all) {
  const boards = {};
  Object.keys(all.lists).forEach(k => boards[k] = all.lists[k].slice(0, TOP_N));
  return { boards, counts: all.counts, updated: Utilities.formatDate(new Date(), TZ, 'HH:mm') };
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(['시각', '닉네임', '점수', '버틴 날', '발사', '명중', '명중률(%)', 'ID']);
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm:ss');
  }
  return sh;
}

function out_(s) {
  return ContentService.createTextOutput(s).setMimeType(ContentService.MimeType.JSON);
}
