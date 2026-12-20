/**
 * hongdae9stay 빈방 달력 자동 업데이트
 * 통합손익정산 시트의 예약_1~9 탭을 읽어 앞으로 180일의 날짜별 예약 여부를 계산하고,
 * 손님 정보 없이 빈방 데이터만 GitHub(hongdae9stay/availability.json)에 올린다.
 *
 * 설정: 프로젝트 설정 > 스크립트 속성에 GITHUB_TOKEN 을 넣는다.
 *       (GitHub fine-grained token, 저장소 hongdae9stay 만, Contents: Read and write)
 */
const SHEET_ID = '1S3jUqJjebhqh5YRWZcoldWWTIakY6_oN1Pf3mOcL7kc';
const REPO = 'kkreaboy-a11y/hongdae9stay';
const FILE_PATH = 'availability.json';
const HEADER_ROW = 145;     // 예약 탭 헤더 행
const DAYS_AHEAD = 180;
const TZ = 'Asia/Seoul';

function updateAvailability() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheets = ss.getSheets().filter(s => /^예약_\d/.test(s.getName()));
  const today = startOfDay_(new Date());
  const end = new Date(today.getTime() + DAYS_AHEAD * 86400000);

  const rooms = [];
  const booked = {};
  sheets.forEach(sh => {
    const name = sh.getName();
    const m = name.match(/^예약_(\d+).*\((\d+)\)\s*$/);
    const id = 'R' + ('0' + m[1]).slice(-2);
    rooms.push({ id: id, no: Number(m[1]) });
    const set = {};
    const last = sh.getLastRow();
    if (last > HEADER_ROW) {
      // H 숙박일수, I 체크인, J 체크아웃, L 금액, M 적요
      const vals = sh.getRange(HEADER_ROW + 1, 8, last - HEADER_ROW, 6).getValues();
      vals.forEach(r => {
        const nights = Number(String(r[0]).replace(/[^\d.-]/g, '')) || 0;
        const ci = toDate_(r[1]);
        const co = toDate_(r[2]);
        const note = String(r[4] || '') + ' ' + String(r[3] || '');
        if (!ci || !co || nights <= 0 || co <= ci || /취소/.test(note)) return;
        if (co <= today || ci >= end) return;
        for (let d = new Date(Math.max(ci, today)); d < co && d < end; d = new Date(d.getTime() + 86400000)) {
          set[fmt_(d)] = 1;
        }
      });
    }
    booked[id] = Object.keys(set).sort();
  });

  rooms.sort((a, b) => a.no - b.no);
  const data = {
    updated: Utilities.formatDate(new Date(), TZ, "yyyy-MM-dd'T'HH:mm:ssXXX"),
    from: fmt_(today),
    days: DAYS_AHEAD,
    rooms: rooms.map(r => r.id),
    booked: booked
  };
  pushToGitHub_(JSON.stringify(data));
}

function pushToGitHub_(content) {
  const token = PropertiesService.getScriptProperties().getProperty('GITHUB_TOKEN');
  if (!token) throw new Error('스크립트 속성에 GITHUB_TOKEN 이 없습니다.');
  const url = 'https://api.github.com/repos/' + REPO + '/contents/' + FILE_PATH;
  const headers = { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json' };

  let sha = null;
  const cur = UrlFetchApp.fetch(url, { headers: headers, muteHttpExceptions: true });
  if (cur.getResponseCode() === 200) {
    const j = JSON.parse(cur.getContentText());
    sha = j.sha;
    const old = Utilities.newBlob(Utilities.base64Decode(j.content.replace(/\n/g, ''))).getDataAsString();
    if (stripUpdated_(old) === stripUpdated_(content)) return; // 바뀐 게 없으면 커밋 안 함
  }
  const body = {
    message: 'Update availability',
    content: Utilities.base64Encode(content, Utilities.Charset.UTF_8)
  };
  if (sha) body.sha = sha;
  const res = UrlFetchApp.fetch(url, {
    method: 'put', headers: headers, contentType: 'application/json',
    payload: JSON.stringify(body), muteHttpExceptions: true
  });
  if (res.getResponseCode() >= 300) throw new Error('GitHub 업로드 실패: ' + res.getResponseCode() + ' ' + res.getContentText().slice(0, 300));
}

/** 한 번 실행하면 1시간마다 자동 실행되게 등록 */
function installTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'updateAvailability')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('updateAvailability').timeBased().everyHours(1).create();
  updateAvailability();
}

function stripUpdated_(s) { return String(s).replace(/"updated":"[^"]*",?/, ''); }
// 날짜는 모두 UTC 자정으로 다뤄서 시간대·서머타임 영향을 없앤다
function startOfDay_(d) { const s = Utilities.formatDate(d, TZ, 'yyyy-MM-dd').split('-'); return new Date(Date.UTC(+s[0], +s[1] - 1, +s[2])); }
function fmt_(d) { return d.toISOString().slice(0, 10); }
function toDate_(v) {
  if (v instanceof Date && !isNaN(v)) return startOfDay_(v);
  const m = String(v || '').trim().match(/^(\d{4})[-./](\d{1,2})[-./](\d{1,2})/);
  return m ? new Date(Date.UTC(+m[1], +m[2] - 1, +m[3])) : null;
}
