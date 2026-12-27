/**
 * 상용 장비 품번 → 3D 자료 링크 자동수집 (링크만 모으고 다운로드는 하지 않음)
 * 설치: 구글시트 → 확장 프로그램 → Apps Script → 전체 붙여넣기 → 저장 → 시트 새로고침
 *
 * @OnlyCurrentDoc
 */

const HEADERS = ['품번', '제품명', '제조사', '제품페이지URL', '상태', '찾은수', '링크(검증)', '검색열기(미확인)', '확인일'];
const LINK_SEP = ' · ';
const SEARCH_COL_WIDTH = 270; // 검색 링크 5개가 한 줄에 들어가는 너비
const TIME_LIMIT_MS = 4.5 * 60 * 1000; // Apps Script는 6분에 강제 종료된다

// 위에서부터 먼저 맞는 것을 쓴다. 확실하지 않은 품번은 빈칸으로 둔다.
const MAKERS = [
  { name: 'Dell', site: 'dell.com', re: /\bDELL\b|POWEREDGE|POWERVAULT|^\d{3}-[A-Z]{4}$|^R\d{3}(XS|XD2?|XA)?$/ },
  { name: 'SECUI', site: 'secui.com', re: /SECUI|BLUEMAX/ },
  { name: 'Fujitsu', site: 'fujitsu.com', re: /FUJITSU|PRIMERGY|ETERNUS|^S26\d{3}-/ },
  { name: 'HPE', site: 'hpe.com', re: /\bHPE?\b|PROLIANT|\b[DM]L\d{2,3}\b|^P\d{5}-[A-Z0-9]{3}$|^\d{6}-[A-Z]\d{2}$/ },
  { name: 'Lenovo', site: 'lenovo.com', re: /LENOVO|THINKSYSTEM|\bS[RT]\d{3}\b/ },
  { name: 'Supermicro', site: 'supermicro.com', re: /SUPERMICRO|^(SYS|SSG|CSE|SSE|AS)-/ },
  { name: 'Juniper', site: 'juniper.net', re: /JUNIPER|^(EX|QFX|SRX|MX)\d{3,5}/ },
  { name: 'Netgear', site: 'netgear.com', re: /NETGEAR|PROSAFE|^(GS|XS|JGS)\d{3}/ },
  { name: 'XipLink', site: 'xiplink.com', re: /XIPLINK/ },
  { name: 'Cisco', site: 'cisco.com', re: /CISCO|CATALYST|^(WS-)?C\d{3,4}[A-Z]*(-|$)|^C9K-|^PWR-C|^N\dK-|^(ISR|ASR)\d/ },
];

// 모델명에 없어도 되는 상표·시리즈 이름
const GENERIC = /^(DELL|EMC|POWEREDGE|CISCO|CATALYST|FUJITSU|PRIMERGY|ETERNUS|HPE?|PROLIANT|LENOVO|THINKSYSTEM|SUPERMICRO|JUNIPER|SECUI|NETGEAR)$/;
const IT_CONTEXT = /\b(SERVERS?|SWITCH(ES)?|ROUTERS?|RACK|NETWORK(ING)?|DATA ?CENTER|FIREWALL|POWEREDGE|CATALYST|PRIMERGY|ETERNUS|PROLIANT|THINKSYSTEM)\b/;

// Cisco IBNG media 계정의 모델. Sketchfab 검색이 멈춰도 채우려고 적어 둔다 (2026-12-27 웹 검색으로 확인)
const KNOWN = {
  'C9500-48Y4C': [
    { name: 'C9500-48Y4C (Cisco IBNG media)', url: 'https://sketchfab.com/3d-models/c9500-48y4c-9b11a2a7d0ad4d4680e8dc5c1571d682' },
    { name: 'C9500-48Y4Cv2 (Cisco IBNG media)', url: 'https://sketchfab.com/3d-models/c9500-48y4cv2-b6dcfd02a08a4131a5fd9666ff302976' },
  ],
  'C8300-1N1S-6T': [
    { name: 'C8300-1N1S-6T (Cisco IBNG media)', url: 'https://sketchfab.com/3d-models/c8300-1n1s-6t-d1e10fe4a414462fa0d64c0696b421ce' },
  ],
};

/* ---------- 메뉴 ---------- */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('3D 수집')
    .addItem('지금 수집 실행', 'collectNow')
    .addSeparator()
    .addItem('매일 자동 켜기(09시)', 'enableDaily')
    .addItem('매일 자동 끄기', 'disableDaily')
    .addSeparator()
    .addItem('제조사 자동 채우기', 'fillMakers')
    .addToUi();
}

function collectNow() {
  toast_(collect() || '이미 다른 수집이 실행 중입니다.');
}

function enableDaily() {
  removeTriggers_();
  ScriptApp.newTrigger('collect').timeBased().everyDays(1).atHour(9).inTimezone('Asia/Seoul').create();
  toast_('매일 오전 9시대에 자동으로 수집합니다.');
}

function disableDaily() {
  removeTriggers_();
  toast_('매일 자동 수집을 껐습니다.');
}

function removeTriggers_() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'collect')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function fillMakers() {
  const { sheet, col, rows } = readRows_();
  let n = 0;
  rows.filter(r => !r.maker).forEach(r => {
    const maker = guessMaker_(r.key);
    if (!maker || !sameRow_(sheet, col, r)) return;
    sheet.getRange(r.row, col['제조사']).setValue(maker);
    n++;
  });
  toast_(`제조사 ${n}칸을 채웠습니다.`);
}

/* ---------- 수집 ---------- */

function collect() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(1000)) return '';
  try {
    const started = Date.now();
    const { sheet, col, rows } = readRows_();
    const searchCol = col['검색열기(미확인)'];
    if (sheet.getColumnWidth(searchCol) < SEARCH_COL_WIDTH) sheet.setColumnWidth(searchCol, SEARCH_COL_WIDTH);
    rows.sort((a, b) => a.checked - b.checked); // 새 품번·오래된 것부터
    let done = 0, found = 0, failed = 0;
    let failStreak = sketchfabAlive_() ? 0 : 2;

    for (const r of rows) {
      if (Date.now() - started > TIME_LIMIT_MS) break;
      const maker = r.maker || guessMaker_(r.key);
      let models = null; // null = 검색 실패 ("없음"과 구분)
      if (failStreak < 2) {
        try {
          models = searchSketchfab_(r.key, maker);
          failStreak = 0;
        } catch (e) {
          failStreak++;
          console.warn(`${r.key}: ${e.message}`);
        }
      }
      const official = dellGlb_(r.key);
      // 검색하는 동안 사용자가 행을 옮기거나 지웠으면 쓰지 않는다
      if (!sameRow_(sheet, col, r)) continue;
      const count = writeRow_(sheet, col, r, maker, models, official);
      done++;
      if (count) found++;
      if (!models) failed++;
    }
    SpreadsheetApp.flush();
    return `${rows.length}개 중 ${done}개 처리: 링크 있음 ${found}, Sketchfab 오류 ${failed}` +
      (failed ? ' (오류는 다음 실행 때 다시 시도)' : '');
  } finally {
    lock.releaseLock();
  }
}

function writeRow_(sheet, col, r, maker, models, official) {
  const cell = name => sheet.getRange(r.row, col[name]);
  if (!r.maker && maker) cell('제조사').setValue(maker);
  const page = productPage_(r.key);
  if (!r.page && page) cell('제품페이지URL').setValue(page);

  // 링크(검증)은 추가만 한다: 사람이 넣은 링크를 지우지 않기 위해
  const linkCell = cell('링크(검증)');
  const old = linkCell.getRichTextValue();
  const oldText = old ? old.getText() : String(linkCell.getValue());
  const known = official.concat(variants_(r.key.toUpperCase()).flatMap(v => KNOWN[v] || []));
  const fresh = known.concat((models || []).filter(m => !known.some(k => linkId_(k.url) === linkId_(m.url))))
    .filter(m => !oldText.includes(linkId_(m.url)));
  const text = [oldText].concat(fresh.map(m => `${m.url}  ${m.name}`)).filter(String).join('\n');
  if (fresh.length) {
    const rich = SpreadsheetApp.newRichTextValue().setText(text);
    urlSpans_(text).forEach(s => rich.setLinkUrl(s.start, s.end, s.url));
    if (old) {
      old.getRuns().filter(run => run.getLinkUrl())
        .forEach(run => rich.setLinkUrl(run.getStartIndex(), run.getEndIndex(), run.getLinkUrl()));
    }
    linkCell.setRichTextValue(rich.build());
  }

  const links = searchLinks_(r.key, maker);
  const label = links.map(l => l.name).join(LINK_SEP);
  const rich = SpreadsheetApp.newRichTextValue().setText(label);
  let at = 0;
  links.forEach(l => { rich.setLinkUrl(at, at + l.name.length, l.url); at += l.name.length + LINK_SEP.length; });
  const searchCell = cell('검색열기(미확인)');
  const wasTall = String(searchCell.getValue()).includes('\n'); // 예전 버전이 세로로 쌓아 둔 행
  searchCell.setRichTextValue(rich.build());
  if (wasTall) sheet.autoResizeRows(r.row, 1);

  const count = text.split('\n').filter(s => s.trim()).length;
  cell('찾은수').setValue(count);
  cell('상태').setValue(count ? foundLabel_(urlSpans_(text).map(s => downloadable_(s.url, !!models))) : models ? '자동검색 없음' : '오류(재시도 예정)');
  if (models) cell('확인일').setValue(new Date()).setNumberFormat('yyyy-mm-dd hh:mm');
  return count;
}

/* ---------- 시트 읽기 ---------- */

function readRows_() {
  const sheets = SpreadsheetApp.getActiveSpreadsheet().getSheets();
  const head = s => s.getLastColumn() ? s.getRange(1, 1, 1, s.getLastColumn()).getValues()[0].map(v => String(v).trim()) : [];
  let sheet = sheets.find(s => head(s).some(h => h === '품번' || h === '제품명'));
  if (!sheet) {
    sheet = sheets.find(s => s.getLastRow() === 0);
    if (!sheet) throw new Error('1행에 "품번" 또는 "제품명" 열이 있는 시트가 없습니다.');
  }
  const names = head(sheet);
  const missing = HEADERS.filter(h => !names.includes(h));
  if (missing.length) {
    const need = names.length + missing.length - sheet.getMaxColumns();
    if (need > 0) sheet.insertColumnsAfter(sheet.getMaxColumns(), need);
    sheet.getRange(1, names.length + 1, 1, missing.length).setValues([missing]);
    names.push(...missing);
  }
  const col = {};
  HEADERS.forEach(h => { col[h] = names.indexOf(h) + 1; });

  const last = sheet.getLastRow();
  const values = last > 1 ? sheet.getRange(2, 1, last - 1, names.length).getValues() : [];
  const rows = values.map((v, i) => {
    const get = h => v[col[h] - 1];
    return {
      row: i + 2,
      key: rowKey_(get('품번'), get('제품명')),
      maker: String(get('제조사')).trim(),
      page: String(get('제품페이지URL')).trim(),
      checked: new Date(get('확인일') || 0).getTime() || 0,
    };
  }).filter(r => r.key);
  return { sheet, col, rows };
}

function rowKey_(part, name) {
  return String(part).trim() || String(name).trim();
}

function sameRow_(sheet, col, r) {
  return rowKey_(sheet.getRange(r.row, col['품번']).getValue(), sheet.getRange(r.row, col['제품명']).getValue()) === r.key;
}

function toast_(msg) {
  SpreadsheetApp.getActiveSpreadsheet().toast(msg, '3D 수집', 10);
}

/* ---------- 검색 로직 ---------- */

function guessMaker_(key) {
  const k = key.toUpperCase();
  const hit = MAKERS.find(m => m.re.test(k));
  return hit ? hit.name : '';
}

/** 원래 품번 → 옵션 접미사 뺀 품번 → 시리즈 순서. 예: C9500-48Y4C-A → C9500-48Y4C → C9500 */
function variants_(key) {
  const out = [key];
  const short = key.replace(/-(A|E|R|K9|RF|=)$/i, '').replace(/=$/, '');
  out.push(short);
  const family = short.match(/^(?:WS-)?(C\d{4}[A-Z]*)-/i);
  if (family) out.push(family[1]);
  return out.filter((v, i) => out.indexOf(v) === i);
}

/** 품번의 고유 토큰이 모두 모델명에 온전한 단어로 있어야 채택한다 (R760은 R760XS와 다름) */
function isRelevant_(query, maker, model) {
  const tokens = query.toUpperCase().split(/\s+/).filter(t => t && !GENERIC.test(t));
  if (!tokens.some(t => /\d/.test(t))) return false; // SM-CE처럼 숫자가 없으면 자동 판정하지 않는다
  const name = model.name.toUpperCase();
  const hit = tokens.every(t => {
    const body = t.split(/[^A-Z0-9]+/).filter(String).join('[-_ ./]?');
    return new RegExp(`(^|[^A-Z0-9])${body}([^A-Z0-9]|$)`).test(name);
  });
  if (!hit) return false;
  // R550, C9500 같은 짧은 이름은 카메라·공구에도 있어 제조사나 장비 단어를 함께 확인한다
  if (tokens.join('').length > 6) return true;
  const context = [name, model.description, model.tags].join(' ').toUpperCase();
  return IT_CONTEXT.test(context) || (!!maker && context.includes(maker.toUpperCase()));
}

/** 장애 중에는 200으로 답하면서 결과만 0개일 때가 있어, 반드시 나오는 단어로 먼저 확인한다 */
function sketchfabAlive_() {
  try {
    const res = UrlFetchApp.fetch('https://api.sketchfab.com/v3/search?type=models&count=1&q=server', { muteHttpExceptions: true });
    return res.getResponseCode() === 200 && JSON.parse(res.getContentText()).results.length > 0;
  } catch (e) {
    return false;
  }
}

function searchSketchfab_(key, maker) {
  for (const q of variants_(key)) {
    const res = UrlFetchApp.fetch('https://api.sketchfab.com/v3/search?type=models&count=24&q=' + encodeURIComponent(q),
      { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) throw new Error('Sketchfab HTTP ' + res.getResponseCode());
    const hits = JSON.parse(res.getContentText()).results
      .map(m => ({
        name: String(m.name || ''),
        url: String(m.viewerUrl || ''),
        description: String(m.description || ''),
        tags: (m.tags || []).map(t => t.name).join(' '),
      }))
      .filter(m => m.url.startsWith('https://sketchfab.com/') && isRelevant_(q, maker, m))
      .slice(0, 5);
    if (hits.length) return hits;
  }
  return [];
}

/** true = 파일을 받을 수 있음, false = 보기 전용, null = 알 수 없음 */
function downloadable_(url, sketchfabUp) {
  if (/\.(glb|gltf|stl|obj|fbx|step|stp|zip)$/i.test(url)) return true;
  const id = linkId_(url);
  if (id === url || !sketchfabUp) return null;
  try {
    const res = UrlFetchApp.fetch('https://api.sketchfab.com/v3/models/' + id, { muteHttpExceptions: true });
    return res.getResponseCode() === 200 ? JSON.parse(res.getContentText()).isDownloadable === true : null;
  } catch (e) {
    return null;
  }
}

function foundLabel_(flags) {
  if (flags.length && flags.every(f => f === true)) return '찾음(다운로드 가능)';
  if (flags.includes(true)) return '찾음(일부 다운로드 가능)';
  if (flags.length && flags.every(f => f === false)) return '찾음(보기 전용)';
  return '찾음';
}

function dellModel_(key) {
  const m = key.match(/^(?:dell\s+)?(?:emc\s+)?poweredge\s+([a-z]+\d+[a-z0-9]*)$/i);
  return m ? m[1].toLowerCase() : '';
}

/** Dell 판매 페이지의 "View in 3D"가 쓰는 GLB. 파일 이름이 두 가지라 차례로 확인한다 */
function dellGlb_(key) {
  const m = dellModel_(key);
  if (!m) return [];
  for (const kind of ['rack-server', 'server']) {
    const id = `poweredge-${m}-${kind}-AR`;
    const url = `https://content.hmxmedia.com/${id}/gltf/${id}.glb`;
    try {
      // 파일 끝을 넘는 위치를 요청해 내용은 받지 않고 유무만 본다: 있으면 416, 없으면 404
      const res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { Range: 'bytes=999999999-' } });
      if (res.getResponseCode() === 416) return [{ name: 'Dell 공식 GLB', url }];
    } catch (e) {
      console.warn(`${key} GLB: ${e.message}`);
    }
  }
  return [];
}

function productPage_(key) {
  const m = dellModel_(key);
  return m ? `https://www.dell.com/support/product-details/ko-kr/product/poweredge-${m}` : '';
}

function searchLinks_(key, maker) {
  const q = encodeURIComponent(key);
  const google = s => 'https://www.google.com/search?q=' + encodeURIComponent(s);
  const links = [];
  const dell = dellModel_(key);
  // Dell은 자동 접속을 막아 유무를 확인할 수 없다. 3D 가이드가 없는 모델은 일반 자료 화면이 열린다.
  if (dell) links.push({ name: 'Dell 3D', url: productPage_(key) + '/resources/3dguides' });
  const info = MAKERS.find(m => m.name.toLowerCase() === String(maker).toLowerCase());
  if (info) links.push({ name: '공식', url: google(`site:${info.site} "${key}" (3D OR CAD OR STEP OR Visio)`) });
  return links.concat([
    { name: 'Sketchfab', url: `https://sketchfab.com/search?type=models&q=${q}` },
    { name: 'GrabCAD', url: `https://grabcad.com/library?query=${q}` },
    { name: '웹', url: google(`"${key}" (3D model OR STEP OR CAD)`) },
  ]);
}

/** Sketchfab은 같은 모델도 주소 앞부분이 달라질 수 있어 끝의 고유번호로 비교한다 */
function linkId_(url) {
  const m = url.match(/[0-9a-f]{32}$/);
  return m ? m[0] : url;
}

function urlSpans_(text) {
  return [...text.matchAll(/https?:\/\/\S+/g)].map(m => ({ start: m.index, end: m.index + m[0].length, url: m[0] }));
}
