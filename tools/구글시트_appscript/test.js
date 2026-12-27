// 실행: node test.js  (구글 서비스는 가짜로 대신해 CBT3D.gs 를 그대로 돌린다)
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const vm = require('vm');

const HEAD = ['No.', '제조사', '제품명', '품번', '제품페이지URL', '상태', '찾은수', '링크(검증)', '검색열기(미확인)', '확인일', '작업', '비고'];
const PARTS = {
  'PowerEdge R760': 'Dell', 'PowerEdge R660XS': 'Dell', '450-ALML': 'Dell', 'PowerEdge R550': 'Dell', 'Y26KX': '',
  'C8300-1N1S-6T': 'Cisco', 'PWR-CC1-250WAC': 'Cisco', 'C9500-48Y4C-A': 'Cisco', 'C9K-PWR-650WAC-R': 'Cisco',
  'C9K-T1-FANTRAY': 'Cisco', 'BLUEMAX IPS 2000': 'SECUI', 'C9200L-24T-4G-A': 'Cisco', 'PWR-C5-125WAC': 'Cisco',
  'SM-CE': '', 'BLUEMAX NGF 310': 'SECUI', 'PRIMERGY RX1330': 'Fujitsu', 'S26113-F627-L10': 'Fujitsu',
  'C8200L-1N-4T': 'Cisco', 'ETERNUS HB1200': 'Fujitsu', 'XipLink XA-30K': 'XipLink', 'XipLink XA-1K': 'XipLink',
};

const rich = (text, links = []) => ({
  getText: () => text,
  getRuns: () => links.map(l => ({ getLinkUrl: () => l[2], getStartIndex: () => l[0], getEndIndex: () => l[1] })),
  links,
});

function load(grid, fetch) {
  const sheet = {
    getLastRow: () => grid.length,
    getLastColumn: () => (grid[0] || []).length,
    getMaxColumns: () => 26,
    getColumnWidth: () => sheet.width || 100,
    setColumnWidth: (c, w) => { sheet.width = w; },
    autoResizeRows: r => { grid.resized = (grid.resized || []).concat(r); },
    getRange: (r, c, h = 1, w = 1) => {
      const range = {
        getValue: () => { const v = (grid[r - 1] || [])[c - 1] ?? ''; return v.getText ? v.getText() : v; },
        getValues: () => Array.from({ length: h }, (_, i) => Array.from({ length: w }, (_, j) => {
          const v = (grid[r - 1 + i] || [])[c - 1 + j] ?? ''; return v.getText ? v.getText() : v;
        })),
        setValue: v => { grid[r - 1][c - 1] = v; return range; },
        setValues: vs => { vs.forEach((row, i) => { grid[r - 1 + i] = grid[r - 1 + i] || []; row.forEach((v, j) => { grid[r - 1 + i][c - 1 + j] = v; }); }); return range; },
        setNumberFormat: () => range,
        getRichTextValue: () => { const v = grid[r - 1][c - 1] ?? ''; return v.getText ? v : rich(String(v)); },
        setRichTextValue: v => { grid[r - 1][c - 1] = v; return range; },
      };
      return range;
    },
  };
  const ctx = vm.createContext({
    console: { warn() {} }, Date, encodeURIComponent,
    UrlFetchApp: { fetch },
    LockService: { getDocumentLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    SpreadsheetApp: {
      flush() {},
      getActiveSpreadsheet: () => ({ getSheets: () => [sheet], toast() {} }),
      newRichTextValue: () => {
        let text = ''; const links = [];
        const b = { setText: t => { text = t; return b; }, setLinkUrl: (s, e, u) => { assert(s < e && e <= text.length); links.push([s, e, u]); return b; }, build: () => rich(text, links) };
        return b;
      },
    },
  });
  vm.runInContext(fs.readFileSync(path.join(__dirname, 'CBT3D.gs'), 'utf8'), ctx);
  return ctx;
}

const reply = (code, results = []) => ({ getResponseCode: () => code, getContentText: () => JSON.stringify({ results }) });
const newGrid = () => [HEAD.slice(), ...Object.keys(PARTS).map(p => HEAD.map(h => h === '제품명' ? p : ''))];
const at = (grid, row, h) => { const v = grid[row][grid[0].indexOf(h)]; return v && v.getText ? v.getText() : v; };
const model = (name, id, tags = []) => ({ name, viewerUrl: 'https://sketchfab.com/3d-models/' + id, tags: tags.map(t => ({ name: t })) });

// 제조사 추정: 실제 시트의 21개 품번
const ctx = load([], () => reply(200));
for (const [p, m] of Object.entries(PARTS)) assert.strictEqual(ctx.guessMaker_(p), m, p);
assert.strictEqual(ctx.guessMaker_('HPE ProLiant DL380 Gen10'), 'HPE');
assert.strictEqual(ctx.guessMaker_('ThinkSystem SR650'), 'Lenovo');

// 변형 품번
assert.deepStrictEqual([...ctx.variants_('C9500-48Y4C-A')], ['C9500-48Y4C-A', 'C9500-48Y4C', 'C9500']);
assert.deepStrictEqual([...ctx.variants_('PowerEdge R760')], ['PowerEdge R760']);

// 관련도 필터
const rel = (q, maker, name, tags = '') => ctx.isRelevant_(q, maker, { name, description: '', tags });
assert(rel('PowerEdge R760', 'Dell', 'Dell R760 rack server'));
assert(!rel('PowerEdge R760', 'Dell', 'Dell PowerEdge R760XS'), '다른 모델');
assert(!rel('PowerEdge R550', 'Dell', 'Welding machine R550'), '용접기');
assert(!rel('BLUEMAX IPS 2000', 'SECUI', 'Truck 2000'));
assert(rel('C9500-48Y4C', 'Cisco', 'Cisco C9500 48Y4C'));
assert(!rel('SM-CE', '', 'SM-CE thing'));

// 정상 수집: 맞는 모델만 채택, 사용자 칸은 보존
{
  const g = newGrid();
  g[1][HEAD.indexOf('비고')] = '메모';
  g[1][HEAD.indexOf('링크(검증)')] = rich('내 자료', [[0, 4, 'https://example.com/mine']]);
  g[2][HEAD.indexOf('제조사')] = '직접입력';
  const run = load(g, url => reply(200, url.endsWith('q=server') ? [model('server', 's')] : url.includes('R760') ? [model('Dell PowerEdge R760', 'a'), model('Welder R760', 'b')] : []));
  run.collect();
  assert.strictEqual(at(g, 1, '링크(검증)'), '내 자료\nhttps://sketchfab.com/3d-models/a  Dell PowerEdge R760');
  assert(g[1][HEAD.indexOf('링크(검증)')].links.some(l => l[2] === 'https://example.com/mine'), '사람이 넣은 링크 유지');
  assert.strictEqual(at(g, 1, '찾은수'), 2);
  assert.strictEqual(at(g, 1, '비고'), '메모');
  assert.strictEqual(at(g, 2, '제조사'), '직접입력');
  assert.strictEqual(at(g, 5, '상태'), '자동검색 없음');
  assert(g.slice(1).every(r => r[HEAD.indexOf('확인일')] instanceof Date));
  run.collect();
  assert.strictEqual(at(g, 1, '찾은수'), 2, '두 번 돌려도 중복 없음');
}

// Sketchfab 장애(504, 또는 200인데 0개): "없음"으로 적지 않고 품번마다 부르지 않는다
for (const down of [() => reply(504), () => reply(200), () => { throw new Error('timeout'); }]) {
  const g = newGrid();
  let calls = 0;
  g[1][HEAD.indexOf('검색열기(미확인)')] = rich('Sketchfab\nGrabCAD');
  load(g, url => { if (url.includes('sketchfab')) calls++; return down(); }).collect();
  assert.strictEqual(calls, 1);
  const row = p => 1 + Object.keys(PARTS).indexOf(p);
  assert.strictEqual(at(g, row('C9500-48Y4C-A'), '찾은수'), 2);
  assert.strictEqual(at(g, row('C8300-1N1S-6T'), '상태'), '찾음');
  assert.strictEqual(g.slice(1).filter(r => r[HEAD.indexOf('상태')] === '오류(재시도 예정)').length, 19);
  assert(g.slice(1).every(r => !r[HEAD.indexOf('확인일')]), '장애 땐 확인일을 남기지 않아 다음에 먼저 재시도');
  assert.strictEqual(at(g, 1, '제조사'), 'Dell');
  assert.strictEqual(at(g, 1, '검색열기(미확인)'), 'Dell 3D · 공식 · Sketchfab · GrabCAD · 웹');
  assert.strictEqual(at(g, row('SM-CE'), '검색열기(미확인)'), 'Sketchfab · GrabCAD · 웹');
  const cell = g[1][HEAD.indexOf('검색열기(미확인)')];
  assert.deepStrictEqual(cell.links.map(l => cell.getText().slice(l[0], l[1])), ['Dell 3D', '공식', 'Sketchfab', 'GrabCAD', '웹']);
  assert.deepStrictEqual(g.resized, [2], '예전에 높아진 행만 높이를 줄인다');
}

// Dell 공식 GLB: 파일 이름 두 가지를 모두 찾고, Sketchfab이 멈춰도 채운다
{
  const g = newGrid();
  const have = ['poweredge-r760-rack-server-AR.glb', 'poweredge-r660xs-server-AR.glb'];
  load(g, url => have.some(f => url.endsWith(f)) ? reply(416) : reply(404)).collect();
  assert(at(g, 1, '링크(검증)').endsWith('/poweredge-r760-rack-server-AR.glb  Dell 공식 GLB'));
  assert(at(g, 2, '링크(검증)').endsWith('/poweredge-r660xs-server-AR.glb  Dell 공식 GLB'));
  assert.strictEqual(at(g, 1, '상태'), '찾음(다운로드 가능)');
  assert.strictEqual(at(g, 4, '찾은수'), 0, '파일이 없으면 넣지 않는다');
}

// 주소 앞부분만 다른 같은 Sketchfab 모델은 한 번만 넣는다
{
  const g = newGrid();
  const same = model('C8300-1N1S-6T', 'none-d1e10fe4a414462fa0d64c0696b421ce');
  const run = load(g, url => reply(200, url.endsWith('q=server') || url.includes('C8300-1N1S-6T') ? [same] : []));
  run.collect();
  run.collect();
  assert.strictEqual(at(g, 1 + Object.keys(PARTS).indexOf('C8300-1N1S-6T'), '찾은수'), 1);
}

// 다운로드 가능과 보기 전용을 상태에 나눠 적고, 모르면 단정하지 않는다
{
  assert.strictEqual(ctx.foundLabel_([true, true]), '찾음(다운로드 가능)');
  assert.strictEqual(ctx.foundLabel_([true, false]), '찾음(일부 다운로드 가능)');
  assert.strictEqual(ctx.foundLabel_([false, null]), '찾음');
  assert.strictEqual(ctx.foundLabel_([]), '찾음');
  for (const [code, flag, want] of [[200, false, '찾음(보기 전용)'], [200, true, '찾음(다운로드 가능)'], [504, false, '찾음']]) {
    const g = newGrid();
    load(g, url => url.includes('/v3/models/')
      ? { getResponseCode: () => code, getContentText: () => JSON.stringify({ isDownloadable: flag }) }
      : reply(200, url.endsWith('q=server') ? [model('server', 's')] : [])).collect();
    assert.strictEqual(at(g, 1 + Object.keys(PARTS).indexOf('C8300-1N1S-6T'), '상태'), want);
  }
}

// 빈 시트는 헤더를 만든다
{
  const g = [];
  load(g, () => reply(200)).collect();
  assert.strictEqual(g[0].join(), '품번,제품명,제조사,제품페이지URL,상태,찾은수,링크(검증),검색열기(미확인),확인일');
}

console.log('모두 통과');
