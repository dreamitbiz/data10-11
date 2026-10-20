// 실행: node test/logic.test.mjs   (의존성 없음 — vendor 의 SheetJS 만 씀)
// 실제 작업일보는 아직 받지 않았습니다(기획서 10장 ①). 여기서는 제출 글의 항목대로 만든 작은 가상 표와 가상 샘플 12개월로 검사합니다.
import assert from 'node:assert/strict';
import { createRequire } from 'node:module';
const require = createRequire(import.meta.url);
const L = require('../js/logic.js');
const Sample = require('../js/sample-data.js');
const XLSX = require('../vendor/xlsx.full.min.js');
const E = require('../js/ai-endpoint.js');

let passed = 0;
function test(name, fn) {
  try { fn(); passed++; console.log('  ok  ' + name); }
  catch (e) { console.error('  FAIL ' + name + '\n       ' + e.message); process.exitCode = 1; }
}
const near = (a, b, eps = 1e-9) => assert.ok(Math.abs(a - b) < eps, a + ' ≠ ' + b);

// 제출 글의 작업일보 항목 그대로인 작은 표 (제목 · 빈 줄 · 머리 · 자료 · 합계)
const HEAD = ['작업일자', '작업자', 'Hydro press Main 압력(bar)', '쿠션 압력(bar)', '금형', '작업모델', '소재 메이커', '소재규격', '작업수량', '불량수량'];
const TINY = [
  ['■ 작업일보'], [], HEAD,
  ['2026-01-05', '작업자A', 200, 50, 'D-1', 'M-1', '메이커가', 'STS 0.8t', 1000, 50],
  ['2026-01-05', '작업자B', '210 bar', 52, 'D-2', 'M-2', '메이커나', 'STS 1.0t', '1,000', 10],
  ['2026-01-06', '작업자A', 205, 70, 'D-1', 'M-1', '메이커가', 'STS 0.8t', 500, null],      // 불량 빈칸 → 0
  ['2026-01-06', '작업자A', 205, 70, 'D-1', 'M-1', '메이커가', 'STS 0.8t', 500, null],      // 같은 날 같은 조건 두 번 → 따로 셈
  ['2026-01-07', '작업자B', 200, 50, 'D-2', 'M-2', '메이커나', 'STS 1.0t', 100, 120],       // 불량 > 작업 → 건너뜀
  ['2026-01-07', '작업자B', 200, 50, 'D-2', 'M-2', '메이커나', 'STS 1.0t', 0, 0],           // 작업 0 → 건너뜀
  ['날짜아님', '작업자B', 200, 50, 'D-2', 'M-2', '메이커나', 'STS 1.0t', 100, 1],           // 날짜 못 읽음 → 건너뜀
  [],
  ['합계', null, null, null, null, null, null, null, 3100, 60]
];

console.log('열 찾기');
test('제목·빈 줄 아래 머리행을 찾고 제출 글의 10개 항목을 모두 연결', () => {
  const d = L.detectColumns(TINY);
  assert.equal(d.headerRow, 2);
  ['date', 'worker', 'main', 'cushion', 'die', 'model', 'maker', 'spec', 'qty', 'defect'].forEach((f, i) => assert.equal(d.map[f], i, f));
  assert.deepEqual(d.missing, []);
});
test('열 이름이 달라도 찾음 — 일자·Main 압력·쿠션압력·금형번호·모델·메이커·규격, 단위·괄호 무시', () => {
  const d = L.detectColumns([Sample.HEAD_B, ['2026-04-01', '작업자A', 200, 50, 'D', 'M', 'K', 'S', 100, 1, 1, 0, 0, '']]);
  assert.equal(d.headerRow, 0);
  assert.equal(d.map.date, 0); assert.equal(d.map.main, 2); assert.equal(d.map.cushion, 3); assert.equal(d.map.die, 4);
  assert.equal(d.map.model, 5); assert.equal(d.map.maker, 6); assert.equal(d.map.spec, 7);
  assert.deepEqual(d.typeCols.map(x => x.type), ['Crack', '주름', '기타']);
  assert.equal(L.matchField('Main 압력 (MPa)'), 'main');
  assert.equal(L.matchField('쿠션 설정압'), 'cushion');
  assert.equal(L.matchField('소재 MAKER'), 'maker');
  assert.equal(L.matchField('작업수량(EA)'), 'qty');
  assert.equal(L.matchType('CRACK 수량'), 'Crack');
});
test('두 줄 머리(윗줄 「압력」, 아랫줄 「Main」「쿠션」)도 윗줄을 붙여 찾음', () => {
  const aoa = [[null, null, '압력', null, null, null, null], ['작업일자', '금형', 'Main', '쿠션', '작업수량', '불량수량', '불량유형'], ['2026-01-05', 'D-1', 200, 50, 100, 3, 'Crack']];
  const d = L.detectColumns(aoa);
  assert.equal(d.headerRow, 1); assert.equal(d.groupRow, 0);
  assert.equal(d.map.main, 2); assert.equal(d.map.cushion, 3);
  const p = L.parseSheet(aoa);
  assert.deepEqual(p.records[0].types, { Crack: 3 }, '불량유형 글자 칸 → 그 행 불량 전부를 그 유형으로');
});
test('필수 열이 없으면 알리고 열 연결(덮어쓰기)로 고칠 수 있음', () => {
  const aoa = [['작업일자', '금형', '생산 실적', '불량수량'], ['2026-01-05', 'D-1', 100, 2]];
  const d = L.detectColumns(aoa);
  assert.equal(d.headerRow, -1, '작업수량이 없으면 머리행으로 보지 않음');
  const aoa2 = [['작업일자', '금형', '작업수량', 'NG 개수'], ['2026-01-05', 'D-1', 100, 2]];
  const d2 = L.detectColumns(aoa2);
  assert.deepEqual(d2.missing, ['defect']);
  const d3 = L.detectColumns(aoa2, { defect: 3 });
  assert.deepEqual(d3.missing, []);
  assert.equal(L.parseSheet(aoa2, { overrides: { defect: 3 } }).records[0].defect, 2);
});
test('여러 시트 중 작업일보 시트를 고름', () => {
  const s = L.pickSheet([{ name: '요약', aoa: [['월', '불량률'], ['1월', 0.05]] }, { name: '일보', aoa: TINY }]);
  assert.equal(s.name, '일보');
});

console.log('행 읽기');
test('행 점검 — 단위 붙은 숫자·쉼표 읽기, 빈 불량 = 0, 불량>작업·작업 0·날짜 오류는 건너뜀, 합계 줄 제외', () => {
  const p = L.parseSheet(TINY, { fileName: 't.xlsx' });
  assert.equal(p.records.length, 4);
  assert.equal(p.records[1].main, 210); assert.equal(p.records[1].qty, 1000);
  assert.equal(p.records[2].defect, 0);
  assert.equal(p.skipped, 3);
  assert.equal(p.summary, 1);
  assert.ok(p.warnings.some(w => w.msg.includes('작업수량(100)보다 커서')));
  assert.ok(p.det.warnings.some(w => w.includes('빈 행 2개는 불량 0')));
});
test('같은 날 같은 조건 두 행은 따로 세고(열쇠 #1·#2), 같은 파일을 다시 넣으면 두 번 세지 않음', () => {
  const p = L.parseSheet(TINY);
  assert.notEqual(p.records[2].key, p.records[3].key);
  const m1 = L.mergeRecords([], p.records);
  const m2 = L.mergeRecords(m1.records, L.parseSheet(TINY).records);
  assert.equal(m2.records.length, 4);
  assert.deepEqual(m2.stat, { added: 0, updated: 4 });
});
test('날짜 — 엑셀 일련번호·Date·「2026.01.05(월)」·「1/5」(연도 추정)', () => {
  assert.equal(L.toISO(46027), '2026-01-05');
  assert.equal(L.toISO(new Date('2026-01-05T00:00:00')), '2026-01-05');
  assert.equal(L.toISO('2026.01.05(월)'), '2026-01-05');
  assert.equal(L.toISO('1/5', 2026), '2026-01-05');
  assert.equal(L.toISO('2026-02-30'), '');
  assert.equal(L.toNum('1,200개'), 1200); assert.equal(L.toNum('12.5 MPa'), 12.5); assert.ok(isNaN(L.toNum('없음')));
});

console.log('집계');
test('불량률은 작업량 가중(합계 ÷ 합계) — 행 불량률의 평균이 아님', () => {
  const recs = L.parseSheet(TINY).records;
  const a = L.aggregate(recs);
  assert.equal(a.qty, 3000); assert.equal(a.cnt, 60);
  near(a.rate, 0.02);
  const meanOfRates = recs.reduce((s, r) => s + r.defect / r.qty, 0) / recs.length;
  assert.ok(Math.abs(meanOfRates - a.rate) > 0.001, '평균과 달라야 이 검사가 뜻이 있음');
  const g = L.groupBy(L.buildContext(recs), 'die', 'all', 'rate');
  assert.equal(g.rows[0].key, 'D-1'); near(g.rows[0].rate, 50 / 2000); near(g.rows[1].rate, 10 / 1000);
  near(g.rows[0].excess, 50 - 2000 * 0.02);
});
test('계절·월 — 12~2월 겨울, 월별 추이와 목표 초과 표시', () => {
  assert.deepEqual(['2026-01-05', '2026-03-01', '2026-06-30', '2026-09-01', '2025-12-31'].map(L.seasonOf), ['겨울', '봄', '여름', '가을', '겨울']);
  const ctx = L.buildContext(L.parseSheet(TINY).records, { settings: { target: 0.015 } });
  const t = L.trend(ctx, 'month');
  assert.equal(t.length, 1); assert.equal(t[0].key, '2026-01'); assert.equal(t[0].overTarget, true);
  const d = L.trend(ctx, 'day', 'all', '2026-01');
  assert.deepEqual(d.map(x => x.key), ['2026-01-05', '2026-01-06']);
  near(d[1].rate, 0);
});
test('압력 구간 — 같은 폭 구간, 정상 범위(설정) 아래·안·위', () => {
  const b = L.makeBins([41, 49, 55, 66, 74], 10);
  assert.equal(b.step, 5); assert.equal(b.start, 40);
  assert.equal(L.binOf(b, 66), 65); assert.equal(L.binOf(b, 65), 65); assert.equal(L.binOf(b, 64.9), 60);
  const ctx = L.buildContext(L.parseSheet(TINY).records, { settings: { cushionMin: 45, cushionMax: 60 } });
  const g = L.groupBy(ctx, 'cushionRange');
  assert.deepEqual(g.rows.map(r => r.key), ['in', 'above']);
  assert.equal(g.rows[1].qty, 1000);
  assert.equal(L.dimAvailable(L.buildContext(L.parseSheet(TINY).records), 'cushionRange'), false, '범위를 안 넣으면 그 기준은 없음');
});
test('표본 적음 — 작업량·행 기준', () => {
  const ctx = L.buildContext(L.parseSheet(TINY).records, { settings: { minQty: 1500, minRows: 2 } });
  const g = L.groupBy(ctx, 'die');
  assert.deepEqual(g.rows.map(r => [r.key, r.small]), [['D-1', false], ['D-2', true]]);
});
test('윌슨 구간 — 작업량이 적으면 넓고, 많으면 좁음', () => {
  const a = L.wilson(5, 100), b = L.wilson(500, 10000);
  assert.ok(a.lo < 0.05 && a.hi > 0.05 && b.lo < 0.05 && b.hi > 0.05);
  assert.ok((a.hi - a.lo) > 5 * (b.hi - b.lo));
});

console.log('금형 보수 이력');
test('붙여 넣기 글 읽기 — 머리 줄 건너뛰기, 탭·쉼표, 잘못된 줄 번호, 같은 이력 하나로', () => {
  const r = L.parseMaintText('금형\t일자\t구분\t내용\nD-1\t2026-01-06\t보수\tR부 연마\nD-1,2026-01-06,보수\nD-2\t어제\t교체\n\nD-2\t2026/02/01\t교체');
  assert.equal(r.items.length, 2);
  assert.deepEqual(r.bad, [4]);
  assert.equal(r.items[1].kind, '교체'); assert.equal(r.items[1].date, '2026-02-01');
});
test('누적 작업량 — 보수일 작업부터 0, 이력보다 앞선 행은 시작점 모름', () => {
  const recs = L.parseSheet(TINY).records; // D-1: 01-05 1000, 01-06 500, 01-06 500
  const w = L.computeWear(recs, [{ die: 'D-1', date: '2026-01-06', kind: '보수' }]);
  const d1 = recs.filter(r => r.die === 'D-1');
  assert.equal(w[d1[0].key].known, false);
  assert.deepEqual([w[d1[1].key].cum, w[d1[2].key].cum], [0, 500]);
  assert.equal(w[d1[1].key].known, true);
  assert.equal(w[recs.find(r => r.die === 'D-2').key].known, false, '이력 없는 금형');
});

console.log('가상 샘플 12개월 — 심어 둔 패턴을 찾는가');
const SB = Sample.build();
let SRECS = [];
for (const f of SB.files) {
  // 앱과 같은 길: 엑셀 통합문서로 만들었다가 다시 읽기
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(f.aoa), '작업일보');
  const back = XLSX.read(XLSX.write(wb, { bookType: 'xlsx', type: 'array' }), { type: 'array', cellDates: true });
  const p = L.parseSheet(XLSX.utils.sheet_to_json(back.Sheets['작업일보'], { header: 1, raw: true, defval: null }), { fileName: f.fileName });
  assert.equal(p.warnings.length, 0, f.fileName + ' 경고');
  SRECS = L.mergeRecords(SRECS, p.records).records;
}
const CTX = L.buildContext(SRECS, { maint: SB.maint });
const AN = L.analyze(CTX, 'all');
test('샘플 — 12개 파일 1,130행 모두, 빠진 달 없음, 불량 합계가 원본과 같음', () => {
  assert.equal(SRECS.length, SB.rows.length);
  assert.equal(L.monthCoverage(SRECS).missing.length, 0);
  assert.equal(L.monthsOf(SRECS).length, 12);
  assert.equal(L.aggregate(SRECS).defect, SB.rows.reduce((s, r) => s + r.defect, 0));
  assert.ok(AN.overall.rate > 0.04 && AN.overall.rate < 0.065, '제출 글의 「약 5%」 수준: ' + AN.overall.rate);
});
const hotText = AN.hot.list.map(h => L.condText(h.parts));
test('심어 둔 ① 겨울 × 소재사B 를 조합으로 찾음(둘 각각보다 높음)', () => {
  assert.ok(hotText.includes('계절 겨울 × 소재 메이커 소재사B'), hotText.join(' / '));
  const winterB = AN.hot.list.find(h => L.condText(h.parts) === '계절 겨울 × 소재 메이커 소재사B');
  assert.ok(winterB.agg.rate > AN.dims.season.rows.find(r => r.key === '겨울').rate * 1.2);
});
test('심어 둔 ② 쿠션 압력 65 이상 구간을 찾음 — Crack 으로 보면 더 뚜렷', () => {
  assert.ok(AN.hot.list.some(h => h.parts.length === 1 && h.parts[0].dim === 'cushion' && h.parts[0].key >= 65));
  const crack = L.analyze(CTX, 'Crack');
  const c = crack.dims.cushion.rows.find(r => +r.key === 70), n = crack.dims.cushion.rows.find(r => +r.key === 50);
  assert.ok(c.rate > n.rate * 2, 'Crack: 70~75 ' + c.rate + ' vs 50~55 ' + n.rate);
});
test('심어 둔 ③ 금형 DIE-B01 마모 — 누적 작업량이 늘수록 오르고, 보수하면 떨어짐', () => {
  const b01 = AN.dies.find(d => d.die === 'DIE-B01');
  const rates = b01.curve.filter(c => !c.small).map(c => c.rate);
  for (let i = 1; i < rates.length; i++) assert.ok(rates[i] > rates[i - 1], '누적 구간마다 오름: ' + rates.join(', '));
  assert.ok(b01.threshold != null, '보수 직후보다 1.3배 넘는 구간');
  const eff = AN.maint.filter(m => m.die === 'DIE-B01' && m.enough);
  assert.ok(eff.filter(m => m.change < 0).length >= 3, '보수 뒤 내려감: ' + eff.map(m => m.change).join(', '));
  const others = AN.dies.filter(d => d.die !== 'DIE-B01' && d.curve.length);
  others.forEach(d => assert.equal(d.threshold, null, d.die + ' 은 마모 패턴 없음'));
});
test('대조군 — Main 압력은 홀로 걸리면 반드시 「겹침」(금형)이 붙음, 작업자는 걸리지 않음', () => {
  AN.hot.list.filter(h => h.parts.some(p => p.dim === 'main')).forEach(h => {
    assert.ok(h.overlap.some(o => o.dim === 'die' && o.label === 'DIE-B01'), L.condText(h.parts) + ' 겹침 없음');
  });
  assert.ok(!AN.hot.list.some(h => h.parts.length === 1 && h.parts[0].dim === 'worker'));
});
test('같은 행 묶음(금형=모델=규격 1:1)은 한 번만 — 나머지는 「같은 조건」으로', () => {
  const sigs = AN.hot.list.map(h => h.agg.rows + '|' + h.agg.qty + '|' + h.agg.cnt);
  assert.equal(new Set(sigs).size, sigs.length);
  assert.ok(!hotText.some(t => t.includes('작업모델 SMP-H210') && t.includes('겨울')), '겨울 × 모델은 겨울 × 금형과 같은 행이라 빠짐');
});
test('불량이 몰린 조건 거름망 — 기준을 올리면 줄고, 근거 숫자가 맞음', () => {
  const strict = L.findHotspots(L.buildContext(SRECS, { maint: SB.maint, settings: { minLift: 1.8 } }), 'all');
  assert.ok(strict.total < AN.hot.total && strict.total > 0);
  strict.list.forEach(h => assert.ok(h.agg.lift >= 1.8 && !h.agg.small));
  const h = AN.hot.list[0];
  near(h.agg.excess, h.agg.cnt - h.agg.qty * AN.overall.rate, 1e-6);
  assert.match(L.hotEvidence(h, AN.hot.overall), /작업 [\d,]+개 중 불량 [\d,]+개\([\d.]+%\) — 전체 [\d.]+%의 [\d.]+배/);
});
test('두 조건 조합은 「조합만의 효과」만 — 두 조건 각각보다 pairGain 배 이상, 하한도 더 높음', () => {
  const S0 = CTX.S, single = {};
  Object.keys(L.DIMS).forEach(d => { if (L.dimAvailable(CTX, d)) L.groupBy(CTX, d).rows.forEach(r => { single[d + '=' + r.key] = r.rate; }); });
  const all = L.findHotspots(CTX, 'all', 999).list.filter(h => h.parts.length === 2);
  assert.ok(all.length > 0);
  all.forEach(h => {
    const parent = Math.max(...h.parts.map(p => single[p.dim + '=' + p.key]));
    assert.ok(h.agg.rate >= parent * S0.pairGain - 1e-12 && h.agg.lo > parent, L.condText(h.parts) + ' ' + h.agg.rate + ' vs ' + parent);
  });
});
test('교차표 — 계절 × 소재 메이커의 칸 합계 = 전체', () => {
  const ct = L.crossTab(CTX, 'season', 'maker');
  let q = 0; ct.rows.forEach(r => ct.cols.forEach(c => { const a = ct.cell(r.key, c.key); if (a) q += a.qty; }));
  assert.equal(q, AN.overall.qty);
  assert.deepEqual(ct.rows.map(r => r.key), ['봄', '여름', '가을', '겨울']);
});
test('기간 거르기 — 누적 작업량은 기간 앞 작업까지 세어 같은 값', () => {
  const part = L.buildContext(SRECS, { maint: SB.maint, from: '2026-03-01', to: '2026-03-31' });
  const r = part.recs.find(x => x.die === 'DIE-B01' && x.date === '2026-03-10');
  const full = CTX.recs.find(x => x.key === r.key);
  assert.equal(r.wear, full.wear);
  assert.ok(part.recs.every(x => x.date >= '2026-03-01' && x.date <= '2026-03-31'));
});

console.log('AI 프롬프트 · 가리기');
const AL = L.assignAllAliases({}, SRECS);
const INFO = L.buildAiPromptInfo(AN, AL);
test('가리기 — 금형·모델·메이커·작업자 이름이 프롬프트에 없고, 숫자는 그대로', () => {
  ['DIE-', 'SMP-', '소재사', '작업자A', '작업자B'].forEach(x => assert.ok(!INFO.prompt.includes(x), x + ' 가 남음'));
  assert.deepEqual(INFO.leaks, []);
  assert.ok(INFO.prompt.includes(AL.maker['소재사B']), '메이커 별칭');
  const plain = L.buildAiPrompt(AN);
  assert.ok(plain.includes('DIE-B01'));
  const nums = s => s.replace(/(금형|모델|메이커|작업자|로트)\d+/g, 'X').replace(/\n금형·모델[^\n]*/, '').match(/\d[\d,.]*/g).join(' ');
  assert.equal(nums(INFO.prompt), nums(plain.replace(/DIE-[A-Z]\d+|SMP-[A-Z]\d+|소재사[A-C]|작업자[A-E]/g, 'X')));
});
test('프롬프트 — 사실만·추정 표시·목표·4M 요청이 들어 있음', () => {
  assert.match(INFO.prompt, /숫자를 새로 만들거나 바꾸지 말아줘/);
  assert.match(INFO.prompt, /「추정」/);
  assert.match(INFO.prompt, /목표 불량률 2%/);
  assert.match(INFO.prompt, /4M/);
  assert.match(INFO.prompt, /겹침: 이 조건 작업의 \d+%가 금형\d/);
  assert.ok(!/비고|첫 작업/.test(INFO.prompt.split('[사실]')[1]), '비고(자유 글)는 넣지 않음');
});
test('별칭 — 같은 값은 늘 같은 별칭, 새 값만 다음 번호', () => {
  const a1 = L.assignAliases({}, 'die', ['B', 'A']);
  assert.deepEqual(a1, { A: '금형1', B: '금형2' });
  const a2 = L.assignAliases({ die: a1 }, 'die', ['C', 'A']);
  assert.deepEqual(a2, { A: '금형1', B: '금형2', C: '금형3' });
});
test('AI 답 되돌리기 — 별칭 → 원래 이름, 「금형 3개」「금형3개」는 그대로', () => {
  const ans = AL.die['DIE-B01'] + ' 보수 주기 확인, ' + AL.maker['소재사B'] + ' 겨울 로트 확인. 금형 3개, 금형3개는 그대로.';
  const back = L.unmaskText(ans, AL);
  assert.ok(back.startsWith('DIE-B01 보수 주기 확인, 소재사B 겨울 로트 확인.'), back);
  assert.ok(back.endsWith('금형 3개, 금형3개는 그대로.'));
});
test('안전망 — 남은 이름을 찾음, 더 긴 다른 이름 속은 아님', () => {
  assert.deepEqual(L.findLeaks('DIE-B01 확인, DIE-B012 는 다름', { die: { 'DIE-B01': '금형1', 'DIE-A01': '금형2' } }), ['DIE-B01']);
  assert.deepEqual(L.findLeaks('DIE-B012 만', { die: { 'DIE-B01': '금형1' } }), []);
  assert.deepEqual(L.findLeaks('수량 12', { die: { '12': '금형1' } }), [], '짧은 숫자 이름은 숫자와 헷갈려 검사하지 않음');
});

console.log('보고서 · 내보내기 · 저장');
test('보고서 — 총괄·월별·금형·소재·조건·보수 절, AI 의견은 넣을 때만', () => {
  const t = L.buildReport(AN);
  ['1. 총괄', '2. 월별 불량률', '3. 금형·소재별', '4. 불량이 몰린 조건', '5. 금형 보수·교체'].forEach(s => assert.ok(t.includes(s), s));
  assert.ok(!t.includes('6. AI'));
  assert.ok(L.buildReport(AN, '요약: 확인 필요').includes('6. AI 분석 의견'));
  assert.ok(t.includes('전 기록 없음(데이터 시작 전)'));
});
test('엑셀 표 — 묶음표 행 수·전체 줄, 행 목록 유형 칸', () => {
  const g = AN.dims.die;
  const aoa = L.groupToAoa(g);
  assert.equal(aoa.length, 2 + g.rows.length + 1);
  assert.equal(aoa[aoa.length - 1][3], AN.overall.qty);
  const ra = L.recordsToAoa(SRECS.slice(0, 3));
  assert.deepEqual(ra[0].slice(12, 15), ['Crack', '주름', '기타']);
  assert.equal(L.trendToAoa(AN.months, 't').length, 14);
});
test('설정 정리 — 잘못된 값은 기본값, 범위 뒤바뀌면 바로잡음', () => {
  const s = L.cleanSettings({ target: 'x', mainMin: 250, mainMax: 200, minQty: -5, cushionMin: '' });
  assert.equal(s.target, 0.02); assert.equal(s.mainMin, 200); assert.equal(s.mainMax, 250);
  assert.equal(s.minQty, L.DEFAULT_SETTINGS.minQty); assert.equal(s.cushionMin, null);
});
test('저장 형식 — 되살리기, 잘못된 행·별칭 버림, 가리기 기본 켬', () => {
  const db = L.restoreDb({ records: [{ date: '2026-01-05', die: 'D', qty: 10, defect: 1 }, { date: '', die: 'X', qty: 1 }], maint: [{ die: 'D', date: '2026-01-01' }, { die: '', date: 'x' }], aliases: { die: { D: '금형1', E: 7 } } });
  assert.equal(db.records.length, 1); assert.ok(db.records[0].key);
  assert.equal(db.maint.length, 1); assert.deepEqual(db.aliases.die, { D: '금형1' });
  assert.equal(db.mask, true); assert.equal(L.restoreDb({ mask: false }).mask, false);
});

console.log('AI 연결 설정 (선택 기능)');
test('주소 정리·점검·요청 — 키는 넣을 때만 머리글, https 페이지에서 http 주소 막음', () => {
  assert.equal(E.normalizeBaseUrl('https://x.example/v1/chat/completions/'), 'https://x.example/v1');
  assert.ok(E.validateConfig({ baseUrl: 'http://10.0.0.5/v1', model: 'm' }, 'https:').errors.length);
  assert.equal(E.validateConfig({ baseUrl: 'http://10.0.0.5/v1', model: 'm' }, 'file:').errors.length, 0);
  const req = E.buildChatRequest({ baseUrl: 'https://x/v1', model: 'm' }, E.promptMessages('hi'));
  assert.equal(req.init.headers.Authorization, undefined);
  assert.equal(E.buildChatRequest({ baseUrl: 'https://x/v1', model: 'm', apiKey: 'k' }, []).init.headers.Authorization, 'Bearer k');
  assert.equal(E.toStored({ baseUrl: 'https://x/v1', model: 'm', apiKey: 'k', remember: false }).apiKey, '', '기억 끄면 키 저장 안 함');
  assert.equal(E.parseChatResponse({ choices: [{ message: { content: '답' } }] }), '답');
});

console.log('\n' + passed + '개 통과' + (process.exitCode ? ' — 실패 있음' : ''));
