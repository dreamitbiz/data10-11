// 일부러 깨뜨려 검사가 잡는지(전역 규칙 §5.5): node scripts/break-check.mjs  [--browser]
// 원본은 이 스크립트 변수에만 두고 finally 로 되돌립니다(공용 폴더에 사본을 두지 않음 — 1단계 사고 교훈).
// --browser 를 주면 app.js 를 깨뜨린 것은 scripts/check-browser.mjs 로 잽니다(PLAYWRIGHT_CORE 필요).
import fs from 'node:fs'; import path from 'node:path'; import { fileURLToPath } from 'node:url'; import { execSync } from 'node:child_process';
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const breaks = [
  // [이름, 파일, 찾을 글, 바꿀 글, 잴 것(node|browser)]
  ['「최근 N개월」을 예전처럼 N×30.4일 빼기', 'js/logic.js', "var y = +to.slice(0, 4), m = +to.slice(5, 7) - (n - 1);\n    while (m < 1) { m += 12; y--; }\n    return y + '-' + pad(m) + '-01';", "return addDays(to, -Math.round(n * 30.4) + 1);", 'node'],
  ['옛 판 자료를 알아보지 못함(행의 판 안 봄)', 'js/logic.js', "if (!(Number(r.pv) >= PARSER_VERSION)) out.oldRows++;", "", 'node'],
  ['파일 목록만 보고 판단(다시 넣어 남은 옛 행 놓침)', 'js/logic.js', "out.stale = out.oldRows > 0;", "out.stale = out.oldFiles.length > 0;", 'node'],
  ['행에 열 읽기 판을 안 적음', 'js/logic.js', "res.records.forEach(function (r) { r.pv = PARSER_VERSION; });", "", 'node'],
  ['칸 출처를 머리 글 대신 첫 머리로', 'js/logic.js', "head: (det.headers && det.headers[c]) || ''", "head: (det.headers && det.headers[0]) || ''", 'node'],
  ['app.js 판만 올리고 logic.js 는 그대로', 'js/app.js', "var APP_VERSION = '", "var APP_VERSION = 'x", 'node'],
  ['빠른 기간 단추를 예전 계산으로(app.js)', 'js/app.js', "var f0 = months ? L.monthsBackStart(r.to, months) : r.from;", "var f0 = months ? L.addDays(r.to, -Math.round(months * 30.4) + 1) : r.from;", 'browser'],
  ['판이 섞여도 그대로 계산(판 맞추기 빼기)', 'js/app.js', "if (mixed.length || !S || !C || !AIP) {", "if (false) {", 'browser'],
  ['옛 판 알림 빼기', 'js/app.js', "add(main, staleBanner());", "", 'browser'],
  ['같은 이름 파일을 다시 넣어도 옛 파일 기록을 남김', 'js/app.js', "db.files = db.files.filter(function (f) { return f.name !== it.fileName; });", "", 'browser']
];
const browser = process.argv.includes('--browser');
const res = [];
for (const [name, file, a, b, how] of breaks) {
  if (how === 'browser' && !browser) { res.push([name, '(--browser 때만)']); continue; }
  const F = path.join(ROOT, file), orig = fs.readFileSync(F, 'utf8');
  if (!orig.includes(a)) { res.push([name, '바꿀 곳을 못 찾음']); continue; }
  try {
    fs.writeFileSync(F, orig.replace(a, b));
    let out = '';
    const cmd = how === 'node' ? 'node test/logic.test.mjs' : 'node scripts/check-browser.mjs';
    try { out = execSync(cmd, { cwd: ROOT, encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'], maxBuffer: 64 << 20 }); } catch (e) { out = (e.stdout || '') + (e.stderr || ''); }
    const fails = out.split('\n').filter(l => /FAIL/.test(l));
    if (!/개 통과|검사 \d+개/.test(out)) { res.push([name, '검사가 돌지 않음 — ' + out.trim().split('\n').pop().slice(0, 80)]); continue; }
    res.push([name, fails.length ? '잡힘 — 실패 ' + fails.length + '개: ' + fails[0].trim().slice(0, 90) : '못 잡음!']);
  } finally { fs.writeFileSync(F, orig); }
}
res.forEach(r => console.log(r[0].padEnd(34), r[1]));
console.log('원복 확인: git diff 로 이 스크립트 실행 전과 같은지 보세요');
