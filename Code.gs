/**
 * 院級共通評核教師問卷｜德懷術共識平台　後端(Google Apps Script)
 * 版本：2026-12-09
 *
 * 這份程式要放在「綁定試算表」的 Apps Script 裡(試算表 → 擴充功能 → Apps Script)。
 * 不放進 GitHub。
 *
 * 每次改這份程式都記得三個習慣：
 *   1. 改程式前先備份(整份複製到記事本或另存一份)。
 *   2. 部署時選「部署 → 管理部署作業 → 編輯(鉛筆) → 版本：新版本」，網址才不會變。
 *   3. 部署完打開網址，確認畫面出現 {"success":true}。
 */

/* ===== 基本設定 ===== */
const SHEETS = {
  SET: '設定', EXP: '專家名單', ITEM: '題目', RATE: '評分', CMT: '意見',
  SCALE: '量尺', OVER: '整體意見', RES: '結果', THEME: '三件事', LOG: '紀錄'
};
const HEAD = {
  '設定': ['項目', '值', '說明'],
  '專家名單': ['個人代碼', '姓名', '人事號', '職類', '專屬連結', '第一輪狀態', '第一輪送出時間', '第二輪狀態', '第二輪送出時間', '最後暫存時間'],
  '題目': ['輪次', '題號', '面向', '題目名稱', '題目文字', '修改說明'],
  '評分': ['個人代碼', '輪次', '題號', '項目', '分數', '更新時間'],
  '意見': ['個人代碼', '輪次', '題號', '意見文字', '更新時間'],
  '量尺': ['個人代碼', '輪次', '意見', '更新時間'],
  '整體意見': ['個人代碼', '輪次', '遺漏的重要教學行為', '其他意見', '更新時間'],
  '結果': ['輪次', '題號', '項目', '回覆人數', '1分人數', '2分人數', '3分人數', '4分人數', 'I-CVI', '中位數', '四分位距', '是否達標', '給1～2分的職類', '計算時間'],
  '三件事': ['順序', '標題', '說明'],
  '紀錄': ['時間', '個人代碼', '職類', '輪次', '動作']
};
// 職類順序：醫事 11 職類(評鑑順序)在前，西醫、牙醫、中醫在後
const JOBS = ['藥事', '醫放', '醫檢', '護理', '營養', '呼吸', '聽力', '物治', '職治', '臨心', '語治', '西醫', '牙醫', '中醫'];
const DIMS = [['rel', '相關性'], ['cla', '清晰度'], ['obs', '可觀察性'], ['gen', '共通適用性']];
const AREAS = ['知識', '技能', '態度'];
const SENT = '已送出', SENT_EDIT = '已送出・之後有修改', NONE = '尚未送出';
const MAXTXT = 3000;

/* ===== 試算表選單 ===== */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('共識平台')
    .addItem('1. 第一次設定', 'firstSetup')
    .addItem('2. 產生專屬連結', 'makeCodes')
    .addItem('立即計算結果', 'computeNow')
    .addToUi();
}

/** 第一次設定：建立分頁、設定管理端密碼、安裝自動計算，一次完成 */
function firstSetup() {
  const ui = SpreadsheetApp.getUi();
  setupSheets_();
  const pw = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!pw || ui.alert('管理端密碼', '已經設定過管理端密碼，要重新設定嗎？', ui.ButtonSet.YES_NO) === ui.Button.YES) {
    if (!askPassword_()) { ui.alert('還沒有設定管理端密碼，請再按一次「1. 第一次設定」。'); return; }
  }
  installTrigger_();
  ui.alert('第一次設定完成！\n\n已建立分頁、設定管理端密碼，截止後每小時會自動計算結果。\n\n下一步：到「專家名單」分頁填姓名、人事號、職類，再按「2. 產生專屬連結」。');
}

/** 建立所有分頁與欄位標題，已存在的分頁不會被清空 */
function setupSheets_() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone('Asia/Taipei');
  Object.keys(HEAD).forEach(name => {
    let sh = ss.getSheetByName(name);
    if (!sh) sh = ss.insertSheet(name);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, HEAD[name].length).setValues([HEAD[name]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  const set = ss.getSheetByName(SHEETS.SET);
  if (set.getLastRow() === 1) {
    set.getRange(2, 1, 9, 3).setValues([
      ['第一輪開放', new Date(2026, 11, 10, 0, 0), '日期與時間，例如 2026/12/10 00:00'],
      ['第一輪截止', new Date(2026, 11, 31, 23, 59), '截止預設當天 23:59'],
      ['第二輪開放', new Date(2027, 0, 8, 0, 0), '「第二輪題目已確認」改成「是」之前，到了這個時間也不會開放'],
      ['第二輪截止', new Date(2027, 0, 29, 23, 59), ''],
      ['第二輪題目已確認', '否', '題目分頁的第二輪文字、修改說明和三件事都確認後，改成「是」'],
      ['結果報告時間', '2月中上旬', '只顯示在專家端時間線'],
      ['門檻', 0.78, '本專案自訂，正式數字在第一輪開始前訂明'],
      ['門檻套用項目', '四項', '待決定：填「四項」或「相關性」'],
      ['前端網址', 'https://yeeeeting.github.io/CMHCFSAQP/', '專家端網頁網址，用來產生專屬連結']
    ]);
    set.getRange('B2:B5').setNumberFormat('yyyy/mm/dd hh:mm');
  }
  const item = ss.getSheetByName(SHEETS.ITEM);
  if (item.getLastRow() === 1) {
    const Q = [
      ['知識', '示範', '能示範如何執行臨床工作或進行臨床判斷與決策'],
      ['知識', '促進表達', '能請學習者說明臨床判斷、推理或行動的理由'],
      ['知識', '說明學習目標與期待', '能清楚說明教學或臨床活動的目標，以及對學習者的期待'],
      ['技能', '指導／教練', '能觀察學習者執行任務，依需要進行指導或即時協助'],
      ['技能', '鷹架與支持', '能依學習者的能力調整支持，逐步增加學習者可承擔的責任'],
      ['技能', '具體回饋', '能提供清楚、具體且有助於學習者改進臨床表現的回饋'],
      ['技能', '臨床教學安排', '能在臨床工作流程中安排教學，利用照護情境促進學習'],
      ['態度', '促進探索', '能鼓勵學習者設定學習目標、提出問題，並主動尋找解決方法'],
      ['態度', '學習環境', '能營造支持學習、讓學習者能安心提問和參與的臨床學習環境'],
      ['態度', '溝通技能教學', '能教導或示範與病人、家屬及照護團隊溝通所需的技巧'],
      ['開放', '這位教師值得表揚或可以加強之處', '開放題，學員以文字填寫']
    ];
    item.getRange(2, 1, Q.length, 6).setValues(Q.map((q, k) => [1, k + 1, q[0], q[1], q[2], '']));
  }
}

/** 幫還沒有代碼的專家產生一組隨機、猜不到的個人代碼和專屬連結 */
function makeCodes() {
  const sh = sheet_(SHEETS.EXP), S = settings_();
  const v = sh.getDataRange().getValues();
  let base = String(S['前端網址'] || '');
  if (base && !/\/$/.test(base)) base += '/';
  const used = new Set(v.slice(1).map(r => String(r[0])));
  let n = 0;
  for (let i = 1; i < v.length; i++) {
    if (!v[i][1]) continue;
    if (!v[i][0]) { let c; do { c = token_(); } while (used.has(c)); used.add(c); v[i][0] = c; n++; }
    v[i][4] = base + '?c=' + v[i][0];
    if (!v[i][5]) v[i][5] = NONE;
    if (!v[i][7]) v[i][7] = NONE;
  }
  if (v.length > 1) sh.getRange(1, 1, v.length, v[0].length).setValues(v);
  SpreadsheetApp.getUi().alert('新產生 ' + n + ' 組代碼。專屬連結在 E 欄，請個別寄給每位專家，不要整份轉寄。');
}

/** 詢問並儲存管理端密碼，成功回傳 true */
function askPassword_() {
  const ui = SpreadsheetApp.getUi();
  const r = ui.prompt('設定管理端密碼', '請輸入至少 8 個字元的密碼(只存在這份程式的設定裡，不會寫進試算表)：', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return false;
  const pw = r.getResponseText().trim();
  if (pw.length < 8) { ui.alert('密碼至少 8 個字元。'); return false; }
  PropertiesService.getScriptProperties().setProperty('ADMIN_PASSWORD', pw);
  return true;
}

function installTrigger_() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'autoCompute').forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('autoCompute').timeBased().everyHours(1).create();
}

/** 時間觸發器：截止後自動計算結果(每輪只算一次，截止時間改過會重算) */
function autoCompute() {
  const S = settings_(), now = new Date(), P = PropertiesService.getScriptProperties();
  [[1, S['第一輪截止']], [2, S['第二輪截止']]].forEach(([r, due]) => {
    if (!(due instanceof Date) || now <= due) return;
    const key = 'DONE_R' + r;
    if (P.getProperty(key) === String(due.getTime())) return;
    writeResults_(r);
    P.setProperty(key, String(due.getTime()));
  });
}
/** 手動計算：第二輪開放後連第二輪一起算；截止前算出來的是目前已送出者的暫時結果 */
function computeNow() {
  const ph = phase_(settings_(), new Date());
  writeResults_(1);
  if (ph === 'r2' || ph === 'end') writeResults_(2);
  SpreadsheetApp.getUi().alert((ph === 'r2' || ph === 'end' ? '第一輪和第二輪' : '第一輪') + '結果已寫進「結果」分頁。');
}

/* ===== 網頁入口 ===== */
function doGet(e) {
  const p = (e && e.parameter) || {};
  try {
    if (p.action === 'state') return json_(state_(String(p.code || '')));
    return json_({ success: true });
  } catch (err) {
    return json_({ ok: false, error: 'server', msg: String(err) });
  }
}

function doPost(e) {
  let b = {};
  try { b = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, error: 'badjson' }); }
  try {
    if (b.action === 'save') return json_(save_(b, false));
    if (b.action === 'submit') return json_(save_(b, true));
    if (b.action === 'admin') return json_(admin_(b));
    return json_({ ok: false, error: 'badaction' });
  } catch (err) {
    return json_({ ok: false, error: 'server', msg: String(err) });
  }
}

/* ===== 專家端：讀取狀態 ===== */
function state_(code) {
  const ex = expertByCode_(code);
  if (!ex) return { ok: false, error: 'badcode' };
  const S = settings_(), now = new Date(), ph = phase_(S, now);
  const out = {
    ok: true, now: now.getTime(), phase: ph,
    times: {
      r1open: ms_(S['第一輪開放']), r1close: ms_(S['第一輪截止']),
      r2open: ms_(S['第二輪開放']), r2close: ms_(S['第二輪截止']),
      report: String(S['結果報告時間'] || '')
    },
    items1: items_(1),
    a1: answers_(code, 1),
    sub1: isSent_(ex.s1)
  };
  if (ph === 'r2' || ph === 'end') {
    const res = compute_(1), jobsN = jobCounts_(), jobMap = {};
    experts_().forEach(x => jobMap[x.code] = x.job);
    // 匿名規則：自己的意見標「您」；該職類有兩位以上專家才標職類，只有一位寫「某職類」
    const lab = c => c === code ? '您' : ((jobsN[jobMap[c]] || 0) > 1 ? jobMap[c] : '某職類');
    out.items2 = items_(2);
    out.res1 = { N: res.N, NEED: res.NEED, THR: res.THR, apply: res.apply, jobsResp: res.jobsResp, jobsTotal: res.jobsTotal, items: res.items };
    out.cm1 = {};
    rows_(SHEETS.CMT).filter(r => +r[1] === 1 && String(r[3]).trim() && res.sent.has(String(r[0])))
      .forEach(r => { (out.cm1[r[2]] = out.cm1[r[2]] || []).push({ who: lab(String(r[0])), own: String(r[0]) === code, t: String(r[3]) }); });
    Object.keys(out.cm1).forEach(k => out.cm1[k].sort((a, b) => b.own - a.own));
    out.sc1 = rows_(SHEETS.SCALE).filter(r => +r[1] === 1 && String(r[2]).trim() && res.sent.has(String(r[0])))
      .map(r => ({ who: lab(String(r[0])), own: String(r[0]) === code, t: String(r[2]) })).sort((a, b) => b.own - a.own);
    out.themes = rows_(SHEETS.THEME).filter(r => String(r[1]).trim()).sort((a, b) => a[0] - b[0]).map(r => ({ title: String(r[1]), desc: String(r[2] || '') }));
    out.a2 = answers_(code, 2);
    out.sub2 = isSent_(ex.s2);
  }
  return out;
}

/* ===== 專家端：暫存與送出 ===== */
function save_(b, submit) {
  const code = String(b.c || ''), round = +b.round;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ex = expertByCode_(code);
    if (!ex) return { ok: false, error: 'badcode' };
    const S = settings_(), now = new Date(), ph = phase_(S, now);
    if (ph !== 'r' + round) return { ok: false, error: 'closed', phase: ph, now: now.getTime() };
    const a = b.a || {}, t = now;
    const its = items_(round).filter(q => AREAS.indexOf(q.area) >= 0);
    const valid = new Set(items_(round).map(q => q.no));
    // 評分
    const rr = [];
    its.forEach(q => {
      const x = (a.items && a.items[q.no] && a.items[q.no].r) || {};
      DIMS.forEach(([k, n]) => { const v = +x[k]; if (v >= 1 && v <= 4 && v === Math.floor(v)) rr.push([code, round, q.no, n, v, t]); });
    });
    // 意見
    const cr = [];
    Object.keys(a.items || {}).forEach(no => {
      const tx = clean_(a.items[no].txt);
      if (valid.has(+no) && tx) cr.push([code, round, +no, tx, t]);
    });
    replace_(SHEETS.RATE, code, round, rr);
    replace_(SHEETS.CMT, code, round, cr);
    if (round === 1) {
      const sc = clean_(a.scale);
      replace_(SHEETS.SCALE, code, round, sc ? [[code, round, sc, t]] : []);
      const m = clean_(a.overall && a.overall.miss), o = clean_(a.overall && a.overall.other);
      replace_(SHEETS.OVER, code, round, (m || o) ? [[code, round, m, o, t]] : []);
    }
    // 送出前檢查漏評(後端再檢查一次)
    if (submit) {
      const miss = [];
      its.forEach(q => { if (DIMS.filter(([k, n]) => rr.some(r => r[2] === q.no && r[3] === n)).length < 4) miss.push(q.no); });
      if (round === 1 && !clean_(a.scale)) miss.push('scale');
      if (miss.length) return { ok: false, error: 'missing', miss: miss };
    }
    // 更新專家名單狀態
    const col = round === 1 ? 6 : 8, cur = round === 1 ? ex.s1 : ex.s2;
    const sh = sheet_(SHEETS.EXP);
    if (submit) {
      sh.getRange(ex.row, col).setValue(SENT);
      sh.getRange(ex.row, col + 1).setValue(t);
      log_(code, ex.job, round, isSent_(cur) ? '再次送出' : '送出');
    } else if (cur === SENT) {
      sh.getRange(ex.row, col).setValue(SENT_EDIT);
    }
    sh.getRange(ex.row, 10).setValue(t);
    return { ok: true, saved: t.getTime(), sub: submit || isSent_(cur) };
  } finally {
    lock.releaseLock();
  }
}

/* ===== 管理端 ===== */
function admin_(b) {
  const pw = PropertiesService.getScriptProperties().getProperty('ADMIN_PASSWORD');
  if (!pw || String(b.pw || '') !== pw) { Utilities.sleep(800); return { ok: false, error: 'badpw' }; }
  const S = settings_(), now = new Date(), ph = phase_(S, now);
  const round = +b.round === 2 ? 2 : 1;
  const ex = experts_();
  const idx = {}; ex.forEach((x, i) => idx[x.code] = i);
  const res = compute_(round);
  const rat = {};
  rows_(SHEETS.RATE).filter(r => +r[1] === round && res.sent.has(String(r[0])) && idx[r[0]] != null).forEach(r => {
    const no = r[2], e = idx[r[0]], d = DIMS.findIndex(x => x[1] === r[3]);
    rat[no] = rat[no] || {}; rat[no][e] = rat[no][e] || [0, 0, 0, 0]; rat[no][e][d] = +r[4];
  });
  const cm = {};
  rows_(SHEETS.CMT).filter(r => +r[1] === round && String(r[3]).trim() && idx[r[0]] != null)
    .forEach(r => (cm[r[2]] = cm[r[2]] || []).push([idx[r[0]], String(r[3])]));
  const sc = rows_(SHEETS.SCALE).filter(r => +r[1] === round && String(r[2]).trim() && idx[r[0]] != null).map(r => [idx[r[0]], String(r[2])]);
  const ov = rows_(SHEETS.OVER).filter(r => +r[1] === round && idx[r[0]] != null).map(r => [idx[r[0]], String(r[2] || ''), String(r[3] || '')]);
  const feed = rows_(SHEETS.LOG).filter(r => String(r[4]).indexOf('送出') >= 0).slice(-8).reverse()
    .map(r => ({ t: ms_(r[0]), e: idx[r[1]], round: +r[3], act: String(r[4]) }));
  return {
    ok: true, now: now.getTime(), phase: ph, round: round,
    times: { r1open: ms_(S['第一輪開放']), r1close: ms_(S['第一輪截止']), r2open: ms_(S['第二輪開放']), r2close: ms_(S['第二輪截止']) },
    r2ok: String(S['第二輪題目已確認']) === '是',
    jobs: JOBS,
    experts: ex.map(x => ({ name: x.name, job: x.job, s1: x.s1, t1: ms_(x.t1), s2: x.s2, t2: ms_(x.t2), last: ms_(x.last) })),
    items: items_(round), res: res.items, N: res.N, NEED: res.NEED, THR: res.THR, apply: res.apply,
    low: res.low, rat: rat, cm: cm, sc: sc, ov: ov, feed: feed
  };
}

/* ===== 計算 ===== */
/** 依某一輪「已送出」專家的評分，計算每題每項的人數、I-CVI、中位數、四分位距、是否達標 */
function compute_(round) {
  const S = settings_();
  const THR = +S['門檻'] || 0.78;
  const apply = String(S['門檻套用項目'] || '四項').indexOf('相關') >= 0 ? ['rel'] : DIMS.map(d => d[0]);
  const ex = experts_();
  const sent = new Set(ex.filter(x => isSent_(round === 1 ? x.s1 : x.s2)).map(x => x.code));
  const N = sent.size;
  const job = {}; ex.forEach(x => job[x.code] = x.job);
  const by = {};
  rows_(SHEETS.RATE).filter(r => +r[1] === round && sent.has(String(r[0]))).forEach(r => {
    const k = r[2] + '|' + r[3]; (by[k] = by[k] || []).push([+r[4], job[r[0]]]);
  });
  const items = {}, low = {};
  items_(round).filter(q => AREAS.indexOf(q.area) >= 0).forEach(q => {
    items[q.no] = DIMS.map(([k, n]) => {
      const arr = by[q.no + '|' + n] || [], v = arr.map(x => x[0]);
      const c = [1, 2, 3, 4].map(s => v.filter(x => x === s).length);
      const ic = N ? (c[2] + c[3]) / N : 0;
      const lj = JOBS.filter(j => arr.some(x => x[1] === j && x[0] <= 2));
      (low[q.no] = low[q.no] || []).push(lj);
      return { c: c, ic: ic, md: v.length ? median_(v) : null, iqr: v.length ? quant_(v, .75) - quant_(v, .25) : null, pass: ic >= THR, counted: apply.indexOf(k) >= 0 };
    });
  });
  const jobsAll = JOBS.filter(j => ex.some(x => x.job === j));
  const jobsResp = jobsAll.filter(j => ex.some(x => x.job === j && sent.has(x.code))).length;
  return { N: N, NEED: Math.ceil(THR * N - 1e-9), THR: THR, apply: apply, items: items, low: low, sent: sent, jobsResp: jobsResp, jobsTotal: jobsAll.length };
}

function writeResults_(round) {
  const res = compute_(round), t = new Date(), out = [];
  Object.keys(res.items).sort((a, b) => a - b).forEach(no => res.items[no].forEach((x, d) => {
    out.push([round, +no, DIMS[d][1], res.N, x.c[0], x.c[1], x.c[2], x.c[3], Math.round(x.ic * 100) / 100, x.md, x.iqr,
      x.counted ? (x.pass ? '達標' : '未達標') : (x.pass ? '達標(不列入判斷)' : '未達標(不列入判斷)'), res.low[no][d].join('、'), t]);
  }));
  const sh = sheet_(SHEETS.RES), v = sh.getDataRange().getValues();
  const keep = v.slice(1).filter(r => +r[0] !== round);
  const all = keep.concat(out);
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, v[0].length).clearContent();
  if (all.length) sh.getRange(2, 1, all.length, all[0].length).setValues(all);
}

// 中位數、四分位距(與 Excel QUARTILE.INC 相同算法)
function median_(a) { const s = a.slice().sort((x, y) => x - y), m = s.length >> 1; return s.length % 2 ? s[m] : (s[m - 1] + s[m]) / 2; }
function quant_(a, p) { const s = a.slice().sort((x, y) => x - y), h = (s.length - 1) * p, l = Math.floor(h); return s[l] + (s[Math.ceil(h)] - s[l]) * (h - l); }

/* ===== 讀資料 ===== */
function phase_(S, now) {
  const t = k => S[k] instanceof Date ? S[k].getTime() : Infinity;
  const n = now.getTime();
  if (n < t('第一輪開放')) return 'before';
  if (n <= t('第一輪截止')) return 'r1';
  if (n < t('第二輪開放') || String(S['第二輪題目已確認']) !== '是') return 'mid';
  if (n <= t('第二輪截止')) return 'r2';
  return 'end';
}

function settings_() {
  const o = {};
  rows_(SHEETS.SET).forEach(r => { if (r[0]) o[String(r[0]).trim()] = r[1]; });
  return o;
}

/** 題目：第二輪沒有填的題號，沿用第一輪文字 */
function items_(round) {
  const all = rows_(SHEETS.ITEM).filter(r => r[1] !== '' && r[1] != null);
  const r1 = all.filter(r => +r[0] === 1).map(r => ({ no: +r[1], area: String(r[2]).trim(), name: String(r[3]), text: String(r[4]), why: '' }));
  r1.sort((a, b) => a.no - b.no);
  if (round === 1) return r1;
  const r2 = {}; all.filter(r => +r[0] === 2).forEach(r => r2[+r[1]] = r);
  return r1.filter(q => AREAS.indexOf(q.area) >= 0).map(q => {
    const r = r2[q.no];
    return r ? { no: q.no, area: q.area, name: String(r[3] || q.name), text: String(r[4] || q.text), why: String(r[5] || '') } : q;
  });
}

/** 某位專家某一輪的答案，格式與前端相同 */
function answers_(code, round) {
  const a = { items: {}, scale: '', overall: { miss: '', other: '' } };
  const it = no => a.items[no] = a.items[no] || { r: {}, txt: '' };
  rows_(SHEETS.RATE).filter(r => r[0] === code && +r[1] === round).forEach(r => {
    const d = DIMS.find(x => x[1] === r[3]); if (d) it(r[2]).r[d[0]] = +r[4];
  });
  rows_(SHEETS.CMT).filter(r => r[0] === code && +r[1] === round).forEach(r => it(r[2]).txt = String(r[3]));
  if (round === 1) {
    const s = rows_(SHEETS.SCALE).find(r => r[0] === code && +r[1] === 1); if (s) a.scale = String(s[2]);
    const o = rows_(SHEETS.OVER).find(r => r[0] === code && +r[1] === 1); if (o) a.overall = { miss: String(o[2] || ''), other: String(o[3] || '') };
  }
  return a;
}

function experts_() {
  const v = sheet_(SHEETS.EXP).getDataRange().getValues();
  const out = [];
  for (let i = 1; i < v.length; i++) {
    if (!v[i][0] || !v[i][1]) continue;
    out.push({ row: i + 1, code: String(v[i][0]), name: String(v[i][1]), job: String(v[i][3]).trim(), s1: String(v[i][5] || NONE), t1: v[i][6], s2: String(v[i][7] || NONE), t2: v[i][8], last: v[i][9] });
  }
  const ord = j => { const k = JOBS.indexOf(j); return k < 0 ? 99 : k; };
  return out.sort((a, b) => ord(a.job) - ord(b.job) || a.row - b.row);
}
function expertByCode_(code) { if (!/^[A-Za-z0-9]{16,64}$/.test(code)) return null; return experts_().find(x => x.code === code) || null; }
function jobCounts_() { const o = {}; experts_().forEach(x => o[x.job] = (o[x.job] || 0) + 1); return o; }
function isSent_(s) { return String(s).indexOf(SENT) === 0; }

/* ===== 小工具 ===== */
function sheet_(name) { const s = SpreadsheetApp.getActive().getSheetByName(name); if (!s) throw new Error('找不到分頁：' + name + '，請先執行「建立分頁」'); return s; }
function rows_(name) { const v = sheet_(name).getDataRange().getValues(); return v.slice(1); }
/** 把某位專家某一輪的資料整批換成新的 */
function replace_(name, code, round, rows) {
  const sh = sheet_(name), w = HEAD[name].length;
  const v = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, w).getValues() : [];
  const keep = v.filter(r => !(String(r[0]) === code && +r[1] === round));
  const all = keep.concat(rows);
  if (v.length) sh.getRange(2, 1, v.length, w).clearContent();
  if (all.length) sh.getRange(2, 1, all.length, w).setValues(all);
}
function log_(code, job, round, act) { sheet_(SHEETS.LOG).appendRow([new Date(), code, job, round, act]); }
function clean_(s) {
  s = String(s == null ? '' : s).replace(/\r/g, '').trim().slice(0, MAXTXT);
  return /^[=+\-@]/.test(s) ? "'" + s : s;  // 避免文字被試算表當成公式
}
function token_() {
  const ch = 'ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnopqrstuvwxyz23456789';
  let s = ''; const b = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  for (let i = 0; i < 24; i++) s += ch[parseInt(b.substr(i * 2, 2), 16) % ch.length];
  return s;
}
function ms_(d) { return d instanceof Date ? d.getTime() : null; }
function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
