// 공구 자동화 - 구글 시트 Apps Script
// 처음 한 번 setup 함수를 실행한 뒤 웹 앱으로 배포하세요.

const SHEETS = {
  설정: ['항목', '값'],
  공구: ['공구ID', '공구 이름', '방식', '마감', '참여코드'],
  상품: ['공구ID', '상품ID(자동)', '캐릭터·굿즈 이름', '가격', '총수량', '남은수량(자동)'],
  주문: ['주문ID', '접수시간', '공구ID', '이름', '연락처', '수령방법', '지점명·주소', '(사용 안 함)', '메모',
         '주문내역', '품목데이터', '합계', '입금', '발송', '취소', '송장번호', '요청ID']
};
const METHODS = ['반값택배', '편의점택배(수도권)', '편의점택배(수도권 외)'];

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SHEETS).forEach(function (name) {
    if (ss.getSheetByName(name)) return;
    const sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, SHEETS[name].length).setValues([SHEETS[name]]).setFontWeight('bold');
    sh.setFrozenRows(1);
    if (name === '설정') sh.getRange(2, 1, 2, 2).setValues([['계좌', ''], ['반값택배 배송비', '']]);
    if (name === '공구') {
      sh.getRange('C2:C200').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(['박스소분', '일반'], true).build());
      sh.getRange('D2:D200').insertCheckboxes();
    }
  });
  const st = ss.getSheetByName('설정');
  [['편의점택배(수도권) 배송비', 3500], ['편의점택배(수도권 외) 배송비', 4000]].forEach(function (row) {
    if (!st.getDataRange().getValues().some(function (r) { return r[0] === row[0]; })) {
      st.getRange(st.getLastRow() + 1, 1, 1, 2).setValues([row]);
    }
  });
  if (!st.getDataRange().getValues().some(function (r) { return r[0] === '오픈카톡 링크' || r[0] === '카카오톡 채널 링크'; })) {
    st.getRange(st.getLastRow() + 1, 1, 1, 2).setValues([['카카오톡 채널 링크', '']]);
  }
  ss.getSheetByName('주문').getRange(1, 7, 1, 2).setValues([['지점명·주소', '(사용 안 함)']]);
  const gs = ss.getSheetByName('공구');
  gs.getRange('E1').setValue('참여코드').setFontWeight('bold');
  gs.getRange('E2:E200').setNumberFormat('@'); // 0으로 시작하는 코드 유지
  const props = PropertiesService.getScriptProperties();
  if (!props.getProperty('ADMIN_KEY')) props.setProperty('ADMIN_KEY', Utilities.getUuid().replace(/-/g, ''));
  Logger.log('관리자 비밀번호: ' + props.getProperty('ADMIN_KEY'));
}

function sheet_(name) { return SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name); }
function rows_(name) { return sheet_(name).getDataRange().getValues().slice(1); }
function int_(v) { const n = Number(String(v).replace(/[,원\s]/g, '')); return isFinite(n) && n > 0 ? Math.floor(n) : 0; }
// 입력값이 시트 수식으로 실행되지 않게 처리
function safe_(v, max) { const s = String(v == null ? '' : v).trim().slice(0, max); return /^[=+\-@]/.test(s) ? "'" + s : s; }

function settings_() {
  const m = {};
  rows_('설정').forEach(function (r) { m[r[0]] = r[1]; });
  const fee = {};
  METHODS.forEach(function (k) {
    const raw = String(m[k + ' 배송비'] === undefined ? '' : m[k + ' 배송비']).trim();
    fee[k] = raw === '' ? null : int_(raw); // 비어 있으면 아직 설정 안 됨
  });
  const kakao = String(m['카카오톡 채널 링크'] || m['오픈카톡 링크'] || '').trim();
  return { account: String(m['계좌'] || '').trim(), kakao: /^https:\/\/(pf|open)\.kakao\.com\//.test(kakao) ? kakao : '', fee: fee };
}

function orders_() {
  return rows_('주문').map(function (r, i) {
    return { row: i + 2, id: r[0], time: r[1], gid: String(r[2]), who: r[3], phone: r[4], method: r[5], store: r[6], storeInfo: r[7],
      memo: r[8], text: r[9], items: r[10] ? JSON.parse(r[10]) : {}, total: r[11], paid: r[12] === true, shipped: r[13] === true,
      canceled: r[14] === true, track: String(r[15] || ''), req: r[16] };
  }).filter(function (o) { return o.id; });
}

// 남은 수량 = 총수량 - 취소되지 않은 주문 수량. left가 null이면 제한 없음.
function catalog_(orders) {
  const sold = {};
  orders.forEach(function (o) {
    if (o.canceled) return;
    Object.keys(o.items).forEach(function (pid) { sold[pid] = (sold[pid] || 0) + o.items[pid]; });
  });
  const groups = rows_('공구').filter(function (r) { return r[0] !== '' && r[1] !== ''; }).map(function (r) {
    return { id: String(r[0]), name: String(r[1]), type: r[2] === '일반' ? '일반' : '박스소분', closed: r[3] === true, code: String(r[4] === undefined ? '' : r[4]).trim(), items: [] };
  });
  rows_('상품').forEach(function (r, i) {
    const g = groups.filter(function (x) { return x.id === String(r[0]); })[0];
    if (!g || !r[1] || r[2] === '' || int_(r[3]) === 0) return;
    const blank = String(r[4]).trim() === '';
    const left = blank && g.type === '일반' ? null : Math.max(0, int_(r[4]) - (sold[r[1]] || 0));
    g.items.push({ id: String(r[1]), name: String(r[2]), price: int_(r[3]), left: left, row: i + 2 });
  });
  return groups;
}

// 새 상품에 ID를 붙이고 남은수량 칸을 갱신 (잠금 안에서 호출)
function sync_() {
  const sh = sheet_('상품');
  rows_('상품').forEach(function (r, i) {
    if (!r[1] && r[2] !== '') sh.getRange(i + 2, 2).setValue('P' + Utilities.getUuid().slice(0, 8));
  });
  catalog_(orders_()).forEach(function (g) {
    g.items.forEach(function (it) { sh.getRange(it.row, 6).setValue(it.left === null ? '제한없음' : it.left); });
  });
}

function locked_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { const out = fn(); SpreadsheetApp.flush(); return out; } finally { lock.releaseLock(); }
}

// 시트에서 직접 고쳤을 때 자동 반영
function onEdit(e) {
  if (['상품', '공구', '주문'].indexOf(e.range.getSheet().getName()) >= 0) locked_(sync_);
}

function publicData_() {
  const s = settings_();
  return { ok: true, fee: s.fee, groups: catalog_(orders_()).map(function (g) {
    return { id: g.id, name: g.name, type: g.type, closed: g.closed, needsCode: g.code !== '',
      items: g.items.map(function (i) { return { id: i.id, name: i.name, price: i.price, left: i.left }; }) };
  }) };
}

function order_(d) {
  const req = String(d.req || '');
  if (!/^[A-Za-z0-9-]{8,64}$/.test(req)) throw new Error('새로고침 후 다시 신청해 주세요.');
  const s = settings_(), orders = orders_();
  const prev = orders.filter(function (o) { return o.req === req; })[0];
  if (prev) { // 같은 요청이 다시 오면 중복 저장하지 않음
    if (prev.canceled) throw new Error('취소된 주문이에요. 새로고침 후 다시 신청해 주세요.');
    const pg = catalog_(orders).filter(function (x) { return x.id === prev.gid; })[0];
    return result_(s, prev.id, pg ? pg.name : '', prev.total, prev.text);
  }
  const who = safe_(d.who, 30), phone = safe_(d.phone, 20), store = safe_(d.store, 150);
  if (!who) throw new Error('이름을 적어 주세요.');
  if (!/^0\d{1,3}-\d{3,4}-\d{4}$/.test(String(d.phone || '').trim())) throw new Error('연락처는 하이픈(-)을 넣어 적어 주세요. 예: 010-1234-5678');
  if (METHODS.indexOf(d.method) < 0) throw new Error('수령 방법을 골라 주세요.');
  if (!store) throw new Error('받을 편의점 지점명과 주소를 적어 주세요.');
  if (s.fee[d.method] === null) throw new Error('아직 신청 준비 중이에요. 공구주에게 알려 주세요.');
  const g = catalog_(orders).filter(function (x) { return x.id === String(d.gid); })[0];
  if (!g || g.closed) throw new Error('마감된 공구예요.');
  if (g.code && String(d.code || '').trim() !== g.code) throw new Error('참여코드가 맞지 않아요.');
  const items = {}, lines = [];
  let sum = 0;
  Object.keys(d.items || {}).forEach(function (pid) {
    const q = Number(d.items[pid]);
    if (q === 0) return;
    const it = g.items.filter(function (x) { return x.id === pid; })[0];
    if (!it) throw new Error('상품이 바뀌었어요. 새로고침해 주세요.');
    if (!(q > 0 && q <= 9999 && Math.floor(q) === q)) throw new Error('수량을 확인해 주세요.');
    if (it.left !== null && q > it.left) throw new Error(it.left === 0 ? it.name + '은(는) 방금 마감됐어요.' : it.name + '은(는) ' + it.left + '개 남았어요.');
    items[pid] = q;
    lines.push(it.name + ' ' + q + '개');
    sum += it.price * q;
  });
  if (!lines.length) throw new Error('상품을 하나 이상 골라 주세요.');
  const total = sum + s.fee[d.method], text = lines.join(', ');
  const sh = sheet_('주문'), row = sh.getLastRow() + 1;
  sh.getRange(row, 1, 1, 17).setNumberFormat('@');
  sh.getRange(row, 12).setNumberFormat('0');
  sh.getRange(row, 13, 1, 3).setNumberFormat('General').insertCheckboxes();
  const id = Utilities.getUuid().slice(0, 8);
  sh.getRange(row, 1, 1, 17).setValues([[id, Utilities.formatDate(new Date(), 'Asia/Seoul', 'yyyy-MM-dd HH:mm'),
    safe_(g.id, 40), who, phone, d.method, store, '', safe_(d.memo, 120), safe_(text, 2000), JSON.stringify(items), total, false, false, false, '', req]]);
  SpreadsheetApp.flush();
  sync_();
  return result_(s, id, g.name, total, text);
}

function result_(s, id, gname, total, text) {
  return { ok: true, id: id, group: gname, total: total, text: text, kakao: s.kakao };
}

function admin_(d) {
  const key = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if (!key || d.key !== key) throw new Error('관리자 비밀번호가 맞지 않아요.');
  if (d.action === 'update') {
    const orders = orders_();
    const o = orders.filter(function (x) { return x.id === d.id; })[0];
    if (!o) throw new Error('주문을 찾지 못했어요.');
    const col = { paid: 13, shipped: 14, canceled: 15, track: 16 }[d.field];
    if (!col) throw new Error('잘못된 요청이에요.');
    if (d.field === 'canceled' && d.value === false && o.canceled) { // 취소를 되돌릴 때 재고 확인
      catalog_(orders).forEach(function (g) {
        g.items.forEach(function (i) {
          if (i.left !== null && (o.items[i.id] || 0) > i.left) throw new Error(i.name + ' 재고가 부족해 되돌릴 수 없어요.');
        });
      });
    }
    sheet_('주문').getRange(o.row, col).setValue(d.field === 'track' ? safe_(d.value, 60) : d.value === true);
    SpreadsheetApp.flush();
    sync_();
  } else sync_();
  return { ok: true, account: settings_().account, groups: catalog_(orders_()), orders: orders_() };
}

function json_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doGet() {
  try { return json_(publicData_()); } catch (e) { return json_({ ok: false, error: '정보를 불러오지 못했어요.' }); }
}
function doPost(e) {
  try {
    const d = JSON.parse(e.postData.contents);
    return json_(locked_(function () { return d.action === 'order' ? order_(d) : admin_(d); }));
  } catch (err) { return json_({ ok: false, error: String(err.message || err) }); }
}

