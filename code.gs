// Учёт поддонов: связь приложения с Google Таблицами
var TZ = 'Europe/Moscow';
var HEAD = ['Дата', 'Операция', 'Количество', 'Цена', 'Сумма', 'Время', 'ID', 'Примечание', 'Отдал', 'Получил', 'Кому', 'Оплачено'];
var OPS = { buy: 'Купил', sell: 'Продал', fix: 'Пересчёт', swap: 'Обмен' };
// Расходы базы
var COSTS = { name: 'Финансы', head: ['Дата', 'Вид', 'Сумма', 'Примечание', 'Время', 'ID'], id: 6, time: 5, list: 'B2:B' };
var KINDS = { rent: 'Аренда', pay: 'Зарплата', mat: 'Материалы', repair: 'Ремонт', other: 'Прочее' };
// Долги поддонами
var DEBTS = { name: 'Долги', head: ['Дата', 'Кто', 'Операция', 'Количество', 'Цена', 'Сумма', 'Примечание', 'Время', 'ID'], id: 9, time: 8, list: 'C2:C' };
var DOPS = { give: 'Отдал', take: 'Взял', back: 'Вернули мне', ret: 'Вернул я', payin: 'Заплатили мне', payout: 'Заплатил я' };

function doGet() {
  return ContentService.createTextOutput('Учёт поддонов: скрипт работает.');
}

function doPost(e) {
  var lock = LockService.getScriptLock(), out;
  try {
    lock.waitLock(25000);
    var q = JSON.parse(e.postData.contents);
    var main = openMain(q);
    if (q.action === 'connect' || q.action === 'load') out = { ok: true, bases: listBases(main).map(readBase) };
    else if (q.action === 'addBase') out = { ok: true, base: addBase(main, q) };
    else if (q.action === 'editBase') out = { ok: true, base: editBase(main, q) };
    else if (q.action === 'save') out = { ok: true, base: saveRecord(findBase(main, q.base), q.rec) };
    else if (q.action === 'del') out = { ok: true, base: delRecord(findBase(main, q.base), q.id) };
    else if (q.action === 'pay') out = { ok: true, paid: payRecord(findBase(main, q.base), q.id, q.paid) };
    else if (q.action === 'saveCost') out = { ok: true, base: saveCost(findBase(main, q.base), q.rec) };
    else if (q.action === 'delCost') out = { ok: true, base: delCost(findBase(main, q.base), q.id) };
    else if (q.action === 'saveDebt') out = { ok: true, base: saveDebt(findBase(main, q.base), q.rec) };
    else if (q.action === 'delDebt') out = { ok: true, base: delDebt(findBase(main, q.base), q.id) };
    else throw new Error('Неизвестная команда');
  } catch (err) {
    out = { ok: false, error: String(err.message || err) };
  } finally {
    lock.releaseLock();
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// Главная таблица: список баз и код доступа. Создаётся сама при первом подключении.
function openMain(q) {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('MAIN');
  var key = String(q.key || '');
  if (key.length < 12) throw new Error('Неверный код доступа');
  if (!id) {
    if (q.action !== 'connect') throw new Error('Неверный код доступа');
    var ss = SpreadsheetApp.create('Учёт поддонов: настройки');
    var b = ss.getSheets()[0].setName('Базы');
    b.getRange(1, 1, 1, 4).setValues([['ID', 'Название', 'Начальный остаток', 'Таблица']]).setFontWeight('bold');
    var a = ss.insertSheet('Доступ');
    a.getRange('B1').setNumberFormat('@');
    a.getRange('A1:B1').setValues([['Код доступа', key]]);
    props.setProperty('MAIN', ss.getId());
    return ss;
  }
  var main = SpreadsheetApp.openById(id);
  var saved = String(main.getSheetByName('Доступ').getRange('B1').getValue()).trim();
  if (!saved || saved !== key) throw new Error('Неверный код доступа');
  return main;
}

function listBases(main) {
  var sh = main.getSheetByName('Базы'), n = sh.getLastRow() - 1;
  if (n < 1) return [];
  return sh.getRange(2, 1, n, 4).getValues().map(function (r, i) {
    return { id: String(r[0]), name: String(r[1]), start: num(r[2]) || 0, url: String(r[3]), row: i + 2 };
  }).filter(function (b) { return b.id && b.url; });
}

function findBase(main, id) {
  var b = listBases(main).filter(function (x) { return x.id === id; })[0];
  if (!b) throw new Error('База не найдена');
  return b;
}

function clean(v, max) {
  return String(v === undefined || v === null ? '' : v).replace(/^[=+\-@\s]+/, '').trim().slice(0, max);
}

function cleanBase(q) {
  var name = clean(q.name, 40), start = num(q.start);
  if (!name) throw new Error('Введите название базы');
  if (start === null || start < 0 || start % 1) throw new Error('Проверьте начальный остаток');
  return { name: name, start: start };
}

function addBase(main, q) {
  var c = cleanBase(q), id = String(q.id || '');
  if (!id) throw new Error('Нет ID базы');
  var old = listBases(main).filter(function (x) { return x.id === id; })[0];
  if (old) return readBase(old);
  var ss = SpreadsheetApp.create('Учёт поддонов: ' + c.name);
  ss.setSpreadsheetLocale('ru_RU');
  ss.setSpreadsheetTimeZone(TZ);
  var sh = ss.getSheets()[0].setName('Записи');
  sh.setFrozenRows(1);
  sh.getRange('A2:A').setNumberFormat('dd.mm.yyyy');
  sh.getRange('F2:G').setNumberFormat('@');
  setOps(sh);
  sh.hideColumns(7);
  main.getSheetByName('Базы').appendRow([id, c.name, c.start, ss.getUrl()]);
  return readBase(findBase(main, id));
}

function values(o) {
  return Object.keys(o).map(function (k) { return o[k]; });
}

function choose(range, list) {
  range.setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(list, true).build());
}

function setOps(sh) {
  sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
  choose(sh.getRange('B2:B'), values(OPS));
  choose(sh.getRange('L2:L'), ['да', 'нет']);
}

function editBase(main, q) {
  var c = cleanBase(q), b = findBase(main, q.id);
  main.getSheetByName('Базы').getRange(b.row, 2, 1, 2).setValues([[c.name, c.start]]);
  b.name = c.name; b.start = c.start;
  return readBase(b);
}

function openBase(b) {
  var ss = SpreadsheetApp.openByUrl(b.url), sh = ss.getSheetByName('Записи');
  if (!sh) throw new Error('В таблице «' + b.name + '» нет листа «Записи»');
  marks(sh);
  return { ss: ss, sh: sh, tz: ss.getSpreadsheetTimeZone() };
}

// Один раз добавляет колонки «Кому» и «Оплачено». Прежние продажи считаем оплаченными.
function marks(sh) {
  if (String(sh.getRange(1, 12).getValue()) === HEAD[11]) return;
  var n = sh.getLastRow() - 1;
  if (n > 0) sh.getRange(2, 12, n, 1).setValues(sh.getRange(2, 2, n, 1).getValues().map(function (r) { return [oper(r[0]) === 'sell' ? 'да' : '']; }));
  setOps(sh);
}

// Листы «Финансы» и «Долги» создаются сами
function extra(o, T) {
  var sh = o.ss.getSheetByName(T.name);
  if (sh) return sh;
  sh = o.ss.insertSheet(T.name);
  sh.getRange(1, 1, 1, T.head.length).setValues([T.head]).setFontWeight('bold');
  sh.setFrozenRows(1);
  sh.getRange('A2:A').setNumberFormat('dd.mm.yyyy');
  sh.getRange(2, T.time, sh.getMaxRows() - 1, 2).setNumberFormat('@');
  choose(sh.getRange(T.list), values(T === COSTS ? KINDS : DOPS));
  sh.hideColumns(T.id);
  return sh;
}

// Строки листа. parse возвращает запись или null, если строку не понять. Новым строкам даём ID.
function readRows(o, sh, width, key, timeCol, idCol, bad, parse, fresh) {
  var n = sh.getLastRow() - 1, out = [], seen = {};
  if (n < 1) return out;
  var now = new Date(), today = Utilities.formatDate(now, o.tz, 'yyyy-MM-dd');
  sh.getRange(2, 1, n, width).getValues().forEach(function (r, i) {
    var row = i + 2;
    if (key.every(function (k) { return r[k] === ''; })) return;
    var d = day(r[0], o.tz), rec = d ? parse(r) : null;
    if (!rec) { bad.push(row); return; }
    var t = r[timeCol - 1] instanceof Date ? Utilities.formatDate(r[timeCol - 1], o.tz, 'HH:mm') : String(r[timeCol - 1]).trim();
    var id = String(r[idCol - 1]);
    if (!id || seen[id]) { // строку добавили или скопировали прямо в таблице
      if (!id && !t && d === today) t = Utilities.formatDate(now, o.tz, 'HH:mm');
      id = Utilities.getUuid();
      sh.getRange(row, timeCol, 1, 2).setNumberFormat('@').setValues([[t, id]]);
      if (fresh) fresh(row, r, rec);
    }
    seen[id] = 1;
    rec.id = id; rec.date = d; rec.time = t; rec.row = row;
    out.push(rec);
  });
  return out;
}

function readBase(b) {
  var out = { id: b.id, name: b.name, start: b.start, url: b.url, records: [], costs: [], debts: [], bad: [], badCosts: [], badDebts: [] };
  try {
    var o = openBase(b), costs = extra(o, COSTS), debts = extra(o, DEBTS);
    out.records = readRows(o, o.sh, 12, [0, 1, 2, 3], 6, 7, out.bad, function (r) {
      var op = oper(r[1]), qty = num(r[2]), price = r[3] === '' ? 0 : num(r[3]), note = String(r[7]);
      if (op === 'swap') {
        var gave = num(r[8]), got = num(r[9]);
        return gave > 0 && got > 0 ? { op: op, qty: got - gave, gave: gave, got: got, price: 0, note: note } : null;
      }
      if (!op || !qty || (op !== 'fix' && qty < 0) || price === null || price < 0) return null;
      var rec = { op: op, qty: qty, price: op === 'fix' ? 0 : price, note: note };
    if (op === 'sell') { rec.who = String(r[10]).trim(); rec.paid = isPaid(r[11]); }
    return rec;
    }, function (row, r, rec) {
      if (rec.op === 'swap') o.sh.getRange(row, 3).setFormula('=J' + row + '-I' + row);
      else if (r[4] === '' && rec.op !== 'fix') o.sh.getRange(row, 5).setFormula('=C' + row + '*D' + row);
    });
    out.costs = readRows(o, costs, 6, [0, 1, 2], 5, 6, out.badCosts, function (r) {
      var kind = kindOf(r[1]), sum = num(r[2]);
      return kind && sum > 0 ? { kind: kind, sum: sum, note: String(r[3]) } : null;
    });
    out.debts = readRows(o, debts, 9, [0, 1, 2, 3], 8, 9, out.badDebts, function (r) {
      var who = String(r[1]).trim(), op = debtOf(r[2]), qty = num(r[3]), price = r[4] === '' ? 0 : num(r[4]), pay = op === 'payin' || op === 'payout';
      return who && op && qty > 0 && (!pay || price > 0) ? { who: who, op: op, qty: qty, price: pay ? price : 0, note: String(r[6]) } : null;
    }, function (row, r, rec) {
      if (r[5] === '' && rec.price) debts.getRange(row, 6).setFormula('=D' + row + '*E' + row);
    });
  } catch (err) {
    out.error = 'Не открывается таблица базы: ' + String(err.message || err);
  }
  return out;
}

function rowOf(sh, id, col) {
  var n = sh.getLastRow() - 1;
  if (n < 1 || !id) return 0;
  var ids = sh.getRange(2, col, n, 1).getValues();
  for (var i = 0; i < n; i++) if (String(ids[i][0]) === id) return i + 2;
  return 0;
}

function place(sh, rec, col) {
  var row = rowOf(sh, String(rec.id), col);
  if (row) return row;
  if (rec.edit) throw new Error('Этой записи уже нет в таблице');
  row = sh.getLastRow() + 1;
  if (row > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), 200);
  return row;
}

function checkRec(rec) {
  if (!String(rec.id || '') || !/^\d{4}-\d\d-\d\d$/.test(rec.date)) throw new Error('Проверьте дату');
  return /^\d\d:\d\d$/.test(rec.time) ? rec.time : '';
}

function whole(v, text) {
  var n = num(v);
  if (!(n > 0) || n % 1) throw new Error(text);
  return n;
}

function drop(b, id, T) {
  var o = openBase(b), sh = T ? extra(o, T) : o.sh, row = rowOf(sh, String(id || ''), T ? T.id : 7);
  if (row) sh.deleteRow(row);
  SpreadsheetApp.flush();
  return readBase(b);
}

function put(b, T, rec, cells) {
  var o = openBase(b), sh = extra(o, T), row = place(sh, rec, T.id);
  sh.getRange(row, 1).setNumberFormat('dd.mm.yyyy');
  sh.getRange(row, T.time, 1, 2).setNumberFormat('@');
  sh.getRange(row, 1, 1, T.head.length).setValues([[Utilities.parseDate(rec.date, o.tz, 'yyyy-MM-dd')].concat(cells(row))]);
  SpreadsheetApp.flush();
  return readBase(b);
}

// Сколько поддонов запись добавляет на склад
function moves(r) {
  return { buy: 1, fix: 1, swap: 1, sell: -1, give: -1, take: 1, back: 1, ret: -1, payin: 0, payout: 0 }[r.op] * r.qty;
}

function saveRecord(b, rec) {
  var time = checkRec(rec), id = String(rec.id), qty, price = num(rec.price), gave = '', got = '';
  if (!OPS[rec.op]) throw new Error('Проверьте операцию');
  var fix = rec.op === 'fix', swap = rec.op === 'swap', note = fix || swap ? clean(rec.note, 100) : '';
  if (fix) { // пересчёт: из посчитанного остатка вычитаем учётный остаток на эту дату
    var count = num(rec.count), now = readBase(b);
    if (now.error) throw new Error(now.error);
    if (count === null || count < 0 || count % 1) throw new Error('Проверьте остаток');
    qty = count - now.records.concat(now.debts).reduce(function (t, r) {
      return r.id === id || r.date > rec.date ? t : t + moves(r);
    }, b.start);
    if (!qty) throw new Error('По учёту на эту дату и так ' + count + ' шт, исправлять нечего');
  } else if (swap) {
    gave = whole(rec.gave, 'Проверьте, сколько отдали');
    got = whole(rec.got, 'Проверьте, сколько получили');
  } else {
    qty = whole(rec.qty, 'Проверьте количество');
    if (!(price > 0)) throw new Error('Проверьте цену');
  }
  var o = openBase(b), sh = o.sh, row = place(sh, rec, 7), plain = !fix && !swap, sell = rec.op === 'sell';
  var was = sh.getRange(row, 11, 1, 2).getValues()[0]; // чего приложение не прислало, то оставляем как было
  var who = !sell ? '' : rec.who === undefined ? was[0] : clean(rec.who, 40);
  var paid = !sell ? '' : (rec.paid === undefined ? isPaid(was[1]) : rec.paid === true) ? 'да' : 'нет';
  sh.getRange(row, 1).setNumberFormat('dd.mm.yyyy');
  sh.getRange(row, 6, 1, 2).setNumberFormat('@');
  sh.getRange(row, 1, 1, 12).setValues([[Utilities.parseDate(rec.date, o.tz, 'yyyy-MM-dd'),
    OPS[rec.op], swap ? '=J' + row + '-I' + row : qty, plain ? price : '', plain ? '=C' + row + '*D' + row : '', time, id, note, gave, got, who, paid]]);
  SpreadsheetApp.flush();
  return readBase(b);
}

// Отметка об оплате: только пометка, в расчётах не участвует
function payRecord(b, id, paid) {
  var sh = openBase(b).sh, row = rowOf(sh, String(id || ''), 7);
  if (!row || oper(sh.getRange(row, 2).getValue()) !== 'sell') throw new Error('Этой продажи уже нет в таблице');
  sh.getRange(row, 12).setValue(paid === true ? 'да' : 'нет');
  return paid === true;
}

function isPaid(v) {
  return /^(да|опл|true|1|\+)/.test(String(v).trim().toLowerCase());
}

function delRecord(b, id) {
  return drop(b, id);
}

function saveCost(b, rec) {
  var time = checkRec(rec), sum = num(rec.sum);
  if (!KINDS[rec.kind]) throw new Error('Выберите вид расхода');
  if (!(sum > 0)) throw new Error('Проверьте сумму');
  return put(b, COSTS, rec, function () { return [KINDS[rec.kind], sum, clean(rec.note, 100), time, String(rec.id)]; });
}

function delCost(b, id) {
  return drop(b, id, COSTS);
}

function person(s) {
  return String(s).trim().toLowerCase().replace(/\s+/g, ' ');
}

// Наименьший долг человека за всё время: меньше нуля, если вернули больше, чем было должно
function lowest(list, who) {
  var lent = 0, own = 0, low = 0;
  list.filter(function (r) { return person(r.who) === who; }).sort(function (a, z) {
    var first = function (r) { return r.op === 'give' || r.op === 'take' ? '0' : '1'; };
    return a.date + first(a) < z.date + first(z) ? -1 : a.date + first(a) > z.date + first(z) ? 1 : 0;
  }).forEach(function (r) {
    if (r.op === 'give') lent += r.qty;
    else if (r.op === 'back' || r.op === 'payin') lent -= r.qty;
    else if (r.op === 'take') own += r.qty;
    else own -= r.qty;
    low = Math.min(low, lent, own);
  });
  return low;
}

function checkDebt(b, id, next) {
  var now = readBase(b);
  if (now.error) throw new Error(now.error);
  var rest = now.debts.filter(function (r) { return r.id !== id; }), old = now.debts.filter(function (r) { return r.id === id; })[0];
  var after = next ? rest.concat([next]) : rest;
  [old, next].forEach(function (r) {
    if (!r) return;
    var who = person(r.who), low = lowest(after, who);
    if (low < 0 && low < lowest(now.debts, who)) throw new Error(next ? 'Больше, чем долг «' + r.who + '» на эту дату. Проверьте количество и дату.' : 'Сначала удалите возвраты и оплаты по этому долгу.');
  });
}

function saveDebt(b, rec) {
  var time = checkRec(rec), who = clean(rec.who, 40), qty = whole(rec.qty, 'Проверьте количество');
  var pay = rec.op === 'payin' || rec.op === 'payout', price = pay ? num(rec.price) : 0;
  if (!DOPS[rec.op]) throw new Error('Проверьте операцию');
  if (!who) throw new Error('Напишите, кто');
  if (pay && !(price > 0)) throw new Error('Проверьте цену');
  checkDebt(b, String(rec.id), { id: String(rec.id), who: who, op: rec.op, qty: qty, date: rec.date });
  return put(b, DEBTS, rec, function (row) {
    return [who, DOPS[rec.op], qty, pay ? price : '', pay ? '=D' + row + '*E' + row : '', clean(rec.note, 100), time, String(rec.id)];
  });
}

function delDebt(b, id) {
  checkDebt(b, String(id || ''), null);
  return drop(b, id, DEBTS);
}

function num(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  var s = String(v === undefined || v === null ? '' : v).replace(/[\s\u00a0₽]/g, '').replace(',', '.');
  return s !== '' && isFinite(s) ? Number(s) : null;
}

function oper(v) {
  var s = String(v).trim().toLowerCase();
  return /^(куп|прих)/.test(s) ? 'buy' : /^(прод|уход)/.test(s) ? 'sell' : /^пересч/.test(s) ? 'fix' : /^обмен/.test(s) ? 'swap' : '';
}

function kindOf(v) {
  var s = String(v).trim().toLowerCase();
  return /^аренд/.test(s) ? 'rent' : /^(зарпл|зп|з\/п)/.test(s) ? 'pay' : /^матер/.test(s) ? 'mat' : /^ремонт/.test(s) ? 'repair' : /^проч/.test(s) ? 'other' : '';
}

function debtOf(v) {
  var s = String(v).trim().toLowerCase();
  return /^отдал/.test(s) ? 'give' : /^взял/.test(s) ? 'take' : /^вернули/.test(s) ? 'back' : /^вернул/.test(s) ? 'ret' : /^заплатили/.test(s) ? 'payin' : /^заплатил/.test(s) ? 'payout' : '';
}

function day(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  var m = String(v).trim().match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})$/);
  return m ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : '';
}
