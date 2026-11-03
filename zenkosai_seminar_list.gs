/**
 * 全厚済セミナー一覧：取り込み＋自動削除（Google Apps Script / スプレッドシートに紐づけて使う）
 *
 * 表示ルール（固定）:
 *   列順 = 開催日｜時間｜種別｜講師名｜都道府県｜会場｜主催者
 *   時間 = 上段に開始、下段に終了（セル内改行）
 *   開催日 = yyyy/mm/dd(曜) で保存（年が無いと自動削除の判定ができないため）
 *   中止の回は会場の後ろに「（中止）」、画面で切れた会場名は「…※」のまま（推測で補わない）
 *
 * 自動削除:
 *   月が終わったら、その終わった月の2ヶ月前の月の行を削除する。
 *   例）11月が終わった 12/1 に 9月以前を削除。10月・11月・12月以降は残す。
 *   年が読めない行は削除しない。元の画像は一切触らない（このスクリプトは一覧シートの行だけを扱う）。
 *
 * 取り込み:
 *   一覧と同じフォルダの「取り込み待ち」フォルダに CSV（上と同じ列順、1行目は見出し）を置くと、
 *   1分ごとに確認して一覧に反映し（置いてから1分ほどで使える）、CSV は「取り込み済み」フォルダへ移す。
 *   同じ回（開催日＋開始時刻＋種別＋講師名）が既にあれば、新しい内容で上書きする（中止の反映など）。
 *
 * 入れ替え（撮り直し用）:
 *   ファイル名を replace__<年-月>__<種別>__<都道府県>.csv にすると、その範囲の行を一覧から
 *   いったん全部消してから CSV の内容を入れる（講師変更・削除された回・表記ゆれの残りを防ぐ）。
 *   種別・都道府県は「+」区切り、絞り込み無しは ALL。
 *   例）replace__2027-01__BE__ALL.csv / replace__2026-11__PBS__京都府+大阪府+兵庫県.csv
 *   CSV が見出しだけ（0件）でも、その範囲は空になる。
 *
 * ChatGPT連携:
 *   ウェブアプリとして公開すると、ChatGPT（カスタムGPTのアクション）から
 *   「PBSだけ」「大阪だけ」「12月分」などの条件で一覧を取得し、PDFも作れる。
 *   PDFは「PDF出力」フォルダに保存され、共有設定は変えない（本人だけが開ける）。
 *   呼び出しには合言葉（token）が必要。合言葉は「ルール」シートに表示される。
 *
 * 初回だけ: このファイルの中身を「拡張機能 → Apps Script」に貼り付け → setup を実行 → 権限を許可。
 * ChatGPT連携: デプロイ → 新しいデプロイ → ウェブアプリ（実行ユーザー：自分／アクセス：全員）
 *   → 表示されたURLを「ChatGPT設定」シートのB1に貼る → chatgptSettings を実行。
 */

const SHEET_NAME = '一覧';
const RULE_SHEET_NAME = 'ルール';
const HEADERS = ['開催日', '時間', '種別', '講師名', '都道府県', '会場', '主催者'];
const KEEP_MONTHS = 2;          // 終わった月を含めて残す過去の月数（今月・来月以降は常に残す）
const INBOX_FOLDER = '取り込み待ち';
const DONE_FOLDER = '取り込み済み';
const TZ = 'Asia/Tokyo';
const WEEK = ['日', '月', '火', '水', '木', '金', '土'];
const PDF_FOLDER = 'PDF出力';
const GPT_SHEET_NAME = 'ChatGPT設定';
const MAX_ROWS = 300;           // 1回の応答で返す最大件数
const LECTURER_SHEET_NAME = '講師';  // 講師名・都道府県・表示名・一言・写真ファイルID（講師一覧のスクショから登録）

function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.setSpreadsheetTimeZone(TZ);
  const props = PropertiesService.getScriptProperties();
  props.setProperty('SHEET_ID', ss.getId());
  if (!props.getProperty('API_TOKEN')) props.setProperty('API_TOKEN', Utilities.getUuid().replace(/-/g, ''));
  const sh = getListSheet_(ss);
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  sh.setFrozenRows(1);
  writeRules_(ss);
  getSubFolder_(ss, INBOX_FOLDER);
  getSubFolder_(ss, DONE_FOLDER);

  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'daily')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('daily').timeBased().everyMinutes(1).create();

  daily();
}

// 1分ごとに動く。CSVが無い時は取り込み待ちを見るだけで終わり、
// 古い月の削除と並べ替えは「取り込みがあった時」と「1日1回」だけ行う（実行時間の上限対策）。
function daily() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const props = PropertiesService.getScriptProperties();
  const today = Utilities.formatDate(new Date(), TZ, 'yyyyMMdd');
  const imported = importInbox_(ss);
  if (!imported && props.getProperty('LAST_MAINT') === today) return;
  pruneOld_(ss);
  sortAndFormat_(ss);
  props.setProperty('LAST_MAINT', today);
}

function importInbox_(ss) {
  const sh = getListSheet_(ss);
  const inbox = getSubFolder_(ss, INBOX_FOLDER);
  const done = getSubFolder_(ss, DONE_FOLDER);
  const files = inbox.getFiles();
  if (!files.hasNext()) return false;

  const list = [];
  while (files.hasNext()) {
    const file = files.next();
    if (!/\.csv$/i.test(file.getName()) && file.getMimeType() !== MimeType.CSV) continue;
    // 「集中会場…csv」は一覧ではなく集中会場シートを丸ごと入れ替える
    if (/^集中会場/.test(file.getName())) { importFocus_(ss, file); file.moveTo(done); continue; }
    if (/^おすすめ講師/.test(file.getName())) { importSheetCsv_(ss, file, REC_LECTURER_SHEET, REC_LECTURER_HEADERS); file.moveTo(done); continue; }
    if (/^おすすめ会場/.test(file.getName())) { importSheetCsv_(ss, file, REC_VENUE_SHEET, REC_VENUE_HEADERS); file.moveTo(done); continue; }
    list.push(file);
  }
  // 撮り直しの新しい方が後から効くよう、置いた順に処理する
  list.sort((a, b) => a.getDateCreated() - b.getDateCreated());

  let rows = readRows_(sh);
  list.forEach(file => {
    const scope = replaceScope_(file.getName());
    if (scope) rows = rows.filter(r => !inScope_(r, scope));
    const index = new Map(rows.map((r, i) => [rowKey_(r), i]));
    const csv = Utilities.parseCsv(file.getBlob().getDataAsString('UTF-8'));
    csv.forEach(line => {
      if (line.length < HEADERS.length || line[0] === HEADERS[0]) return;
      const r = normalizeRow_(line.slice(0, HEADERS.length));
      const key = rowKey_(r);
      if (index.has(key)) {
        rows[index.get(key)] = r;
      } else {
        index.set(key, rows.length);
        rows.push(r);
      }
    });
    file.moveTo(done);
  });
  writeRows_(sh, rows);
  return list.length > 0;
}

// replace__2027-01__BE__ALL.csv → { month: '2027/01', types: ['BE'], prefs: null }
function replaceScope_(name) {
  const m = String(name).match(/^replace__(\d{4})-(\d{1,2})__([^_]+)__(.+)\.csv$/i);
  if (!m) return null;
  const types = m[3].split('+').map(t => t.trim().toUpperCase()).filter(Boolean);
  const prefs = m[4].toUpperCase() === 'ALL' ? null : m[4].split('+').map(x => x.trim()).filter(Boolean);
  return { month: m[1] + '/' + ('0' + m[2]).slice(-2), types: types, prefs: prefs };
}

function inScope_(r, scope) {
  const d = parseDate_(r[0]);
  if (!d || Utilities.formatDate(d, TZ, 'yyyy/MM') !== scope.month) return false;
  if (scope.types.indexOf(String(r[2]).toUpperCase()) < 0) return false;
  return !scope.prefs || scope.prefs.indexOf(String(r[4])) >= 0;
}

function pruneOld_(ss) {
  const sh = getListSheet_(ss);
  const now = new Date();
  const y = Number(Utilities.formatDate(now, TZ, 'yyyy'));
  const m = Number(Utilities.formatDate(now, TZ, 'M'));
  // 例）12月なら cutoff = 10/1 → 9月以前を削除
  const cutoff = new Date(y, m - 1 - KEEP_MONTHS, 1);
  const kept = readRows_(sh).filter(r => {
    const d = parseDate_(r[0]);
    return d === null || d >= cutoff;
  });
  writeRows_(sh, kept);
}

function sortAndFormat_(ss) {
  const sh = getListSheet_(ss);
  const rows = readRows_(sh);
  rows.sort((a, b) => sortKey_(a).localeCompare(sortKey_(b)));
  writeRows_(sh, rows);
  const n = Math.max(rows.length, 1);
  sh.getRange(1, 1, n + 1, HEADERS.length).setVerticalAlignment('middle');
  sh.getRange(2, 2, n, 1).setWrap(true).setHorizontalAlignment('center');
  sh.autoResizeColumns(1, HEADERS.length);
  paintFocus_(ss, sh, rows);
}

function normalizeRow_(r) {
  const out = r.map(v => String(v == null ? '' : v).trim());
  const d = parseDate_(out[0]);
  if (d) out[0] = formatDate_(d);
  // 「11:30-16:00」「11:30～16:00」なども 上段開始／下段終了 にそろえる
  const t = out[1].match(/(\d{1,2}:\d{2})\D+(\d{1,2}:\d{2})/);
  if (t) out[1] = t[1] + '\n' + t[2];
  return out;
}

function parseDate_(v) {
  if (v instanceof Date) return new Date(v.getFullYear(), v.getMonth(), v.getDate());
  const m = String(v).match(/(\d{4})[\/\-年](\d{1,2})[\/\-月](\d{1,2})/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3])) : null;
}

function formatDate_(d) {
  return Utilities.formatDate(d, TZ, 'yyyy/MM/dd') + '(' + WEEK[d.getDay()] + ')';
}

function rowKey_(r) {
  const d = parseDate_(r[0]);
  const start = (String(r[1]).match(/\d{1,2}:\d{2}/) || [''])[0].padStart(5, '0');
  // 同じ講師・同じ時刻で種別だけ違う回がある（例：中止のBTと開催のPBS）ため種別もキーに含める
  return [d ? formatDate_(d) : r[0], start, r[2], String(r[3]).replace(/\s/g, '')].join('|');
}

function sortKey_(r) {
  const d = parseDate_(r[0]);
  const start = (String(r[1]).match(/\d{1,2}:\d{2}/) || [''])[0].padStart(5, '0');
  return (d ? Utilities.formatDate(d, TZ, 'yyyyMMdd') : '99999999') + start;
}

function readRows_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADERS.length).getValues()
    .filter(r => r.some(v => v !== ''))
    .map(r => normalizeRow_(r));
}

function writeRows_(sh, rows) {
  const last = sh.getLastRow();
  if (last >= 2) sh.getRange(2, 1, last - 1, HEADERS.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, HEADERS.length).setNumberFormat('@').setValues(rows);
}

function getListSheet_(ss) {
  return ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0].setName(SHEET_NAME);
}

function getSubFolder_(ss, name) {
  const parent = DriveApp.getFileById(ss.getId()).getParents().next();
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function writeRules_(ss) {
  const sh = ss.getSheetByName(RULE_SHEET_NAME) || ss.insertSheet(RULE_SHEET_NAME);
  const rules = [
    ['項目', '内容'],
    ['列順', HEADERS.join('｜')],
    ['時間', '上段に開始、下段に終了（セル内改行）'],
    ['開催日', 'yyyy/mm/dd(曜)。年が無い行は自動削除の対象外'],
    ['会場', '中止は「（中止）」を付記。画面で切れた名称は「…※」のまま（推測で補わない）'],
    ['自動削除', '1日1回（取り込み時も）実行。月が終わったら、その2ヶ月前の月の行を削除（例：12/1に9月以前を削除）'],
    ['取り込み', '「' + INBOX_FOLDER + '」フォルダに同じ列順のCSVを置くと1分ほどで反映し、「' + DONE_FOLDER + '」へ移動'],
    ['重複', '開催日＋開始時刻＋種別＋講師名が同じなら上書き'],
    ['入れ替え', 'ファイル名 replace__年-月__種別__都道府県.csv はその範囲を全部消してから入れる（例 replace__2027-01__BE__ALL.csv）'],
    ['ChatGPT連携の合言葉', PropertiesService.getScriptProperties().getProperty('API_TOKEN') || '（setup実行後に表示）'],
  ];
  sh.clearContents();
  sh.getRange(1, 1, rules.length, 2).setValues(rules);
  sh.getRange(1, 1, 1, 2).setFontWeight('bold');
  sh.autoResizeColumns(1, 2);
}

// ===== ChatGPT連携（ウェブアプリ） =====
// 例）?token=xxx&type=PBS&pref=大阪&month=2026-12&format=pdf

function doGet(e) {
  const p = (e && e.parameter) || {};
  const props = PropertiesService.getScriptProperties();
  if (!p.token || p.token !== props.getProperty('API_TOKEN')) return json_({ error: 'unauthorized' });
  if (p.action === 'focus') return json_(listFocus_(SpreadsheetApp.openById(props.getProperty('SHEET_ID'))));
  if (p.action === 'guide') return json_(seminarGuide_(SpreadsheetApp.openById(props.getProperty('SHEET_ID'))));
  if (p.action === 'gpt_settings') return json_(gptSettings_(ScriptApp.getService().getUrl()));
  if (e.pathInfo || (p.action && p.action !== 'search')) return handleAttendance_(e);  // 参加者管理（参加者管理.gs）

  const ss = SpreadsheetApp.openById(props.getProperty('SHEET_ID'));
  const rules = readFocus_(ss);
  let rows = filterRows_(readRows_(getListSheet_(ss)), p);
  if (String(p.focus) === 'true') rows = rows.filter(r => focusOf_(r, rules));
  const rec = readRecommend_(ss);
  if (p.recommend) rows = rows.filter(r => recommendFilter_(r, rec, p.recommend));
  const lecturers = lecturerMap_(ss);
  const items = rows.slice(0, MAX_ROWS).map(r => Object.assign(toItem_(r, lecturers, rules), recommendOf_(r, rec)));
  const res = { count: rows.length, returned: items.length, conditions: describe_(p), items: items,
                focus_count: rows.filter(r => focusOf_(r, rules)).length };
  // 一覧に載っていない集中会場（表彰式・大会など）も、期間内なら別枠で返す
  if (String(p.focus) === 'true') res.focus_unlisted = unlistedFocus_(ss, rules, p);
  if (p.format === 'pdf' || p.format === 'calendar') {
    const file = p.format === 'calendar' ? makeCalendarPdf_(ss, rows, res.conditions, lecturers, rules)
      : makePdf_(ss, rows, res.conditions, lecturers, rules);
    res.pdf_url = file.getUrl();
    res.pdf_name = file.getName();
  }
  return json_(res);
}

function filterRows_(rows, p) {
  const types = splitList_(p.type).map(t => t.toUpperCase());
  const prefs = splitList_(p.pref);
  const lecturer = (p.lecturer || '').replace(/\s/g, '');
  const venue = (p.venue || '').replace(/\s/g, '');
  const from = p.month ? monthStart_(p.month) : parseDate_(p.from || '');
  const to = p.month ? monthEnd_(p.month) : parseDate_(p.to || '');
  const includeCanceled = String(p.include_canceled || 'true') !== 'false';
  const closed = String(p.closed) === 'true';  // クローズの回（種別の頭がC：CBE・CBT など）
  return rows.filter(r => {
    if (closed && !/^C/i.test(String(r[2]))) return false;
    const d = parseDate_(r[0]);
    if (from && (!d || d < from)) return false;
    if (to && (!d || d > to)) return false;
    if (types.length && types.indexOf(String(r[2]).toUpperCase()) < 0) return false;
    // 「大阪」「大阪府」どちらでも当たるよう部分一致
    if (prefs.length && !prefs.some(x => String(r[4]).indexOf(x.replace(/[都道府県]$/, '')) === 0)) return false;
    if (lecturer && String(r[3]).replace(/\s/g, '').indexOf(lecturer) < 0) return false;
    if (venue && String(r[5]).replace(/\s/g, '').indexOf(venue) < 0) return false;
    if (!includeCanceled && String(r[5]).indexOf('（中止）') >= 0) return false;
    return true;
  });
}

function toItem_(r, lecturers, rules) {
  const t = String(r[1]).split('\n');
  const f = rules ? focusOf_(r, rules) : null;
  return { seminar_id: seminarId_(r), date: r[0] + (f ? '🔥' : ''), start: t[0] || '', end: t[1] || '', type: r[2], lecturer: r[3],
           lecturer_info: lecturersOf_(r[3], lecturers || {}).map(l => ({ display: l.display, motto: l.motto })),
           pref: r[4], venue: r[5], organizer: r[6], canceled: String(r[5]).indexOf('（中止）') >= 0,
           focus: !!f, mark: f ? '🔥' : '', focus_note: f ? f['内容'] : '' };
}

// ===== 講師（「講師」シート） =====
// 一覧の講師名（「林田 啓明、大坪 仁」のような複数人や「小林 智子（群馬県）」も可）を1人ずつ講師シートと照らし合わせる。
// 講師シートに無い人は名前だけを返す（推測で他の人の写真を付けない）。

function lecturerKey_(name) {
  return String(name || '').replace(/（[^）]*）|\([^)]*\)/g, '').replace(/[\s　]/g, '');
}

function lecturerMap_(ss) {
  const sh = ss.getSheetByName(LECTURER_SHEET_NAME);
  const map = {};
  if (!sh || sh.getLastRow() < 2) return map;
  sh.getRange(2, 1, sh.getLastRow() - 1, 5).getDisplayValues().forEach(r => {
    if (!r[0]) return;
    map[lecturerKey_(r[0])] = { name: r[0], pref: r[1], display: r[2] || lecturerKey_(r[0]) + (r[1] ? '（' + r[1] + '）' : ''),
                               motto: r[3], photo: r[4] };
  });
  return map;
}

function lecturersOf_(text, map) {
  return String(text || '').split(/[、,，]/).map(n => n.trim()).filter(Boolean)
    .map(n => map[lecturerKey_(n)] || { name: n, display: n, motto: '', photo: '' });
}

// 写真はドライブの非公開ファイルのまま、PDFに埋め込む（共有設定は変えない）
function lecturerPhoto_(id, cache) {
  if (!id) return '';
  if (!(id in cache)) {
    try {
      const b = DriveApp.getFileById(id).getBlob();
      cache[id] = 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
    } catch (err) {
      cache[id] = '';
    }
  }
  return cache[id];
}

function makePdf_(ss, rows, title, lecturers, rules) {
  const hot = r => rules && focusOf_(r, rules);  // 集中会場は日付の横に🔥
  const esc = v => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const photos = {};
  // 講師欄：写真を名前の横、一言を名前の下に
  const lecturerCell = text => lecturersOf_(text, lecturers || lecturerMap_(ss)).map(l => {
    const src = lecturerPhoto_(l.photo, photos);
    return '<table class="l"><tr><td class="lp">' + (src ? '<img src="' + src + '">' : '') + '</td><td>'
      + '<b>' + esc(l.display) + '</b>' + (l.motto ? '<br><span class="m">' + esc(l.motto) + '</span>' : '') + '</td></tr></table>';
  }).join('');
  const body = rows.map(r => '<tr>' + [r[0] + (hot(r) ? '🔥' : ''), esc(r[1]).replace('\n', '<br>'), r[2], lecturerCell(r[3]), r[4], r[5], r[6]]
    .map((v, i) => '<td' + (i === 1 ? ' class="t"' : i === 3 ? ' class="lc"' : '') + '>' + (i === 1 || i === 3 ? v : esc(v)) + '</td>').join('') + '</tr>').join('');
  const html = '<html><head><meta charset="utf-8"><style>'
    + 'body{font-family:sans-serif;font-size:9pt}h1{font-size:13pt}'
    + 'table{border-collapse:collapse;width:100%}th,td{border:1px solid #999;padding:3px 4px;vertical-align:middle}'
    + 'th{background:#eee}td.t{text-align:center;white-space:nowrap}td.lc{width:34%}'
    + 'table.l{width:100%;border:none}table.l td{border:none;padding:1px 2px}td.lp{width:40px}td.lp img{width:38px;height:38px;border-radius:4px}'
    + 'span.m{font-size:7.5pt;color:#555}</style></head><body>'
    + '<h1>全厚済セミナー一覧（' + esc(title) + '）</h1>'
    + '<p>' + rows.length + '件　作成：' + Utilities.formatDate(new Date(), TZ, 'yyyy/MM/dd HH:mm') + '</p>'
    + '<table><tr>' + HEADERS.map(h => '<th>' + h + '</th>').join('') + '</tr>' + body + '</table>'
    + (rules && rows.some(hot) ? '<p>🔥＝集中会場（絶対行くべき回）</p>' : '') + '</body></html>';
  const name = 'セミナー一覧_' + title.replace(/[\\\/:*?"<>|\s]/g, '_') + '_'
    + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd_HHmm') + '.pdf';
  const blob = Utilities.newBlob(html, 'text/html', 'list.html').getAs(MimeType.PDF).setName(name);
  return getSubFolder_(ss, PDF_FOLDER).createFile(blob);
}

// 種別ごとの色（カードの枠と種別の文字に使う）。ここに無い種別は灰色。
const TYPE_COLORS = { PBS: '#d9480f', BE: '#1c6dd0', BT: '#2b8a3e', BS: '#8e44ad', 'コンベンション': '#b8860b' };
const typeColor_ = t => TYPE_COLORS[String(t).toUpperCase()] || TYPE_COLORS[String(t)] || '#666666';

// カレンダー形式のPDF（format=calendar）。月ごとに1ページ、日曜はじまり。
// 1回ごとに講師の顔写真を大きく出し、その下に時間・種別・講師名（都道府県）・会場を書く。一言は一覧PDFの方に載せる。
function makeCalendarPdf_(ss, rows, title, lecturers, rules) {
  const esc = v => String(v).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const map = lecturers || lecturerMap_(ss);
  const photos = {};
  const byDay = {};
  rows.forEach(r => {
    const d = parseDate_(r[0]);
    if (!d) return;
    const k = Utilities.formatDate(d, TZ, 'yyyyMMdd');
    (byDay[k] = byDay[k] || []).push(r);
  });
  const months = Object.keys(byDay).map(k => k.slice(0, 6)).filter((m, i, a) => a.indexOf(m) === i).sort();

  const card = r => {
    const t = String(r[1]).split('\n');
    const ls = lecturersOf_(r[3], map);
    const canceled = String(r[5]).indexOf('（中止）') >= 0;
    const imgs = ls.map(l => {
      const src = lecturerPhoto_(l.photo, photos);
      return src ? '<img class="' + (ls.length > 1 ? 'f2' : 'f1') + '" src="' + src + '">' : '';
    }).join('');
    const c = typeColor_(r[2]);
    return '<div class="ev' + (canceled ? ' cx' : '') + '" style="border-color:' + c + '">'
      + (imgs ? '<div class="ph">' + imgs + '</div>' : '')
      + '<div class="tm">' + (rules && focusOf_(r, rules) ? '🔥' : '') + esc(t[0] || '') + (t[1] ? '〜' + esc(t[1]) : '') + ' <b class="ty" style="color:' + c + '">' + esc(r[2]) + '</b>'
      + (canceled ? ' <b class="cl">中止</b>' : '') + '</div>'
      + '<div class="nm">' + ls.map(l => esc(l.display)).join('<br>') + '</div>'
      + '<div class="vn">' + esc(String(r[4]).replace(/[都道府県]$/, '')) + '・' + esc(String(r[5]).replace('（中止）', '')) + '</div>'
      + '</div>';
  };

  const pages = months.map((ym, mi) => {
    const y = Number(ym.slice(0, 4)), m = Number(ym.slice(4, 6));
    const first = new Date(y, m - 1, 1), days = new Date(y, m, 0).getDate();
    const cells = [];
    for (let i = 0; i < first.getDay(); i++) cells.push('<td class="em"></td>');
    for (let day = 1; day <= days; day++) {
      const dow = (first.getDay() + day - 1) % 7;
      const evs = byDay[ym + ('0' + day).slice(-2)] || [];
      cells.push('<td class="dy' + (dow === 0 ? ' su' : dow === 6 ? ' sa' : '') + (evs.length ? '' : ' no') + '">'
        + '<div class="dn">' + day + (rules && evs.some(r => focusOf_(r, rules)) ? '🔥' : '') + '</div>' + evs.map(card).join('') + '</td>');
    }
    while (cells.length % 7) cells.push('<td class="em"></td>');
    let body = '';
    for (let i = 0; i < cells.length; i += 7) body += '<tr>' + cells.slice(i, i + 7).join('') + '</tr>';
    const types = [];
    Object.keys(byDay).filter(k => k.slice(0, 6) === ym)
      .forEach(k => byDay[k].forEach(r => { if (types.indexOf(r[2]) < 0) types.push(r[2]); }));
    const legend = types.map(t => '<b style="color:' + typeColor_(t) + '">■' + esc(t) + '</b>').join('　');
    const count = Object.keys(byDay).filter(k => k.slice(0, 6) === ym).reduce((n, k) => n + byDay[k].length, 0);
    return '<div class="pg"' + (mi ? ' style="page-break-before:always"' : '') + '>'
      + '<h1>' + y + '年' + m + '月　<span class="sub">全厚済セミナー（' + esc(title) + '）' + count + '件</span>　<span class="lg">' + legend + '</span></h1>'
      + '<table class="cal"><tr>' + WEEK.map((w, i) => '<th class="' + (i === 0 ? 'su' : i === 6 ? 'sa' : '') + '">' + w + '</th>').join('') + '</tr>'
      + body + '</table></div>';
  }).join('');

  const html = '<html><head><meta charset="utf-8"><style>'
    + 'body{font-family:sans-serif;font-size:7pt;margin:0}h1{font-size:15pt;margin:0 0 6px}span.sub{font-size:8.5pt;color:#555;font-weight:normal}'
    + 'table.cal{border-collapse:collapse;width:100%;table-layout:fixed}table.cal tr{page-break-inside:avoid}div.ev{page-break-inside:avoid}'
    // Google の PDF 変換ではセルの背景色が出ないため、見出し・中止は文字色と罫線で区別する
    + 'table.cal th{color:#2f4f6f;font-size:10pt;font-weight:bold;padding:3px;border:1px solid #bbb;border-bottom:3px solid #2f4f6f}'
    + 'table.cal th.su{color:#c0392b;border-bottom-color:#c0392b}table.cal th.sa{color:#2a62b8;border-bottom-color:#2a62b8}'
    + 'table.cal td{border:1px solid #bbb;vertical-align:top;padding:2px;height:62px}td.em{background:#f4f4f4}td.no{background:#fbfbfb}'
    + 'div.dn{font-weight:bold;font-size:9pt;color:#333}td.su div.dn{color:#c0392b}td.sa div.dn{color:#2a62b8}'
    + 'div.ev{border:2px solid #999;border-top-width:5px;border-radius:4px;margin:2px 0 3px;padding:2px;text-align:center}'
    + 'div.ev.cx{border-style:dashed}span.lg{font-size:10pt}div.ev.cx div.tm,div.ev.cx div.nm,div.ev.cx div.vn{color:#999}div.ph{margin:1px 0}'
    + 'img.f1{width:44px;height:44px;border-radius:5px}img.f2{width:32px;height:32px;border-radius:4px;margin:0 1px}'
    + 'div.tm{font-size:8pt}b.ty{font-size:9pt}b.cl{color:#b03a3a}div.nm{font-weight:bold;font-size:8.5pt;line-height:1.25}div.vn{font-size:7pt;color:#444;line-height:1.2}'
    + '</style></head><body>' + (pages || '<p>該当するセミナーはありません。</p>') + '</body></html>';
  const name = 'セミナーカレンダー_' + title.replace(/[\\\/:*?"<>|\s]/g, '_') + '_'
    + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd_HHmm') + '.pdf';
  const blob = Utilities.newBlob(html, 'text/html', 'calendar.html').getAs(MimeType.PDF).setName(name);
  return getSubFolder_(ss, PDF_FOLDER).createFile(blob);
}

function describe_(p) {
  const parts = [];
  if (p.month) parts.push(p.month.replace('-', '年') + '月');
  if (p.from || p.to) parts.push((p.from || '') + '〜' + (p.to || ''));
  if (p.type) parts.push(p.type);
  if (p.pref) parts.push(p.pref);
  if (p.lecturer) parts.push('講師:' + p.lecturer);
  if (p.venue) parts.push('会場:' + p.venue);
  if (String(p.include_canceled) === 'false') parts.push('中止除く');
  if (String(p.focus) === 'true') parts.push('🔥集中会場');
  if (p.recommend) parts.push('おすすめ（' + p.recommend + '）');
  if (String(p.closed) === 'true') parts.push('クローズ');
  return parts.length ? parts.join('・') : '全件';
}

function splitList_(v) {
  return String(v || '').split(/[,、，\s]+/).filter(Boolean);
}

function monthStart_(ym) {
  const m = String(ym).match(/(\d{4})\D+(\d{1,2})/);
  return m ? new Date(Number(m[1]), Number(m[2]) - 1, 1) : null;
}

function monthEnd_(ym) {
  const m = String(ym).match(/(\d{4})\D+(\d{1,2})/);
  return m ? new Date(Number(m[1]), Number(m[2]), 0) : null;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ウェブアプリのURLを「ChatGPT設定」シートのB1に貼ってから実行すると、
// カスタムGPTにそのまま貼れる「指示文」と「スキーマ」を作る。
function chatgptSettings() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = ss.getSheetByName(GPT_SHEET_NAME) || ss.insertSheet(GPT_SHEET_NAME);
  const url = String(sh.getRange('B1').getValue() || '').trim();
  sh.getRange('A1').setValue('ウェブアプリURL（ここに貼る→）');
  const m = url.match(/^https:\/\/script\.google\.com(\/macros\/s\/[^\/]+\/exec)/);
  if (!m) {
    sh.getRange('A3').setValue('B1にウェブアプリのURL（https://script.google.com/macros/s/…/exec）を貼ってから再実行してください。');
    return;
  }
  const token = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  const schema = {
    openapi: '3.1.0',
    info: { title: '全厚済セミナー一覧', version: '1.1.0' },
    servers: [{ url: 'https://script.google.com' }],
    paths: {},
  };
  schema.paths[m[1]] = { get: {
    operationId: 'searchSeminars',
    summary: '全厚済セミナー一覧を条件で検索し、必要ならPDFを作る',
    parameters: [
      { name: 'token', in: 'query', required: true, schema: { type: 'string', enum: [token] }, description: '合言葉（常にこの値）' },
      { name: 'type', in: 'query', schema: { type: 'string' }, description: '種別。PBS, BE, BT, コンベンション。複数はカンマ区切り' },
      { name: 'pref', in: 'query', schema: { type: 'string' }, description: '都道府県。例: 大阪, 兵庫。複数はカンマ区切り' },
      { name: 'month', in: 'query', schema: { type: 'string' }, description: '対象月 yyyy-mm。例: 2026-12' },
      { name: 'from', in: 'query', schema: { type: 'string' }, description: '開始日 yyyy/mm/dd（monthと併用しない）' },
      { name: 'to', in: 'query', schema: { type: 'string' }, description: '終了日 yyyy/mm/dd（monthと併用しない）' },
      { name: 'lecturer', in: 'query', schema: { type: 'string' }, description: '講師名（部分一致）' },
      { name: 'focus', in: 'query', schema: { type: 'string' }, description: 'true で集中会場（🔥）だけ。結果の focus=true の回には🔥を付けて表示する' },
      { name: 'venue', in: 'query', schema: { type: 'string' }, description: '会場名（部分一致）' },
      { name: 'include_canceled', in: 'query', schema: { type: 'string', enum: ['true', 'false'] }, description: '中止の回を含めるか。既定 true' },
      { name: 'format', in: 'query', schema: { type: 'string', enum: ['json', 'pdf', 'calendar'] }, description: 'pdf=一覧表のPDF、calendar=顔写真入りカレンダーのPDF。作成しURLを返す' },
    ],
    responses: { '200': { description: '検索結果' } },
  } };
  addAttendanceParams_(schema.paths[m[1]].get);  // 参加者管理（参加者管理.gs）
  // 2026-11 以降、GPTは確認専用（登録・変更は Claude）。B4・B5 は確認専用の設定を書く
  const ro = gptSettings_(url);
  const instructions = [
    'あなたはJPの秘書です。全厚済セミナーの予定を seminarApi アクションで調べて答えます。',
    '・「PBSだけ」「大阪だけ」「12月」「来月」などの条件を type / pref / month に変換して呼び出す。月は今日の日付から yyyy-mm に直す。',
    '・「1月」のように月だけ言われたら、今日以降で一番近いその月（例：今が2026年10月なら2027年1月）として扱う。',
    '・「PDFにして」「PDFで」と言われたら format=pdf で呼び出し、返ってきた pdf_url を伝える。「カレンダーで」「カレンダーに落とし込んで」なら format=calendar（顔写真入りの月間カレンダーPDF）。自分でカレンダーを作り直さない。',
    '・回答の並びは必ず「開催日｜時間（開始〜終了）｜種別｜講師名｜都道府県｜会場｜主催者」。',
    '・音声で読み上げるときは、件数を先に言い、そのあと日付順に「日付・時間・講師・会場」を簡潔に読む。10件を超えるときは最初の10件を読み、残りは画面のリストかPDFを案内する。',
    '・中止の回（canceled=true）は必ず「中止」と伝える。',
    '・会場名の「…※」は元画面で名前が切れている印。推測で補わない。',
    '・データに無いことは推測せず「一覧に無い」と答える。',
    '・講師は lecturer_info の display（例：青木弘幸（群馬県））で示し、motto（一言）があれば名前の下に添える。lecturer_info に無い情報は補わない。',
  ].join('\n') + attendanceInstructions_();
  sh.getRange('A3:B5').setValues([
    ['使い方', 'ChatGPT → GPTを作成 → 構成：「指示」にB4、アクション →「スキーマ」にB5を貼る（認証：なし）'],
    ['指示（Instructions）', ro.instructions || instructions],
    ['スキーマ（Schema）', ro.schema || JSON.stringify(schema, null, 2)],
  ]);
  sh.getRange('B3:B5').setWrap(true).setVerticalAlignment('top');
  sh.setColumnWidth(1, 160);
  sh.setColumnWidth(2, 700);
}

// ===== 集中会場（絶対行くべき回に🔥を付ける） =====
// 集中会場シート：開催日｜地域｜講師｜種別｜内容。一覧の回と「同じ日・同じ地域・講師（または種別）が合う」時に🔥。
// 「集中会場…csv」を取り込み待ちに置くとシートを丸ごと入れ替える。
const FOCUS_SHEET = '集中会場';
const FOCUS_HEADERS = ['開催日', '地域', '講師', '種別', '内容'];
const FOCUS_REGIONS = { '大阪': ['大阪府'], '名古屋岐阜': ['愛知県', '岐阜県'], '名古屋': ['愛知県'], '岐阜': ['岐阜県'], '福岡': ['福岡県'] };

function focusSheet_(ss) {
  let sh = ss.getSheetByName(FOCUS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(FOCUS_SHEET);
    sh.getRange(1, 1, 1, FOCUS_HEADERS.length).setValues([FOCUS_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function readFocus_(ss) {
  const sh = ss.getSheetByName(FOCUS_SHEET);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, FOCUS_HEADERS.length).getDisplayValues()
    .filter(r => r[0])
    .map(r => FOCUS_HEADERS.reduce((o, h, i) => (o[h] = String(r[i]).trim(), o), {}));
}

function importFocus_(ss, file) {
  const csv = Utilities.parseCsv(file.getBlob().getDataAsString('UTF-8'))
    .filter(l => l.length >= 2 && l[0] && l[0] !== FOCUS_HEADERS[0])
    .map(l => FOCUS_HEADERS.map((h, i) => i === 0 && parseDate_(l[0]) ? formatDate_(parseDate_(l[0])) : String(l[i] || '').trim()));
  const sh = focusSheet_(ss);
  if (sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, FOCUS_HEADERS.length).clearContent();
  if (csv.length) sh.getRange(2, 1, csv.length, FOCUS_HEADERS.length).setNumberFormat('@').setValues(csv);
  sortAndFormat_(ss);  // 一覧の色もすぐ塗り直す
}

// 一覧の1行が集中会場なら、その集中会場の行を返す
function focusOf_(r, rules) {
  const d = parseDate_(r[0]);
  if (!d || !rules.length) return null;
  const day = formatDate_(d);
  const lec = String(r[3]).replace(/\s/g, '');
  return rules.filter(f => {
    const fd = parseDate_(f['開催日']);
    if (!fd || formatDate_(fd) !== day) return false;
    const prefs = FOCUS_REGIONS[f['地域']] || splitList_(f['地域']);
    if (prefs.length && !prefs.some(x => String(r[4]).indexOf(x.replace(/[都道府県]$/, '')) === 0)) return false;
    const names = splitList_(String(f['講師']).replace(/[・＆&]/g, ','));
    const types = String(f['種別']).toUpperCase().split(/[\/,、]+/).filter(Boolean);
    if (!names.length && !types.length) return false;
    if (names.length && !names.some(n => lec.indexOf(n) >= 0)) return false;
    if (types.length && types.indexOf(String(r[2]).toUpperCase()) < 0) return false;
    return true;
  })[0] || null;
}

// 期間内で一覧のどの回にも当たらない集中会場
function unlistedFocus_(ss, rules, p) {
  const rows = readRows_(getListSheet_(ss));
  const from = p.month ? monthStart_(p.month) : parseDate_(p.from || '');
  const to = p.month ? monthEnd_(p.month) : parseDate_(p.to || '');
  return rules.filter(f => {
    const d = parseDate_(f['開催日']);
    if (!d || (from && d < from) || (to && d > to)) return false;
    return !rows.some(r => focusOf_(r, [f]));
  }).map(f => ({ date: f['開催日'], region: f['地域'], lecturer: f['講師'], type: f['種別'], note: f['内容'], mark: '🔥' }));
}

// 一覧シートの集中会場の行は、開催日の横に🔥を付けてオレンジにする（読む時は🔥を外すので検索・重複判定には影響しない）
function paintFocus_(ss, sh, rows) {
  if (!rows.length) return;
  const rules = readFocus_(ss);
  const hot = rows.map(r => !!focusOf_(r, rules));
  sh.getRange(2, 1, rows.length, 1).setValues(rows.map((r, i) => [r[0] + (hot[i] ? '🔥' : '')]));
  sh.getRange(2, 1, rows.length, HEADERS.length).setBackgrounds(hot.map(h => HEADERS.map(() => h ? '#ffe0b2' : null)));
}

// action=focus：集中会場の一覧と、一覧のどの回に当たったか
function listFocus_(ss) {
  const rules = readFocus_(ss);
  const rows = readRows_(getListSheet_(ss));
  return { count: rules.length, focus: rules.map(f => ({ date: f['開催日'], region: f['地域'], lecturer: f['講師'], type: f['種別'], note: f['内容'],
    matched: rows.filter(r => focusOf_(r, [f])).map(r => toItem_(r, null, null)) })) };
}

// ===== おすすめ講師・おすすめ会場 =====
// 「おすすめ講師」シート：講師｜理由、「おすすめ会場」シート：会場｜地域｜理由。
// 取り込み待ちに「おすすめ講師…csv」「おすすめ会場…csv」を置くと、そのシートを丸ごと入れ替える。
const REC_LECTURER_SHEET = 'おすすめ講師';
const REC_LECTURER_HEADERS = ['講師', '理由'];
const REC_VENUE_SHEET = 'おすすめ会場';
const REC_VENUE_HEADERS = ['会場', '地域', '理由'];

function readSheetObjects_(ss, name, headers) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).getDisplayValues().filter(r => r[0])
    .map(r => headers.reduce((o, h, i) => (o[h] = String(r[i]).trim(), o), {}));
}

function readRecommend_(ss) {
  return { lecturers: readSheetObjects_(ss, REC_LECTURER_SHEET, REC_LECTURER_HEADERS),
           venues: readSheetObjects_(ss, REC_VENUE_SHEET, REC_VENUE_HEADERS) };
}

function importSheetCsv_(ss, file, name, headers) {
  const rows = Utilities.parseCsv(file.getBlob().getDataAsString('UTF-8'))
    .filter(l => l[0] && l[0] !== headers[0]).map(l => headers.map((h, i) => String(l[i] || '').trim()));
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  if (sh.getLastRow() >= 2) sh.getRange(2, 1, sh.getLastRow() - 1, headers.length).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, headers.length).setNumberFormat('@').setValues(rows);
}

// 一覧の1行のおすすめ講師・おすすめ会場
function recommendOf_(r, rec) {
  const lec = String(r[3]).replace(/\s/g, '');
  const venue = String(r[5]).replace(/\s/g, '');
  const ls = rec.lecturers.filter(x => lec.indexOf(String(x['講師']).replace(/\s/g, '')) >= 0);
  const vs = rec.venues.filter(x => venue.indexOf(String(x['会場']).replace(/\s/g, '')) >= 0
    && (!x['地域'] || (FOCUS_REGIONS[x['地域']] || splitList_(x['地域'])).some(y => String(r[4]).indexOf(y.replace(/[都道府県]$/, '')) === 0)));
  return { recommended_lecturers: ls.map(x => ({ name: x['講師'], reason: x['理由'] })),
           recommended_venue: vs.length ? { name: vs[0]['会場'], reason: vs[0]['理由'] } : null };
}

function recommendFilter_(r, rec, kind) {
  const o = recommendOf_(r, rec);
  if (kind === 'lecturer') return o.recommended_lecturers.length > 0;
  if (kind === 'venue') return !!o.recommended_venue;
  return o.recommended_lecturers.length > 0 || !!o.recommended_venue;
}

// action=guide：ChatGPT・Claude が台帳の決まりごとと、おすすめ・集中会場をまとめて知るための案内
function seminarGuide_(ss) {
  const rules = readFocus_(ss);
  const rows = readRows_(getListSheet_(ss));
  const rec = readRecommend_(ss);
  const types = [];
  rows.forEach(r => { if (types.indexOf(r[2]) < 0) types.push(r[2]); });
  return {
    types_in_list: types,
    type_rules: {
      PBS: 'PBS', BE: 'BE', BT: 'BT', BS: 'BS', BM: 'BM', 'コンベンション': 'コンベンション（大会）', '分科会': '分科会',
      'C+種別': '頭のCはクローズ（例 CBE＝クローズBE、CBT＝クローズBT）。closed=true でクローズの回だけ',
    },
    marks: {
      '🔥': '集中会場（JPが指定した絶対行くべき回）。開催日の横に付く。focus=true で集中会場だけ',
      '⭐講師': 'おすすめ講師（recommended_lecturers）。recommend=lecturer で絞り込み',
      '📍会場': 'おすすめ会場（recommended_venue）。recommend=venue で絞り込み',
      '（中止）': '中止の回（canceled=true）',
      '…※': '元画面で名前が切れている。推測で補わない',
    },
    recommended_lecturers: rec.lecturers.map(x => ({ name: x['講師'], reason: x['理由'] })),
    recommended_venues: rec.venues.map(x => ({ name: x['会場'], region: x['地域'], reason: x['理由'] })),
    focus: rules.map(f => ({ date: f['開催日'], region: f['地域'], note: f['内容'],
      listed: rows.filter(r => focusOf_(r, [f])).map(r => ({ date: r[0], time: String(r[1]).replace('\n', '〜'), type: r[2], lecturer: r[3], venue: r[5] })) })),
    list_count: rows.length,
  };
}

// ===== ChatGPT（セミナー台帳GPT）の設定：確認専用 =====
// 登録・変更は Claude で行う決まり（JP指定）なので、GPTには読み取りのアクションだけを渡す。
function gptSettings_(url) {
  const m = String(url || '').match(/^https:\/\/script\.google\.com(\/(?:a\/[^\/]+\/)?macros\/s\/[^\/]+\/exec)/);
  if (!m) return { error: 'no_url' };
  const token = PropertiesService.getScriptProperties().getProperty('API_TOKEN');
  const q = (name, desc, extra) => Object.assign({ name: name, in: 'query', schema: { type: 'string' }, description: desc }, extra || {});
  const schema = { openapi: '3.1.0', info: { title: '全厚済セミナー台帳（確認用）', version: '2.0.0' },
    servers: [{ url: 'https://script.google.com' }], paths: {} };
  schema.paths[m[1]] = { get: {
    operationId: 'seminarLedger',
    summary: '全厚済セミナー台帳の確認（セミナー検索・集中会場・おすすめ・参加者名簿・人別の予定）。登録・変更はできない',
    parameters: [
      q('token', '合言葉（常にこの値）', { required: true, schema: { type: 'string', enum: [token] } }),
      q('action', 'search=セミナー検索（既定）/ guide=決まりごと・おすすめ講師・おすすめ会場・集中会場の一覧 / focus=集中会場と当たった回 / roster=セミナーの参加者名簿 / history=人が参加予定のセミナー / people=人物検索 / followups=連絡リスト / changes=変更履歴',
        { schema: { type: 'string', enum: ['search', 'guide', 'focus', 'roster', 'history', 'people', 'followups', 'changes'] } }),
      q('type', '種別 PBS/BE/BT/BS/BM/コンベンション/分科会/CBE/CBT など。複数はカンマ区切り。クローズは頭にC'),
      q('closed', 'true でクローズの回（CBE・CBT など）だけ'),
      q('pref', '都道府県。例 大阪, 兵庫。複数はカンマ区切り'),
      q('month', '対象月 yyyy-mm'), q('from', '開始日 yyyy/mm/dd'), q('to', '終了日 yyyy/mm/dd'),
      q('lecturer', '講師名（部分一致、姓だけでよい）'), q('venue', '会場名（部分一致）'),
      q('focus', 'true で集中会場（🔥）だけ。一覧に無い集中会場は focus_unlisted に入る'),
      q('recommend', 'lecturer=おすすめ講師の回 / venue=おすすめ会場の回 / any=どちらか', { schema: { type: 'string', enum: ['lecturer', 'venue', 'any'] } }),
      q('include_canceled', '中止の回を含めるか。既定 true', { schema: { type: 'string', enum: ['true', 'false'] } }),
      q('format', 'pdf=一覧表PDF、calendar=顔写真入りカレンダーPDF（search・roster・history）', { schema: { type: 'string', enum: ['json', 'pdf', 'calendar'] } }),
      q('seminar_id', 'roster：セミナーID（検索結果の seminar_id）'),
      q('date', 'roster：開催日 yyyy-mm-dd（seminar_id が無い時）'), q('start', 'roster：開始時刻 hh:mm'),
      q('name', 'history・people・changes：氏名（さん付け不要）'),
      q('status', 'history の絞り込み（参加予定 など）'),
      q('sort', 'roster：new で未登録新規→登録済み新規→その他'), q('new_only', 'roster：true で新規の人だけ'),
      q('kind', 'followups：waiting/today/not_followed'), q('limit', 'changes の件数'),
    ],
    responses: { '200': { description: '結果' } },
  } };
  const instructions = [
    'あなたはJPの秘書です。全厚済セミナー台帳（Googleスプレッドシート）を seminarLedger アクションで調べて答えます。台帳の確認専用で、登録・変更はできません。',
    '【必ず守る】',
    '・答える前に必ず seminarLedger を呼ぶ。記憶や推測で答えない。データに無いことは「台帳に無い」と答える。',
    '・参加者の追加・不参加・変更を頼まれたら「登録・変更はClaudeでお願いします」と答える。',
    '・日付は今日を基準に直す。月だけなら今日以降で一番近いその月。',
    '【セミナー検索 action=search】',
    '・「PBSだけ」「大阪」「12月」「岡田さんの回」などを type / pref / month / lecturer に変換する。',
    '・並びは「開催日｜時間（開始〜終了）｜種別｜講師名｜都道府県｜会場｜主催者」。',
    '・種別：頭のCはクローズ（CBE＝クローズBE、CBT＝クローズBT）。「クローズの回」は closed=true。コンベンション・分科会もそのまま種別にある。',
    '・中止（canceled=true）は「中止」と書く。会場の「…※」は名前が切れている印で、補わない。',
    '・PDF は format=pdf、カレンダーは format=calendar で、返った pdf_url を伝える。',
    '【印（必ず表示する）】',
    '・🔥＝集中会場（絶対行くべき回）。focus=true の回は開催日の横に🔥（date に付いている）。「集中会場」「絶対行くべき」は focus=true で呼び、focus_unlisted（一覧に無い表彰式・大会など）も🔥付きで別枠に書く。',
    '・⭐＝おすすめ講師（recommended_lecturers に名前がある回）。講師名の横に⭐と理由を添える。「おすすめ講師」は recommend=lecturer。',
    '・📍＝おすすめ会場（recommended_venue がある回）。会場の横に📍と理由。「おすすめ会場」は recommend=venue。',
    '・「おすすめは？」「どの講師がいい？」と聞かれたら action=guide を呼び、recommended_lecturers・recommended_venues・focus を答える。おすすめが空なら「まだ登録されていません」。',
    '・講師は lecturer_info の display（例 青木弘幸（群馬県））で示し、motto があれば添える。',
    '【参加者の確認】',
    '・「このセミナーの参加者」→ action=roster（seminar_id、無ければ date・lecturer）。groups の順にリーダーごとに並べ、参加予定の人数を書く。リーダー（不参加）は参加人数に数えず「リーダー：〇〇」。',
    '・名前の後ろ：◎＝未登録新規、◯⭐＝登録済み新規（new_kind）、※＝チケット確保（ticket）。ticket_spare=true は「チケット余り」と書く。「新規優先」は sort=new。',
    '・「〇〇さんはどこに参加予定？」→ action=history, name, status=参加予定。',
    '・音声で読む時は件数を先に言い、10件を超えたら最初の10件と残りの件数を伝え、画面かPDFを案内する。',
  ].join('\n');
  return { instructions: instructions, instructions_length: instructions.length, schema: JSON.stringify(schema, null, 2) };
}
