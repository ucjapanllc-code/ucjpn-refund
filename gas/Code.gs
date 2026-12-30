/**
 * UCJapan 返金依頼フォーム API（Google Apps Script）
 *
 * スプレッドシートの「拡張機能 > Apps Script」に貼り付けて使う（コンテナバインド）。
 * スクリプトプロパティ:
 *   ADMIN_KEY      管理画面用のキー（長いランダム文字列）
 *   FORM_URL       申請者フォーム(index.html)の公開URL
 *   PDF_FOLDER_ID  返金依頼書PDFを保存するDriveフォルダのID
 *   NOTIFY_EMAIL   （任意）申請があったときに通知するメールアドレス
 *   STAFF          登録担当の選択肢（カンマ区切り）
 */

const SHEET_NAME = '返金依頼';

// [キー, シートの見出し]
const COLS = [
  ['id', '依頼番号'], ['token', 'トークン'], ['status', 'ステータス'],
  ['createdAt', '登録日時'], ['createdBy', '登録担当'],
  ['contractName', '契約者氏名'], ['property', '物件名・号室'],
  ['refundType', '返金種別'], ['breakdownJson', '内訳(JSON)'], ['amount', '返金額'],
  ['feeBearer', '送金手数料'], ['internalNote', '社内メモ'],
  ['submittedAt', '申請日時'], ['lang', '申請言語'], ['agreedAmount', '同意時の返金額'],
  ['accountCountry', '口座の国'], ['holderIsContractor', '名義=契約者'], ['accountHolder', '口座名義'],
  ['bankName', '銀行名'], ['branchName', '支店名'], ['accountType', '口座種別'], ['accountNumber', '口座番号'],
  ['swift', 'SWIFT'], ['postalCode', '郵便番号'], ['address', '住所'], ['email', 'メール'], ['birthDate', '生年月日'],
  ['consentContent', '同意:返金内容'], ['consentThirdParty', '同意:振込先指定'],
  ['confirmedAt', 'UC確認日時'], ['pdfUrl', 'PDF'], ['paidAt', '振込日'],
  ['jDate', '仕訳:取引日'], ['jDebit', '仕訳:借方科目'], ['jCredit', '仕訳:貸方科目'], ['jAmount', '仕訳:金額'],
  ['jTax', '仕訳:税区分'], ['jPartner', '仕訳:取引先'], ['jMemo', '仕訳:摘要'],
  ['updatedAt', '更新日時'],
  ['caseNo', '案件番号'], // 列は必ず末尾に追加する（既存データの列がずれるため）
];
const KEYS = COLS.map(c => c[0]);

const STATUS = { CREATED: '登録済', SUBMITTED: '申請済', CONFIRMED: '確認済', PAID: '振込済', JOURNALED: '仕訳済' };
const REFUND_TYPES = ['contract_cancel', 'rental_cancel', 'trouble', 'other'];

// 管理画面から編集できない項目
const LOCKED = ['id', 'token', 'createdAt', 'submittedAt', 'agreedAmount', 'consentContent', 'consentThirdParty', 'pdfUrl', 'confirmedAt'];

/* ---------- エントリポイント ---------- */

function doGet() {
  return json_({ ok: true, service: 'ucjpn-refund' });
}

function doPost(e) {
  let req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'bad_request' });
  }
  try {
    // 申請者向け（トークンのみで操作）
    if (req.action === 'getCase') return json_(getCase_(req.token));
    if (req.action === 'submit') return json_(submit_(req.token, req.data || {}));

    // 以降は管理者のみ
    requireAdmin_(req.key);
    switch (req.action) {
      case 'ping': return json_({ ok: true });
      case 'createCase': return json_(createCase_(req.data || {}));
      case 'listCases': return json_(listCases_());
      case 'updateCase': return json_(updateCase_(req.id, req.data || {}));
      case 'savePdf': return json_(savePdf_(req.id, req.html, req.fileName));
    }
    return json_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json_({ ok: false, error: String(err && err.message || err) });
  }
}

/** 初回に一度だけ実行（シート作成と権限承認） */
function setup() {
  sheet_();
  const p = PropertiesService.getScriptProperties().getProperties();
  ['ADMIN_KEY', 'FORM_URL', 'PDF_FOLDER_ID'].forEach(k => {
    if (!p[k]) Logger.log('スクリプトプロパティ未設定: ' + k);
  });
  if (p.PDF_FOLDER_ID) DriveApp.getFolderById(p.PDF_FOLDER_ID).getName();
  Logger.log('setup 完了');
}

/* ---------- 申請者向け ---------- */

function getCase_(token) {
  const c = findByToken_(token);
  if (!c) return { ok: false, error: 'not_found' };
  if (c.status !== STATUS.CREATED) return { ok: true, submitted: true };
  return {
    ok: true,
    case: {
      id: c.id,
      contractName: c.contractName,
      property: c.property,
      refundType: c.refundType,
      breakdown: parseJson_(c.breakdownJson, []),
      amount: Number(c.amount) || 0,
      feeBearer: c.feeBearer,
    },
  };
}

function submit_(token, d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const c = findByToken_(token);
    if (!c) return { ok: false, error: 'not_found' };
    if (c.status !== STATUS.CREATED) return { ok: false, error: 'already_submitted' };
    const v = validateSubmission_(d);
    Object.assign(c, v, {
      status: STATUS.SUBMITTED,
      submittedAt: now_(),
      agreedAmount: c.amount,
      updatedAt: now_(),
    });
    writeRow_(c._row, c);
    notify_(c);
    return { ok: true, id: c.id };
  } finally {
    lock.releaseLock();
  }
}

function validateSubmission_(d) {
  const s = k => String(d[k] == null ? '' : d[k]).trim().slice(0, 300);
  const country = s('accountCountry');
  const out = {
    lang: s('lang') === 'ja' ? 'ja' : 'ko',
    accountCountry: country,
    holderIsContractor: s('holderIsContractor') === 'no' ? 'no' : 'yes',
    accountHolder: s('accountHolder').toUpperCase().replace(/\s+/g, ' '),
    bankName: s('bankName').replace(/\s+/g, ' '),
    accountNumber: s('accountNumber').replace(/[\s-]/g, ''),
    branchName: '', accountType: '', postalCode: '', address: '', email: '', birthDate: '',
    consentContent: d.consentContent === true ? '同意' : '',
    consentThirdParty: '',
  };
  if (!out.consentContent) throw new Error('consent_required');
  if (out.holderIsContractor === 'no') {
    if (d.consentThirdParty !== true) throw new Error('consent_required');
    out.consentThirdParty = '同意';
  }
  if (!out.accountHolder || !out.bankName || !/^\d{4,20}$/.test(out.accountNumber)) throw new Error('invalid_account');

  if (country === 'JP') {
    out.branchName = s('branchName');
    out.accountType = s('accountType');
    if (!out.branchName || ['普通', '当座', '貯蓄'].indexOf(out.accountType) < 0) throw new Error('invalid_account');
  } else if (country === 'KR') {
    if (!/^[A-Z][A-Z .,'\-]*$/.test(out.accountHolder)) throw new Error('invalid_holder');
    if (!/^[A-Za-z][A-Za-z0-9 .,&()'\-]*$/.test(out.bankName)) throw new Error('invalid_bank');
    out.postalCode = s('postalCode');
    out.address = s('address');
    out.email = s('email');
    out.birthDate = s('birthDate');
    if (!/^\d{5}$/.test(out.postalCode) || !out.address) throw new Error('invalid_address');
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(out.email)) throw new Error('invalid_email');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(out.birthDate)) throw new Error('invalid_birthdate');
  } else {
    throw new Error('invalid_country');
  }
  return out;
}

function notify_(c) {
  const to = PropertiesService.getScriptProperties().getProperty('NOTIFY_EMAIL');
  if (!to) return;
  try {
    MailApp.sendEmail(to, `【返金依頼】申請あり ${c.id} ${c.contractName}`,
      `依頼番号: ${c.id}\n契約者: ${c.contractName}\n物件: ${c.property}\n返金額: ${c.amount}円\n口座: ${c.accountCountry}\n\n管理画面で確認してください。`);
  } catch (err) {
    console.warn('notify failed', err);
  }
}

/* ---------- 管理者向け ---------- */

function requireAdmin_(key) {
  const k = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if (!k || !key || key !== k) throw new Error('unauthorized');
}

function createCase_(d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const breakdown = normalizeBreakdown_(d.breakdown);
    const amount = breakdown.reduce((a, b) => a + b.amount, 0);
    const str = k => String(d[k] == null ? '' : d[k]).trim().slice(0, 1000);
    if (!str('contractName')) throw new Error('契約者氏名が未入力です');
    if (REFUND_TYPES.indexOf(str('refundType')) < 0) throw new Error('返金種別が不正です');
    if (amount <= 0) throw new Error('返金額が0円以下です');

    const rows = readAll_();
    const today = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd');
    const seq = rows.filter(r => String(r.id).indexOf('R' + today) === 0).length + 1;
    const id = 'R' + today + '-' + ('0' + seq).slice(-2);
    const token = Utilities.getUuid().replace(/-/g, '');

    const c = {
      id, token, status: STATUS.CREATED, createdAt: now_(), createdBy: str('createdBy'),
      contractName: str('contractName'), property: str('property'),
      refundType: str('refundType'),
      breakdownJson: JSON.stringify(breakdown), amount,
      feeBearer: d.feeBearer === 'company' ? 'company' : 'applicant',
      internalNote: str('internalNote'), caseNo: str('caseNo'), updatedAt: now_(),
    };
    writeRow_(sheet_().getLastRow() + 1, c);
    return { ok: true, id, url: formUrl_(token) };
  } finally {
    lock.releaseLock();
  }
}

function listCases_() {
  const staff = (PropertiesService.getScriptProperties().getProperty('STAFF') || '')
    .split(/[,，、\n]/).map(s => s.trim()).filter(Boolean);
  return {
    ok: true,
    staff,
    cases: readAll_().map(r => {
      const o = Object.assign({}, r);
      delete o._row;
      o.url = formUrl_(r.token);
      o.breakdown = parseJson_(r.breakdownJson, []);
      return o;
    }),
  };
}

function updateCase_(id, d) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const c = readAll_().find(r => r.id === id);
    if (!c) throw new Error('not_found');
    Object.keys(d).forEach(k => {
      if (KEYS.indexOf(k) < 0 || LOCKED.indexOf(k) >= 0 || k === 'breakdownJson' || k === 'amount') return;
      c[k] = String(d[k] == null ? '' : d[k]).slice(0, 1000);
    });
    if (Array.isArray(d.breakdown)) {
      const bd = normalizeBreakdown_(d.breakdown);
      c.breakdownJson = JSON.stringify(bd);
      c.amount = bd.reduce((a, b) => a + b.amount, 0);
    }
    if (Object.values(STATUS).indexOf(c.status) < 0) throw new Error('ステータスが不正です');
    c.updatedAt = now_();
    writeRow_(c._row, c);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function savePdf_(id, html, fileName) {
  const folderId = PropertiesService.getScriptProperties().getProperty('PDF_FOLDER_ID');
  if (!folderId) throw new Error('PDF_FOLDER_ID が未設定です');
  if (!html) throw new Error('html が空です');
  const c = readAll_().find(r => r.id === id);
  if (!c) throw new Error('not_found');

  const name = String(fileName || ('返金依頼書_' + id)).replace(/[\\/:*?"<>|]/g, '_').slice(0, 120);
  const pdf = Utilities.newBlob(html, 'text/html', name + '.html').getAs('application/pdf').setName(name + '.pdf');
  const file = DriveApp.getFolderById(folderId).createFile(pdf);

  c.pdfUrl = file.getUrl();
  c.confirmedAt = now_();
  if (c.status === STATUS.SUBMITTED) c.status = STATUS.CONFIRMED;
  c.updatedAt = now_();
  writeRow_(c._row, c);
  return { ok: true, pdfUrl: c.pdfUrl, status: c.status, confirmedAt: c.confirmedAt };
}

/* ---------- シート操作 ---------- */

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1, 1, COLS.length).setValues([COLS.map(c => c[1])]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  // 項目が増えたときに、既存シートへ列と見出しを補う
  const lack = COLS.length - sh.getMaxColumns();
  if (lack > 0) sh.insertColumnsAfter(sh.getMaxColumns(), lack);
  const head = sh.getRange(1, COLS.length);
  if (!head.getValue()) head.setValue(COLS[COLS.length - 1][1]).setFontWeight('bold');
  return sh;
}

function readAll_() {
  const sh = sheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, KEYS.length).getDisplayValues().map((r, i) => {
    const o = { _row: i + 2 };
    KEYS.forEach((k, j) => { o[k] = r[j]; });
    return o;
  });
}

function writeRow_(row, obj) {
  const range = sheet_().getRange(row, 1, 1, KEYS.length);
  range.setNumberFormat('@'); // 口座番号・郵便番号の先頭0を守る
  range.setValues([KEYS.map(k => (obj[k] == null ? '' : String(obj[k])))]);
}

function findByToken_(token) {
  if (!/^[a-f0-9]{32}$/.test(String(token || ''))) return null;
  return readAll_().find(r => r.token === token) || null;
}

/* ---------- ユーティリティ ---------- */

function normalizeBreakdown_(list) {
  return (Array.isArray(list) ? list : [])
    .map(x => ({
      label: String((x && x.label) || '').trim().slice(0, 100),
      labelKo: String((x && x.labelKo) || '').trim().slice(0, 100),
      amount: Math.round(Number(x && x.amount) || 0),
    }))
    .filter(x => x.label && x.amount !== 0);
}

function formUrl_(token) {
  const base = PropertiesService.getScriptProperties().getProperty('FORM_URL') || '';
  return base + (base.indexOf('?') >= 0 ? '&' : '?') + 't=' + token;
}

function parseJson_(s, fallback) {
  try { return JSON.parse(s); } catch (e) { return fallback; }
}

function now_() {
  return Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy-MM-dd HH:mm');
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
