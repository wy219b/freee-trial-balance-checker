// ============================================================
// 仕訳明細 ドリルダウン機能
// ============================================================
// BS/PL/CR シートで選択した科目・取引先について
// freee の「取引(deals)」「振替伝票(manual_journals)」を取得し
// 仕訳明細シートに書き出す。
// 旧 freee_main.js から分離 (2026-06-03)
// ============================================================

// 仕訳取得の安全上限（GAS実行時間とAPIレート制限への保険）
const JOURNAL_HARD_LIMIT = 3000;

/**
 * 仕訳明細を取得してメインスプレッドシートの「仕訳明細」シートに書き出す。
 * サイドバーのボタンとメニュー「🔍 選択行の仕訳を取得」の両方から呼ばれる。
 *
 * @param {{ companyId:string|number, accountName:string, partnerName?:string, startDate:string, endDate:string }} params
 * @return {{ ok:boolean, rowCount?:number, message?:string, logs:string[], truncated?:boolean }}
 */
function fetchJournalDetails(params) {
  const logs = [];
  try {
    const { companyId, accountName, partnerName, startDate, endDate } = params;
    if (!companyId || !accountName || !startDate || !endDate) throw new Error('パラメータが不足しています');
    const cid = Number(companyId);

    // 1. 勘定科目ID を検索
    logs.push('勘定科目「' + accountName + '」のIDを検索中…');
    const accountItemId = findAccountItemId_(cid, accountName);
    if (!accountItemId) throw new Error('勘定科目「' + accountName + '」が見つかりませんでした。科目名を正確に入力してください。');
    logs.push('  → ID: ' + accountItemId);

    // 2. 取引先ID を検索（指定がある場合）
    let partnerId = null;
    if (partnerName) {
      logs.push('取引先「' + partnerName + '」のIDを検索中…');
      partnerId = findPartnerId_(cid, partnerName);
      logs.push(partnerId ? '  → 取引先ID: ' + partnerId : '  → IDが見つからないため全取引先で検索します');
    }

    // 3. 取引（income / expense）を取得
    logs.push('取引データを取得中…');
    const dealsRes = fetchAllDeals_(cid, accountItemId, startDate, endDate, partnerId);
    logs.push('  → 取引: ' + dealsRes.items.length + '件' + (dealsRes.truncated ? '（⚠ ' + JOURNAL_HARD_LIMIT + '件上限到達）' : ''));

    // 4. 振替伝票を取得（取引先フィルターはAPIが非対応のため全件取得後にフィルタ）
    logs.push('振替伝票データを取得中…');
    const journalsRes = fetchAllManualJournals_(cid, accountItemId, startDate, endDate);
    logs.push('  → 振替伝票: ' + journalsRes.items.length + '件' + (journalsRes.truncated ? '（⚠ ' + JOURNAL_HARD_LIMIT + '件上限到達）' : ''));

    const truncated = dealsRes.truncated || journalsRes.truncated;

    // 5. メインスプレッドシートの「仕訳明細」シートに書き出し
    logs.push('シートに書き出し中…');
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const rowCount = writeJournalSheet_(ss, dealsRes.items, journalsRes.items, accountName, startDate, endDate, partnerName || '', truncated);
    logs.push('  → ' + rowCount + '行書き出しました' + (truncated ? '（⚠ 件数上限により一部省略）' : ''));

    return { ok: true, rowCount, truncated, logs };
  } catch (e) {
    logs.push('❌ ' + e.message);
    return { ok: false, message: e.message, logs };
  }
}

/**
 * メニュー「🔍 選択行の仕訳を取得」から呼ばれる。
 * BS/PL/CRシートで選択中のセルの科目名・取引先名を読み取り、
 * freeeから仕訳明細を取得して「仕訳明細」シートに書き出す。
 */
function fetchJournalForSelection() {
  const ui    = SpreadsheetApp.getUi();
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getActiveSheet();
  const sheetName = sheet.getName();

  if (!['BS', 'PL', 'CR'].includes(sheetName)) {
    ui.alert('BS、PL、CR シートのセルを選択してから実行してください。');
    return;
  }

  const row  = sheet.getActiveCell().getRow();
  if (row <= 2) { ui.alert('3行目以降のデータ行を選択してください。'); return; }

  const aVal = String(sheet.getRange(row, 1).getValue() || '').trim();
  const bVal = String(sheet.getRange(row, 2).getValue() || '').trim();

  let accountName = '', partnerName = '';

  if (bVal.startsWith('　└')) {
    // 取引先行：「　└ {取引先名}」から取引先名を抽出し、上方向に科目行を探す
    partnerName = bVal.replace(/^\s*└\s*/, '').trim();
    for (let r = row - 1; r >= 3; r--) {
      const a = String(sheet.getRange(r, 1).getValue() || '').trim();
      const b = String(sheet.getRange(r, 2).getValue() || '').trim();
      if (a && !b) { accountName = a; break; }
    }
  } else if (aVal) {
    accountName = aVal; // 科目行
  }

  if (!accountName) {
    ui.alert('科目名を特定できませんでした。\n科目行または取引先行を選択してください。');
    return;
  }

  // 事業所設定を取得
  let co;
  try {
    const { companies } = getSelectedCompanies_();
    if (!companies.length) { ui.alert('⚠ 事業所が選択されていません。設定シートで1社チェックしてください。'); return; }
    co = companies[0];
  } catch (e) { ui.alert('❌ ' + e.message); return; }

  const label = partnerName ? accountName + ' ／ ' + partnerName : accountName;
  ss.toast(label + ' の仕訳を取得中…', '処理中', 120);

  const result = fetchJournalDetails({
    companyId: co.companyId, accountName, partnerName,
    startDate: co.startDate, endDate: co.endDate,
  });

  if (result.ok) {
    const truncMsg = result.truncated
      ? '\n\n⚠ ' + JOURNAL_HARD_LIMIT + '件上限に達したため一部の仕訳が省略されています。\n期間を区切って再実行してください。'
      : '';
    ui.alert('✅ ' + result.rowCount + '件の仕訳を「仕訳明細」シートに書き出しました。' + truncMsg);
    const jSheet = ss.getSheetByName('仕訳明細');
    if (jSheet) ss.setActiveSheet(jSheet);
  } else {
    ui.alert('❌ ' + result.message);
  }
}

/** 取引先名から freee パートナーIDを返す。見つからなければ null */
function findPartnerId_(companyId, partnerName) {
  const data     = apiGet('/api/1/partners', { company_id: companyId });
  const partners = data.partners || [];
  const found    = partners.find(p => p.name === partnerName);
  return found ? found.id : null;
}

/** 勘定科目名から freee 科目IDを返す。見つからなければ null を返す */
function findAccountItemId_(companyId, accountName) {
  const data  = apiGet('/api/1/account_items', { company_id: companyId });
  const items = data.account_items || [];
  const found = items.find(item => item.name === accountName);
  return found ? found.id : null;
}

/** 取引（deals）をページネーションしながら全件取得する
 *  @return {{ items: Array, truncated: boolean }} truncated は3000件上限到達時 true
 */
function fetchAllDeals_(companyId, accountItemId, startDate, endDate, partnerId) {
  const results = [];
  let offset = 0;
  let truncated = false;
  const limit = 100;
  while (true) {
    const data  = apiGet('/api/1/deals', {
      company_id: companyId, start_issue_date: startDate, end_issue_date: endDate,
      account_item_id: accountItemId,
      ...(partnerId ? { partner_id: partnerId } : {}),
      limit, offset,
    });
    const deals = data.deals || [];
    results.push(...deals);
    if (deals.length < limit) break;
    offset += limit;
    if (results.length >= JOURNAL_HARD_LIMIT) {
      Logger.log('⚠️ deals ' + JOURNAL_HARD_LIMIT + '件上限に達しました');
      truncated = true;
      break;
    }
  }
  return { items: results, truncated };
}

/** 振替伝票（manual_journals）をページネーションしながら全件取得する
 *  @return {{ items: Array, truncated: boolean }} truncated は3000件上限到達時 true
 */
function fetchAllManualJournals_(companyId, accountItemId, startDate, endDate) {
  const results = [];
  let offset = 0;
  let truncated = false;
  const limit = 100;
  try {
    while (true) {
      const data     = apiGet('/api/1/manual_journals', {
        company_id: companyId, start_issue_date: startDate, end_issue_date: endDate,
        account_item_id: accountItemId, limit, offset,
      });
      const journals = data.manual_journals || [];
      results.push(...journals);
      if (journals.length < limit) break;
      offset += limit;
      if (results.length >= JOURNAL_HARD_LIMIT) {
        Logger.log('⚠️ manual_journals ' + JOURNAL_HARD_LIMIT + '件上限に達しました');
        truncated = true;
        break;
      }
    }
  } catch (e) {
    // manual_journals が利用できない事業所プランでもエラーにしない
    Logger.log('⚠️ manual_journals 取得エラー（スキップ）: ' + e.message);
  }
  return { items: results, truncated };
}

/**
 * 仕訳明細シートを書き出す。
 * 列構成: 日付 | 相手先 | 相手科目 | 借方金額 | 貸方金額 | 税区分 | 品目 | メモタグ | 摘要
 * @param {boolean} truncated 取得が3000件上限で打ち切られた場合 true
 * @return {number} 書き出したデータ行数
 */
function writeJournalSheet_(ss, deals, manualJournals, accountName, startDate, endDate, partnerName, truncated) {
  const sheetName = '仕訳明細';
  const existing  = ss.getSheetByName(sheetName);
  if (existing) ss.deleteSheet(existing);
  const sheet = ss.insertSheet(sheetName);
  const COLS  = 9;

  // タイトル行
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm 更新');
  const titleLabel = '仕訳明細：' + accountName + (partnerName ? ' ／ ' + partnerName : '');
  const truncMsg = truncated ? '　⚠ ' + JOURNAL_HARD_LIMIT + '件上限により一部省略' : '';
  sheet.getRange(1, 1, 1, COLS).merge()
    .setValue(titleLabel + '　' + startDate + ' 〜 ' + endDate + '　' + now + truncMsg)
    .setFontSize(11).setFontWeight('bold')
    .setBackground(truncated ? '#FFF3CD' : '#EBF3FB')
    .setFontColor(truncated ? '#856404' : '#0D3B66');
  sheet.setRowHeight(1, 24);

  // ヘッダー行
  const headers = ['日付', '相手先', '相手科目', '借方金額', '貸方金額', '税区分', '品目', 'メモタグ', '摘要'];
  sheet.getRange(2, 1, 1, COLS).setValues([headers])
    .setFontWeight('bold').setBackground('#1F4E79').setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');
  sheet.setRowHeight(2, 22);

  const rows = [];

  // ── 取引（deals）の処理 ────────────────────────────────────
  for (const deal of deals) {
    const issueDate = deal.issue_date || '';
    const partner   = deal.partner_name || '';
    const tags      = (deal.tags || []).map(t => t.name).filter(Boolean).join(', ');
    const details   = deal.details || [];
    const targets   = details.filter(d => d.account_item_name === accountName);
    for (const d of targets) {
      const isDebit   = d.entry_side === 'debit';
      const amount    = d.amount || 0;
      const cds = details.filter(x => x.entry_side === (isDebit ? 'credit' : 'debit'));
      const counterAccount = cds.length === 0 ? '' : cds.length === 1 ? cds[0].account_item_name : '諸口';
      rows.push([
        issueDate, partner, counterAccount,
        isDebit ? amount : '',
        isDebit ? '' : amount,
        d.tax_name || '', d.item_name || '', tags, d.description || '',
      ]);
    }
  }

  // ── 振替伝票（manual_journals）の処理 ────────────────────
  for (const journal of manualJournals) {
    const issueDate = journal.issue_date || '';
    const tags      = (journal.tags || []).map(t => t.name).filter(Boolean).join(', ');
    const details   = journal.details || [];
    const targets   = details.filter(d => d.account_item_name === accountName);
    for (const d of targets) {
      const isDebit   = d.entry_side === 'debit';
      const amount    = d.amount || 0;
      const partner   = d.partner_name || journal.partner_name || '';
      const cds = details.filter(x => x.entry_side === (isDebit ? 'credit' : 'debit'));
      const counterAccount = cds.length === 0 ? '' : cds.length === 1 ? cds[0].account_item_name : '諸口';
      rows.push([
        issueDate, partner, counterAccount,
        isDebit ? amount : '',
        isDebit ? '' : amount,
        d.tax_name || '', d.item_name || '', tags, d.description || '',
      ]);
    }
  }

  // 日付昇順でソート
  rows.sort((a, b) => String(a[0]).localeCompare(String(b[0])));

  if (rows.length === 0) {
    sheet.getRange(3, 1).setValue('（データなし）').setFontColor('#999');
    ss.setActiveSheet(sheet);
    return 0;
  }

  // データ書き込み
  sheet.getRange(3, 1, rows.length, COLS).setValues(rows);

  // 数値書式
  const numFmt = '#,##0;[Red]-#,##0;"-"';
  sheet.getRange(3, 4, rows.length, 1).setNumberFormat(numFmt).setHorizontalAlignment('right');
  sheet.getRange(3, 5, rows.length, 1).setNumberFormat(numFmt).setHorizontalAlignment('right');

  // 交互背景色 & 行高さ
  const bgRows = [];
  for (let i = 0; i < rows.length; i++) {
    bgRows.push(new Array(COLS).fill(i % 2 === 0 ? '#FFFFFF' : '#F5F8FF'));
    sheet.setRowHeight(i + 3, 18);
  }
  sheet.getRange(3, 1, rows.length, COLS).setBackgrounds(bgRows);

  // 列幅
  sheet.setColumnWidth(1, 90);   // 日付
  sheet.setColumnWidth(2, 160);  // 相手先
  sheet.setColumnWidth(3, 150);  // 相手科目
  sheet.setColumnWidth(4, 100);  // 借方金額
  sheet.setColumnWidth(5, 100);  // 貸方金額
  sheet.setColumnWidth(6, 120);  // 税区分
  sheet.setColumnWidth(7, 100);  // 品目
  sheet.setColumnWidth(8, 120);  // メモタグ
  sheet.setColumnWidth(9, 200);  // 摘要

  // 罫線・固定行
  sheet.getRange(2, 1, rows.length + 1, COLS)
    .setBorder(true, true, true, true, true, true, '#BBBBBB', SpreadsheetApp.BorderStyle.SOLID);
  sheet.setFrozenRows(2);

  // 書き出し後にシートをアクティブにして視認しやすくする
  ss.setActiveSheet(sheet);

  return rows.length;
}
