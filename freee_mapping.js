// ============================================================
// BS・PL・CR 内訳書形式シート生成
//   BS : 全科目を取引先別残高付きで試算表順に出力
//   PL : 全個別科目を試算表順に出力（フィルタは後で設定）
//   CR : 全個別科目を試算表順に出力
// ============================================================

function createFormattedBSPL() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const { companies } = getSelectedCompanies_();
  if (!companies.length) { SpreadsheetApp.getUi().alert('⚠ 事業所を選択してください。'); return; }
  const co = companies[0];

  // BS/PL/CR を並列取得（CRは事前判定で無駄なリクエストを回避）
  ss.toast('(1/2) ' + co.companyName + ' — 試算表を並列取得中...', '処理中', 120);
  const hasCR  = companyHasCR_(co.companyId);
  const common = { company_id: co.companyId, start_date: co.startDate, end_date: co.endDate, account_item_display_type: 'account_item' };
  const reqs = [
    { endpoint: '/api/1/reports/trial_bs', params: common, key: 'bs' },
    { endpoint: '/api/1/reports/trial_pl', params: common, key: 'pl' },
  ];
  if (hasCR) reqs.push({ endpoint: '/api/1/reports/trial_cr', params: common, key: 'cr' });
  const res = apiGetMulti_(reqs);
  const bsRaw = res.bs?.trial_bs?.balances ?? [];
  const plRaw = res.pl?.trial_pl?.balances ?? [];
  const crRaw = hasCR ? (res.cr?.trial_cr?.balances ?? []) : [];

  ss.toast('(2/2) シートを書き出し中...', '処理中', 120);
  writeUchiwakeSheet_(ss, 'BS', bsRaw, co, false);  // 取引先明細なし
  writeUchiwakeSheet_(ss, 'PL', plRaw, co, false);  // false = 取引先明細なし

  if (crRaw.length > 0) {
    writeUchiwakeSheet_(ss, 'CR', crRaw, co, false);
  }

  setSheetOrder_(ss, [
    'BS', 'PL', 'CR',
    'BS(取引先別)', 'PL(取引先別)', 'CR(取引先別)',
    '前期比較BS', '前期比較PL', '前期比較CR',
    HOME_SHEET
  ]);

  ss.toast('✅ BS・PL・CRシートを生成しました', '完了', 5);
}

// ============================================================
// 内訳書形式シート書き出し
//
// 列構成（10列）:
//   A(1) = 20px  : 科目行「・」
//   B(2) = 30px  : 明細行「・」
//   C(3) = 220px : 科目名 / 取引先名
//   D(4) = 260px : 摘要（空白・手入力）
//   E-G(5-7)     : 非表示
//   H(8) = 110px : 金額
//   I(9) = 20px  : 右余白
//   J(10)= 110px : (BS のみ) 最終明細行の科目合計表示
// ============================================================
function writeUchiwakeSheet_(ss, sheetName, balances, co, withPartner) {
  const existing = ss.getSheetByName(sheetName);
  if (existing) ss.deleteSheet(existing);
  const sheet = ss.insertSheet(sheetName);

  // ── 列幅設定 ─────────────────────────────────────────────
  sheet.setColumnWidth(1,  20);   // A: 科目行 bullet
  sheet.setColumnWidth(2,  30);   // B: 明細行 bullet
  sheet.setColumnWidth(3, 220);   // C: 科目名 / 取引先名
  sheet.setColumnWidth(4, 260);   // D: 摘要（手入力）
  sheet.setColumnWidth(5,   1);   // E: 非表示
  sheet.setColumnWidth(6,   1);   // F: 非表示
  sheet.setColumnWidth(7,   1);   // G: 非表示
  sheet.setColumnWidth(8, 110);   // H: 金額
  sheet.setColumnWidth(9,  20);   // I: 右余白
  sheet.setColumnWidth(10, 110);  // J: 科目合計（BS明細末尾）
  sheet.hideColumns(5, 3);        // E-G 非表示

  const NF          = '#,##0;"△ "#,##0';
  const BS          = SpreadsheetApp.BorderStyle.SOLID;
  const BORDER_C    = '#BBBBBB';
  const FONT        = 'メイリオ';
  const COLS        = 10;

  // ── 行データ・フォーマット種別を積み上げ ─────────────────
  const rows = [];   // 値
  const fmts = [];   // 'title'|'blank'|'account'|'detail'

  // 1行目: 会社名タイトル
  rows.push([co.companyName, '', '', '', '', '', '', '', '', '']);
  fmts.push('title');

  // 2行目: 空白
  rows.push(Array(COLS).fill(''));
  fmts.push('blank');

  for (const b of balances) {
    if (!b.account_item_name) continue;
    const bal     = b.closing_balance || 0;
    const details = withPartner
      ? (b.items ?? b.partners ?? b.sub_items ?? []).filter(d => (d.closing_balance ?? d.amount ?? 0) !== 0)
      : [];
    if (bal === 0 && details.length === 0) continue;

    // 科目行: A='・', C=科目名, H=金額
    rows.push(['・', '', b.account_item_name, '', '', '', '', bal, '', '']);
    fmts.push('account');

    // 明細行: B='・', C=取引先名, D=摘要(空白), H=金額, J=最終行の合計
    for (let i = 0; i < details.length; i++) {
      const d      = details[i];
      const amt    = d.closing_balance ?? d.amount ?? 0;
      const isLast = i === details.length - 1;
      rows.push(['', '・', d.name || '', '', '', '', '', amt, '', isLast ? bal : '']);
      fmts.push('detail');
    }

    // 科目間スペーサー
    rows.push(Array(COLS).fill(''));
    fmts.push('blank');
  }

  if (rows.length <= 2) { sheet.getRange(3, 1).setValue('（データなし）'); return; }

  // ── 一括書き込み ─────────────────────────────────────────
  sheet.getRange(1, 1, rows.length, COLS).setValues(rows);

  // ── 書式適用 ─────────────────────────────────────────────
  fmts.forEach((f, i) => {
    const r = i + 1;
    sheet.setRowHeight(r, f === 'blank' ? 8 : f === 'title' ? 30 : f === 'account' ? 22 : 18);

    if (f === 'title') {
      sheet.getRange(r, 1, 1, COLS).merge()
        .setValue(co.companyName)
        .setFontSize(14).setFontWeight('bold').setFontFamily(FONT)
        .setHorizontalAlignment('center').setVerticalAlignment('middle');

    } else if (f === 'account') {
      // A列: bullet
      sheet.getRange(r, 1).setFontWeight('bold').setFontSize(11).setFontFamily(FONT);
      // C列: 科目名（太字）
      sheet.getRange(r, 3).setFontWeight('bold').setFontSize(11).setFontFamily(FONT);
      // H列: 金額（太字・右寄せ）
      sheet.getRange(r, 8)
        .setNumberFormat(NF).setHorizontalAlignment('right')
        .setFontWeight('bold').setFontSize(11).setFontFamily(FONT);
      // 枠線（上下左右）
      sheet.getRange(r, 1, 1, 9)
        .setBorder(true, true, true, true, false, false, BORDER_C, BS);

    } else if (f === 'detail') {
      // B列: bullet
      sheet.getRange(r, 2).setFontSize(10).setFontFamily(FONT).setFontColor('#333333');
      // C列: 取引先名
      sheet.getRange(r, 3).setFontSize(10).setFontFamily(FONT).setFontColor('#333333');
      // D列: 摘要（手入力欄・薄い青でわかりやすく）
      sheet.getRange(r, 4).setFontSize(10).setFontFamily(FONT).setFontColor('#0000AA');
      // H列: 金額
      sheet.getRange(r, 8)
        .setNumberFormat(NF).setHorizontalAlignment('right')
        .setFontSize(10).setFontFamily(FONT).setFontColor('#333333');
      // J列: 科目合計（最終明細行のみ値あり）
      sheet.getRange(r, 10)
        .setNumberFormat(NF).setHorizontalAlignment('right')
        .setFontSize(10).setFontFamily(FONT).setFontColor('#888888');
      // 枠線（左右のみ）
      sheet.getRange(r, 1, 1, 9)
        .setBorder(false, true, false, true, false, false, BORDER_C, BS);
    }
  });

  sheet.setFrozenRows(1);
}
