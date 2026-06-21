// ============================================================
// 源泉所得税・社会保険料 照合ツール
// ============================================================
// freeeの「預り金」勘定の取引明細を取得し、品目・メモタグから
// 源泉所得税・住民税・社会保険料等のカテゴリに分類して
// 月別に天引き／納付の照合表を生成する。
// 旧 freee_main.js から分離 (2026-06-03)
// ============================================================

const PAYROLL_CHECK_SHEET        = '🔍 源泉・保険 照合';
const PAYROLL_KEYWORD_SHEET      = '⚙️ 照合キーワード設定';
const PAYROLL_UNCLASSIFIED_SHEET = '📋 未分類仕訳';

const PAYROLL_CATEGORIES = [
  { key: 'withholding',  label: '源泉所得税' },
  { key: 'resident_tax', label: '住民税' },
  { key: 'health',       label: '健康保険' },
  { key: 'pension',      label: '厚生年金' },
  { key: 'employment',   label: '雇用保険' },
  { key: 'nursing',      label: '介護保険' },
];

// ⚙️ 照合キーワード設定シートを開く（なければ作成）
function setupPayrollKeywordSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.toast('照合キーワード設定シートを準備中...', '処理中', 15);
  let sheet = ss.getSheetByName(PAYROLL_KEYWORD_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(PAYROLL_KEYWORD_SHEET);
    sheet.getRange(1, 1, 1, 3)
      .setValues([['事業所ID（空=全事業所）', 'キーワード（品目名 or メモタグ名の一部）', '種別']])
      .setBackground('#0D3B66').setFontColor('#ffffff').setFontWeight('bold').setFontFamily('メイリオ');

    // サンプル行（グレー表示）
    const samples = PAYROLL_CATEGORIES.map(c => ['', c.label, c.label]);
    sheet.getRange(2, 1, samples.length, 3).setValues(samples).setFontColor('#aaaaaa');

    // 種別ドロップダウン
    const validation = SpreadsheetApp.newDataValidation()
      .requireValueInList(PAYROLL_CATEGORIES.map(c => c.label), true)
      .setAllowInvalid(false).build();
    sheet.getRange(2, 3, 100, 1).setDataValidation(validation);

    sheet.autoResizeColumns(1, 3);
    sheet.setColumnWidth(2, 240);
    sheet.setFrozenRows(1);

    SpreadsheetApp.getUi().alert(
      '「⚙️ 照合キーワード設定」シートを作成しました。\n\n' +
      'freeeの品目名またはメモタグ名の一部を「キーワード」列に入力し、\n' +
      '対応する「種別」を選択してください。\n\n' +
      '事業所IDを空欄にすると全事業所に適用されます。'
    );
  }
  ss.setActiveSheet(sheet);
}

// キーワード設定を読み込む（事業所IDでフィルタ）
function loadPayrollKeywords_(companyId) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(PAYROLL_KEYWORD_SHEET);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const coIdStr = String(companyId);
  const result  = [];
  sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getValues().forEach(r => {
    const [targetId, keyword, category] = r;
    if (!keyword || !category) return;
    const targetStr = String(targetId || '').trim();
    if (targetStr && targetStr !== coIdStr) return;
    result.push({ keyword: String(keyword).trim(), category: String(category).trim() });
  });
  return result;
}

// 品目マップを取得（id → name）
function getItemsMap_(companyId) {
  try {
    const map = {};
    (apiGet('/api/1/items', { company_id: companyId }).items ?? [])
      .forEach(i => { map[i.id] = i.name; });
    return map;
  } catch (e) { Logger.log('品目取得失敗: ' + e.message); return {}; }
}

// メモタグマップを取得（id → name）
function getTagsMap_(companyId) {
  try {
    const map = {};
    (apiGet('/api/1/tags', { company_id: companyId }).tags ?? [])
      .forEach(t => { map[t.id] = t.name; });
    return map;
  } catch (e) { Logger.log('メモタグ取得失敗: ' + e.message); return {}; }
}

// 「預り金」勘定科目のIDを取得
function getAzukarikinId_(companyId) {
  const items = apiGet('/api/1/account_items', { company_id: companyId }).account_items ?? [];
  const found = items.find(i => i.name === '預り金');
  if (!found) throw new Error('「預り金」勘定科目が見つかりません。科目名を確認してください。');
  return found.id;
}

// 取引から預り金明細を全件取得（ページネーション対応）
function fetchDealsForAzukarikin_(co, accountItemId) {
  const details = [];
  let   offset  = 0;
  const limit   = 100;

  while (true) {
    const data  = apiGet('/api/1/deals', {
      company_id:      co.companyId,
      account_item_id: accountItemId,
      start_date:      co.startDate,
      end_date:        co.endDate,
      limit,
      offset,
    });
    const deals = data.deals ?? [];
    if (!deals.length) break;

    deals.forEach(deal => {
      (deal.details ?? []).forEach(d => {
        if (d.account_item_id !== accountItemId) return;
        details.push({
          date:        deal.issue_date,
          entry_side:  d.entry_side,   // 'credit'=天引き / 'debit'=納付
          amount:      Math.abs(d.amount || 0),
          item_id:     d.item_id   || null,
          tag_ids:     d.tag_ids   || [],
          description: d.description || '',
          deal_id:     deal.id,
        });
      });
    });

    if (deals.length < limit) break;
    offset += limit;
    Utilities.sleep(100); // レート制限対策
  }
  return details;
}

// 品目・メモタグからカテゴリを判別（部分一致・一方向 label.includes(keyword)）
//   旧実装は label.includes(kw) と kw.includes(label) の双方向判定をしていたため、
//   短いラベル（例: '税'）が長いキーワード（例: '源泉所得税'）に誤マッチする問題があった。
//   一方向判定に統一: キーワードがラベルの一部に含まれる場合のみマッチ。
function classifyPayrollDetail_(detail, keywords, itemsMap, tagsMap) {
  const labels = [];
  if (detail.item_id && itemsMap[detail.item_id]) labels.push(itemsMap[detail.item_id]);
  detail.tag_ids.forEach(id => { if (tagsMap[id]) labels.push(tagsMap[id]); });

  for (const kw of keywords) {
    if (!kw.keyword) continue;
    for (const label of labels) {
      if (label.includes(kw.keyword)) return kw.category;
    }
  }
  return null; // 未分類
}

// メイン：照合を実行して結果シートを生成
function runPayrollCheck() {
  const ui = SpreadsheetApp.getUi();
  if (!isAuthorized()) { ui.alert('⚠ freeeに接続してから実行してください。'); return; }

  let co;
  try {
    const { companies } = getSelectedCompanies_();
    if (!companies.length) { ui.alert('⚠ 事業所を選択してください。'); return; }
    co = companies[0];
  } catch (e) { ui.alert(e.message); return; }

  const keywords = loadPayrollKeywords_(co.companyId);
  if (!keywords.length) {
    const ans = ui.alert(
      '⚠ キーワード設定がありません',
      '「⚙️ 照合キーワード設定」シートにキーワードを登録してください。\n今すぐ設定シートを開きますか？',
      ui.ButtonSet.YES_NO
    );
    if (ans === ui.Button.YES) setupPayrollKeywordSheet();
    return;
  }

  try {
    SpreadsheetApp.getActiveSpreadsheet().toast('預り金の仕訳を取得しています…', '処理中', 60);

    const accountItemId = getAzukarikinId_(co.companyId);
    const itemsMap      = getItemsMap_(co.companyId);
    const tagsMap       = getTagsMap_(co.companyId);
    const details       = fetchDealsForAzukarikin_(co, accountItemId);

    // 分類：{ 'YYYY-MM': { カテゴリ名: { credit: 0, debit: 0 } } }
    const classified   = {};
    const unclassified = [];

    details.forEach(d => {
      const month    = d.date.substring(0, 7);
      const category = classifyPayrollDetail_(d, keywords, itemsMap, tagsMap);

      if (!category) {
        const itemName = d.item_id ? (itemsMap[d.item_id] || 'ID:' + d.item_id) : '（品目なし）';
        const tagNames = d.tag_ids.map(id => tagsMap[id] || 'ID:' + id).join(', ') || '（タグなし）';
        unclassified.push([d.date, d.entry_side === 'credit' ? '天引き' : '納付', d.amount, itemName, tagNames, d.description]);
        return;
      }

      if (!classified[month])           classified[month] = {};
      if (!classified[month][category]) classified[month][category] = { credit: 0, debit: 0 };
      if (d.entry_side === 'credit') classified[month][category].credit += d.amount;
      else                           classified[month][category].debit  += d.amount;
    });

    writePayrollCheckSheet_(co, classified);
    writeUnclassifiedSheet_(unclassified);

    const msg = '✅ 照合完了\n\n取得件数: ' + details.length + '件\n未分類: ' + unclassified.length + '件' +
      (unclassified.length ? '\n\n「📋 未分類仕訳」シートを確認し、\nキーワード設定に追加してください。' : '');
    ui.alert('源泉・保険 照合', msg, ui.ButtonSet.OK);

  } catch (e) { ui.alert('❌ エラー: ' + e.message); }
}

// 照合結果シートを書き出す（値・書式は2D配列でバッチ書き込み）
function writePayrollCheckSheet_(co, classified) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let   sheet = ss.getSheetByName(PAYROLL_CHECK_SHEET);
  if (!sheet) sheet = ss.insertSheet(PAYROLL_CHECK_SHEET);
  else { sheet.clearContents(); sheet.clearFormats(); }

  const cats    = PAYROLL_CATEGORIES;
  const numCols = 1 + cats.length * 3; // 月列 + (天引き・納付・差額) × カテゴリ数

  // 列幅
  sheet.setColumnWidth(1, 65);
  for (let c = 2; c <= numCols + 1; c++) sheet.setColumnWidth(c, 80);

  // ─ 行1: タイトル ──────────────────────────────────────────
  const updated = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm 更新');
  sheet.getRange(1, 1, 1, numCols).merge()
    .setValue(co.companyName + '　源泉所得税・社会保険料 照合　' + co.startDate + ' 〜 ' + co.endDate + '　　' + updated)
    .setBackground('#0D3B66').setFontColor('#ffffff').setFontSize(10).setFontWeight('bold');
  sheet.setRowHeight(1, 32);

  // ─ 行2: カテゴリヘッダー（カテゴリ列3つを結合） ────────────
  sheet.getRange(2, 1).setBackground('#f0f0f0');
  cats.forEach((cat, i) => {
    sheet.getRange(2, 2 + i * 3, 1, 3).merge()
      .setValue(cat.label)
      .setBackground('#1F4E79').setFontColor('#ffffff').setFontWeight('bold')
      .setFontSize(10).setHorizontalAlignment('center');
  });
  sheet.setRowHeight(2, 26);

  // ─ 行3: サブヘッダー ───────────────────────────────────────
  const subHdr = ['月'];
  cats.forEach(() => subHdr.push('天引き', '納付', '差額'));
  sheet.getRange(3, 1, 1, numCols).setValues([subHdr])
    .setBackground('#D9E1F2').setFontWeight('bold').setHorizontalAlignment('center');
  sheet.setRowHeight(3, 22);

  // ─ 月データ行 + 合計行: 2D配列で一括書き込み ────────────────
  const months = generatePayrollMonths_(co.startDate, co.endDate);
  const totals = {};
  cats.forEach(cat => { totals[cat.label] = { credit: 0, debit: 0 }; });

  const values = [], bgs = [], fgs = [], has = [], nfs = [];

  months.forEach((month, idx) => {
    const catData = classified[month] || {};
    const altBg = idx % 2 === 0 ? '#ffffff' : '#f9f9f9';
    const valRow = [month.replace('-', '/')];
    const bgRow  = [altBg];
    const fgRow  = ['#000000'];
    const haRow  = ['center'];
    const nfRow  = [''];

    cats.forEach(cat => {
      const data = catData[cat.label] || { credit: 0, debit: 0 };
      const diff = data.credit - data.debit;
      totals[cat.label].credit += data.credit;
      totals[cat.label].debit  += data.debit;

      valRow.push(data.credit || '');
      bgRow.push(altBg); fgRow.push('#000000'); haRow.push('right'); nfRow.push('#,##0');
      valRow.push(data.debit  || '');
      bgRow.push(altBg); fgRow.push('#000000'); haRow.push('right'); nfRow.push('#,##0');
      if      (diff > 0) { valRow.push(diff); bgRow.push('#FFCCCC'); fgRow.push('#cc0000'); }
      else if (diff < 0) { valRow.push(diff); bgRow.push('#FFF3CD'); fgRow.push('#856404'); }
      else               { valRow.push('');   bgRow.push(altBg);    fgRow.push('#000000'); }
      haRow.push('right'); nfRow.push('#,##0');
    });

    values.push(valRow); bgs.push(bgRow); fgs.push(fgRow); has.push(haRow); nfs.push(nfRow);
  });

  // 合計行
  const totalValRow = ['合計'];
  const totalBgRow  = ['#BDD7EE'];
  const totalFgRow  = ['#000000'];
  const totalHaRow  = ['center'];
  const totalNfRow  = [''];
  cats.forEach(cat => {
    const d = totals[cat.label];
    const diff = d.credit - d.debit;
    totalValRow.push(d.credit, d.debit);
    totalBgRow.push('#BDD7EE', '#BDD7EE');
    totalFgRow.push('#000000', '#000000');
    totalHaRow.push('right', 'right');
    totalNfRow.push('#,##0', '#,##0');
    if      (diff > 0) { totalValRow.push(diff); totalBgRow.push('#FFAAAA'); totalFgRow.push('#cc0000'); }
    else if (diff < 0) { totalValRow.push(diff); totalBgRow.push('#FFE08A'); totalFgRow.push('#856404'); }
    else               { totalValRow.push(0);    totalBgRow.push('#BDD7EE'); totalFgRow.push('#1a7a4a'); }
    totalHaRow.push('right'); totalNfRow.push('#,##0');
  });
  values.push(totalValRow); bgs.push(totalBgRow); fgs.push(totalFgRow); has.push(totalHaRow); nfs.push(totalNfRow);

  const dataStart = 4;
  const nRows     = values.length;
  const range     = sheet.getRange(dataStart, 1, nRows, numCols);
  range.setValues(values);
  range.setBackgrounds(bgs);
  range.setFontColors(fgs);
  range.setHorizontalAlignments(has);
  range.setNumberFormats(nfs);

  // 合計行のみ太字
  const totalRow = dataStart + nRows - 1;
  sheet.getRange(totalRow, 1, 1, numCols).setFontWeight('bold');
  sheet.setRowHeight(totalRow, 26);
  for (let i = 0; i < months.length; i++) sheet.setRowHeight(dataStart + i, 22);

  // 凡例
  sheet.getRange(totalRow + 2, 1, 1, numCols).merge()
    .setValue('差額の見方：  赤 = 天引き超過（未納付の可能性あり）　　黄 = 納付超過（過払いの可能性あり）')
    .setFontColor('#666666').setFontSize(9);

  // フォント・縦位置を一括適用
  sheet.getRange(1, 1, totalRow + 2, numCols)
    .setFontFamily('メイリオ').setVerticalAlignment('middle');

  sheet.setFrozenRows(3);
  ss.setActiveSheet(sheet);
}

// 未分類仕訳シートを書き出す
function writeUnclassifiedSheet_(rows) {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let   sheet = ss.getSheetByName(PAYROLL_UNCLASSIFIED_SHEET);
  if (!sheet) sheet = ss.insertSheet(PAYROLL_UNCLASSIFIED_SHEET);
  else sheet.clearContents();

  if (!rows.length) {
    sheet.getRange(1, 1).setValue('未分類の仕訳はありませんでした ✅').setFontColor('#1a7a4a').setFontWeight('bold').setFontFamily('メイリオ');
    return;
  }

  sheet.getRange(1, 1, 1, 6)
    .setValues([['日付', '区分', '金額', '品目', 'メモタグ', '摘要']])
    .setBackground('#0D3B66').setFontColor('#ffffff').setFontWeight('bold').setFontFamily('メイリオ');
  sheet.getRange(2, 1, rows.length, 6).setValues(rows);
  sheet.getRange(2, 3, rows.length, 1).setNumberFormat('#,##0');
  sheet.autoResizeColumns(1, 6);
  sheet.setColumnWidth(6, 200);
  sheet.setFrozenRows(1);
}

// 期間内の月リスト（YYYY-MM 形式）を生成
function generatePayrollMonths_(startDate, endDate) {
  const months = [];
  const end    = new Date(endDate);
  const cur    = new Date(startDate);
  cur.setDate(1);
  while (cur <= end) {
    months.push(Utilities.formatDate(cur, 'Asia/Tokyo', 'yyyy-MM'));
    cur.setMonth(cur.getMonth() + 1);
  }
  return months;
}
