// ============================================================
// 月次概況シート生成
// ============================================================
// freee PL試算表データから「月次決算概要 + 法人税・消費税」
// 2セクション構成の月次概況シートを生成する。
// SGA科目はAPIレスポンス順序から自動検出。
// 旧 freee_main.js から分離 (2026-06-03)
// ============================================================

const GAIKYO_SHEET = '月次概況';

/**
 * freee PLデータから月次概況シートを生成する。
 * 当期・前期の試算表（PL）を取得し、売上高〜当期純利益の前期比較表を作成する。
 * SGA科目はAPIレスポンスの順序から自動検出する。
 */
function createGaikyoSheet() {
  if (!isAuthorized()) { SpreadsheetApp.getUi().alert('⚠ まず「① freee に接続する」を実行してください。'); return; }
  const { companies } = getSelectedCompanies_();
  if (companies.length === 0) { SpreadsheetApp.getUi().alert('⚠ 事業所が未選択です。'); return; }
  const co = companies[0];
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  ss.toast('(1/3) 前期日付を取得中...', '処理中', -1);
  const prevDates = getPrevFiscalDates_(co);

  // 当期PL・前期PL を並列取得
  ss.toast('(2/3) PL試算表を並列取得中... (' + co.companyName + ')', '処理中', -1);
  const commonCur  = { company_id: co.companyId, start_date: co.startDate, end_date: co.endDate, account_item_display_type: 'account_item' };
  const reqs = [{ endpoint: '/api/1/reports/trial_pl', params: commonCur, key: 'curr' }];
  if (prevDates) {
    reqs.push({
      endpoint: '/api/1/reports/trial_pl',
      params: { company_id: co.companyId, start_date: prevDates.startDate, end_date: prevDates.endDate, account_item_display_type: 'account_item' },
      key: 'prev',
    });
  }
  const plRes = apiGetMulti_(reqs);
  const currBal = plRes.curr?.trial_pl?.balances ?? [];
  const prevBal = plRes.prev?.trial_pl?.balances ?? [];

  // ── マップ構築（カテゴリと個別科目を別マップに保持）─────────
  // 旧実装は単一マップで「個別→カテゴリで上書き」していたが、
  // 同名衝突時に個別科目値が消える問題があった。
  // 新実装: itemMap（個別科目）と catMap（カテゴリ合計）を分離し、
  // gm() は「catMap → itemMap」の順で参照する（カテゴリ合計優先）。
  const buildMaps = bals => {
    const itemMap = {};
    const catMap  = {};
    for (const b of bals) {
      const bal = b.closing_balance || 0;
      if (b.account_item_name) {
        itemMap[b.account_item_name] = bal;
      } else {
        const n = b.account_category_name || b.name;
        if (n) catMap[n] = bal;
      }
    }
    return { itemMap, catMap };
  };
  const curr = buildMaps(currBal);
  const prev = buildMaps(prevBal);

  // 複数キー対応のルックアップ（catMap優先 → itemMap）
  //   maps: { itemMap, catMap } を渡す
  const gm = (maps, ...keys) => {
    for (const k of keys) if (maps.catMap[k]  !== undefined) return maps.catMap[k];
    for (const k of keys) if (maps.itemMap[k] !== undefined) return maps.itemMap[k];
    return 0;
  };

  // 販管費の個別科目を当期APIレスポンスの順序から検出
  // （売上総損益金額 〜 営業損益金額 の間にある account_item_name）
  const sgaItems = [];
  let inSGA = false;
  for (const b of currBal) {
    const n = b.account_item_name || b.account_category_name || b.name || '';
    if (/売上総損益/.test(n)) { inSGA = true; continue; }
    // freeeが返すSGA終端: '営業損益金額' / '販売管理費.*計' / '販売費及び一般管理費'（カテゴリ合計行）
    if (b.account_item_name) {
      // 個別科目行: inSGA 中は sgaItems に追加
      if (inSGA && !sgaItems.includes(b.account_item_name)) sgaItems.push(b.account_item_name);
    } else {
      // カテゴリ合計行: 営業損益 or 販管費合計行が来たら終了
      if (/営業損益|販売管理費.*計|^販売費及び一般管理費$|^販管費$/.test(n)) { inSGA = false; break; }
    }
  }
  // 前期にしか存在しない販管費科目を補完（当期のSGA範囲内に限定）
  if (sgaItems.length > 0) {
    for (const b of prevBal) {
      if (!b.account_item_name) continue;
      if (sgaItems.includes(b.account_item_name)) continue;
      if ((b.closing_balance || 0) === 0) continue;
      // 同一カテゴリ配下の科目かを account_category_name で簡易判定
      const inSgaCat = /販売費|販管費|一般管理費/.test(b.account_category_name || '');
      if (inSgaCat) sgaItems.push(b.account_item_name);
    }
  }

  ss.toast('(3/3) 概況シートを構築中...', '処理中', -1);
  // curr/prev はそれぞれ { itemMap, catMap } を持つ
  writeGaikyoSheet_(ss, co, prevDates, curr, prev, sgaItems, gm);
  setSheetOrder_(ss, ['BS(取引先別)', 'PL(取引先別)', 'CR(取引先別)', '前期比較BS', '前期比較PL', '前期比較CR', GAIKYO_SHEET, HOME_SHEET]);
  ss.toast('✅ 月次概況シートを更新しました', '完了', 5);
}

/**
 * 月次概況シートのレイアウトを書き出す（Excelフォーマット準拠）。
 *
 * 列構成（7列）:
 *   A(1)=項目/税目  B(2)=前期/前年年税額  C(3)=当期/当期年税額
 *   D(4)=増減額/前期比増減  E(5)=増減率/中間納付額
 *   F(6)=コメント/当期確定納付額（仮）  G(7)=余白
 */
function writeGaikyoSheet_(ss, co, prevDates, curr, prev, sgaItems, gm) {
  // ── カラーパレット ─────────────────────────────────────────
  const C = {
    darkBlue:  '#1F4E79',
    midBlue:   '#BDD7EE',
    lightBlue: '#D9E1F2',
    white:     '#FFFFFF',
    gray:      '#F2F2F2',
    grayFg:    '#555555',
    yellow:    '#FFF2CC',
    subText:   '#888888',
    border:    '#AAAAAA',
    innerBorder: '#D0D0D0',
  };
  const BS = SpreadsheetApp.BorderStyle.SOLID;
  // 金額: 正=カンマ区切り 負=△ ゼロ=0（ゼロは - でなく 0 表示）
  const NF_AMT   = '#,##0;"△ "#,##0';
  const NF_DELTA = '#,##0;"△ "#,##0';
  // 増減率: 正=0.00% 負=△0.00% ゼロ=-
  const NF_PCT   = '0.00%;"△ "0.00%;"-"';
  // 利益率: プレーン % 形式（正=43.52% 負=-43.52% ゼロ=-）
  const NF_RATIO = '0.00%;-0.00%;"-"';

  // ── 集計値 ────────────────────────────────────────────────
  // freeeが返す実際のカテゴリ名に合わせた複数キー指定
  // カテゴリ合計行: freeeは通常「○○金額」（小計）と「○○」（カテゴリ名）の両方を返す
  const cSales   = gm(curr, '売上高',     '売上高 計');
  const pSales   = gm(prev, '売上高',     '売上高 計');
  const cCOGS    = gm(curr, '売上原価',   '売上原価 計', '仕入高');
  const pCOGS    = gm(prev, '売上原価',   '売上原価 計', '仕入高');
  const cGross   = gm(curr, '売上総損益金額') || (cSales - cCOGS);
  const pGross   = gm(prev, '売上総損益金額') || (pSales - pCOGS);
  // SGA合計: まずカテゴリ合計キーで検索し、見つからなければ個別科目を合算
  // （account_item_display_type:'account_item' ではカテゴリ合計行が返らないケースあり）
  const cSGA_map = gm(curr, '販売費及び一般管理費', '販売管理費 計', '販売費及び一般管理費 計', '販管費', '販管費 計');
  const pSGA_map = gm(prev, '販売費及び一般管理費', '販売管理費 計', '販売費及び一般管理費 計', '販管費', '販管費 計');
  // SGA合計フォールバック: itemMap から個別科目を合算（カテゴリ合計が返らないケース対応）
  const cSGA     = cSGA_map || sgaItems.reduce((s, k) => s + (curr.itemMap[k] || 0), 0);
  const pSGA     = pSGA_map || sgaItems.reduce((s, k) => s + (prev.itemMap[k] || 0), 0);
  const cOpInc   = gm(curr, '営業損益金額',     '営業利益')     || (cGross - cSGA);
  const pOpInc   = gm(prev, '営業損益金額',     '営業利益')     || (pGross - pSGA);
  const cNonOpIn = gm(curr, '営業外収益');
  const pNonOpIn = gm(prev, '営業外収益');
  const cNonOpEx = gm(curr, '営業外費用');
  const pNonOpEx = gm(prev, '営業外費用');
  const cOrdInc  = gm(curr, '経常損益金額',     '経常利益')     || (cOpInc + cNonOpIn - cNonOpEx);
  const pOrdInc  = gm(prev, '経常損益金額',     '経常利益')     || (pOpInc + pNonOpIn - pNonOpEx);
  const cSplIn   = gm(curr, '特別利益');
  const pSplIn   = gm(prev, '特別利益');
  const cSplEx   = gm(curr, '特別損失');
  const pSplEx   = gm(prev, '特別損失');
  const cPreTax  = gm(curr, '税引前当期純損益金額', '税引前当期純利益');
  const pPreTax  = gm(prev, '税引前当期純損益金額', '税引前当期純利益');
  // 法人税: freeeは「法人税、住民税及び事業税」（読点は全角「、」）
  const cTax     = gm(curr, '法人税、住民税及び事業税', '法人税・住民税及び事業税', '法人税等');
  const pTax     = gm(prev, '法人税、住民税及び事業税', '法人税・住民税及び事業税', '法人税等');
  const cNet     = gm(curr, '当期純損益金額',     '当期純利益');
  const pNet     = gm(prev, '当期純損益金額',     '当期純利益');

  // ── 期間テキスト（yyyy-MM  yyyy-MM 形式）────────────────
  const fmtPeriod = (sd, ed) => {
    if (!sd) return '前期';
    return sd.substring(0, 7) + '  ' + ed.substring(0, 7);
  };
  const lblCurr = fmtPeriod(co.startDate, co.endDate);
  const lblPrev = prevDates ? fmtPeriod(prevDates.startDate, prevDates.endDate) : '前期';

  // 決算期情報（例: 2025年 / 3月期）
  const endYear  = co.endDate ? co.endDate.substring(0, 4) : '';
  const endMonth = co.endDate ? String(parseInt(co.endDate.substring(5, 7))) : '';

  // ── シート作成 ────────────────────────────────────────────
  const existing = ss.getSheetByName(GAIKYO_SHEET);
  if (existing) ss.deleteSheet(existing);
  const sh = ss.insertSheet(GAIKYO_SHEET);
  sh.setTabColor('#1a73e8');
  sh.setHiddenGridlines(false);  // グリッド線を表示

  // 列幅
  [170, 110, 110, 110, 95, 140, 10].forEach((w, i) => sh.setColumnWidth(i + 1, w));

  // ── ヘルパー ──────────────────────────────────────────────
  let r = 1;
  const cell   = (row, col) => sh.getRange(row, col);
  const rng    = (row, col, nr, nc) => sh.getRange(row, col, nr, nc);
  const row6   = (row) => sh.getRange(row, 1, 1, 6);

  // st(): セルへスタイルを適用する。
  //   フォント名・縦位置は最後に一括適用するため、ここでは設定しない（高速化）
  const st = (range, opts) => {
    const { bg, fg, bold, sz, ha, nf, italic } = opts || {};
    if (bg  !== undefined) range.setBackground(bg);
    if (fg  !== undefined) range.setFontColor(fg);
    if (bold !== undefined) range.setFontWeight(bold ? 'bold' : 'normal');
    if (sz  !== undefined) range.setFontSize(sz);
    if (ha  !== undefined) range.setHorizontalAlignment(ha);
    if (nf  !== undefined) range.setNumberFormat(nf);
    if (italic !== undefined) range.setFontStyle(italic ? 'italic' : 'normal');
    return range;
  };

  const spacer = (h) => { sh.setRowHeight(r, h || 6); r++; };

  // ── ① ヘッダーテーブル（行1〜2）────────────────────────
  // Row 1: 会社名 | [会社名(B:C merge)] | 決算期 | [year]年 | [month]月期
  sh.setRowHeight(1, 20);
  st(cell(1, 1), { bold: true, sz: 10 }).setValue('会社名');
  st(rng(1, 2, 1, 2).merge(), { sz: 10 }).setValue(co.companyName);
  st(cell(1, 4), { bold: true, sz: 10, ha: 'center' }).setValue('決算期');
  st(cell(1, 5), { sz: 10, ha: 'center' }).setValue(endYear + '年');
  st(cell(1, 6), { sz: 10, ha: 'center' }).setValue(endMonth + '月期');

  // Row 2: 会計ソフト | freee | 月次決算 | [month]月分月次決算(E:F merge)
  sh.setRowHeight(2, 20);
  st(cell(2, 1), { bold: true, sz: 10 }).setValue('会計ソフト');
  st(cell(2, 2), { sz: 10 }).setValue('freee');
  st(cell(2, 4), { bold: true, sz: 10, ha: 'center' }).setValue('月次決算');
  st(rng(2, 5, 1, 2).merge(), { sz: 10, ha: 'center' }).setValue(endMonth + '月分月次決算');

  // ヘッダーテーブルに枠線
  rng(1, 1, 2, 6).setBorder(true, true, true, true, true, true, C.border, BS);
  r = 3;

  // ── ② 大見出し「１．月次決算概要」───────────────────────
  sh.setRowHeight(r, 26);
  st(row6(r).merge(), { bg: C.darkBlue, fg: C.white, bold: true, sz: 11 })
    .setValue('１．月次決算概要');
  r++;

  // ── セクション見出し（タイトル左 A:E merge ＋ 単位右 F）──
  const writeSecHdr = (title) => {
    sh.setRowHeight(r, 22);
    st(rng(r, 1, 1, 5).merge(), { bg: C.gray, fg: C.grayFg, bold: true, sz: 10 })
      .setValue(title);
    st(cell(r, 6), { bg: C.gray, fg: C.grayFg, sz: 9, ha: 'right' })
      .setValue('（単位：円）');
    r++;
  };

  // ── 列ヘッダー（項目 | 前期期間 | 当期期間 | 増減額 | 増減率（%）| コメント）
  const writeColHdr = () => {
    sh.setRowHeight(r, 24);
    row6(r).setValues([['項目', lblPrev, lblCurr, '増減額', '増減率（%）', 'コメント']]);
    st(row6(r), { bg: C.darkBlue, fg: C.white, bold: true, sz: 10, ha: 'center' });
    st(cell(r, 1), { ha: 'left' });
    r++;
  };

  // ── データ行（金額）
  const writeData = (label, pv, cv, isBold, bg) => {
    sh.setRowHeight(r, 20);
    const dif = cv - pv;
    const rat = pv !== 0 ? (cv - pv) / pv : null;
    st(cell(r, 1), { bold: isBold, sz: 10, ha: 'left' }).setValue(label);
    st(cell(r, 2), { bold: isBold, sz: 10, ha: 'right', nf: NF_AMT }).setValue(pv);
    st(cell(r, 3), { bold: isBold, sz: 10, ha: 'right', nf: NF_AMT }).setValue(cv);
    st(cell(r, 4), { bold: isBold, sz: 10, ha: 'right', nf: NF_DELTA }).setValue(dif);
    if (rat !== null) {
      st(cell(r, 5), { sz: 10, ha: 'right', nf: NF_PCT }).setValue(rat);
    } else {
      st(cell(r, 5), { sz: 10, ha: 'center', fg: C.subText }).setValue('-');
    }
    st(cell(r, 6), { sz: 10 });
    if (bg) sh.getRange(r, 1, 1, 6).setBackground(bg);
    r++;
  };

  // ── 利益率行（イタリック・グレー）
  const writeRatioRow = (label, pNum, cNum, basePrev, baseCurr) => {
    sh.setRowHeight(r, 18);
    const pv = basePrev !== 0 ? pNum / basePrev : null;
    const cv = baseCurr !== 0 ? cNum / baseCurr : null;
    st(cell(r, 1), { italic: true, fg: C.subText, sz: 10 }).setValue(label);
    if (pv !== null) st(cell(r, 2), { italic: true, fg: C.subText, sz: 10, ha: 'right', nf: NF_RATIO }).setValue(pv);
    if (cv !== null) st(cell(r, 3), { italic: true, fg: C.subText, sz: 10, ha: 'right', nf: NF_RATIO }).setValue(cv);
    // 増減額・増減率は「-」表示（率行には増減計算なし）
    st(cell(r, 4), { italic: true, fg: C.subText, sz: 10, ha: 'center' }).setValue('-');
    st(cell(r, 5), { italic: true, fg: C.subText, sz: 10, ha: 'center' }).setValue('-');
    r++;
  };

  // ── Section ①：売上高－売上総利益 ───────────────────────
  writeSecHdr('①売上高－売上総利益');
  writeColHdr();
  writeData('売上高', pSales, cSales, true, C.lightBlue);
  writeData('売上原価', pCOGS, cCOGS, false);   // ゼロでも常に表示
  writeData('売上総利益', pGross, cGross, true, C.midBlue);
  writeRatioRow('売上総利益率（%）', pGross, cGross, pSales, cSales);

  spacer();

  // ── Section ②：販管費－営業利益 ────────────────────────
  // 表示科目は会社によらず固定（残りは「その他販管費」に合算）
  const FIXED_SGA = ['給料手当', '外注費', '消耗品費', '減価償却費', '法定福利費'];
  // 個別科目アクセスは itemMap を参照（カテゴリ合計と名前衝突しても誤参照しない）
  const cItem = curr.itemMap;
  const pItem = prev.itemMap;
  const cFixedSum = FIXED_SGA.reduce((s, k) => s + (cItem[k] || 0), 0);
  const pFixedSum = FIXED_SGA.reduce((s, k) => s + (pItem[k] || 0), 0);
  writeSecHdr('②販売費及び一般管理費－営業利益');
  writeColHdr();
  FIXED_SGA.forEach(item => writeData(item, pItem[item] || 0, cItem[item] || 0, false));
  writeData('その他販管費', pSGA - pFixedSum, cSGA - cFixedSum, false);
  writeData('販管費合計', pSGA, cSGA, true, C.lightBlue);
  writeRatioRow('（販管費率（%））', pSGA, cSGA, pSales, cSales);
  writeData('営業利益', pOpInc, cOpInc, true, C.midBlue);
  writeRatioRow('営業利益率（%）', pOpInc, cOpInc, pSales, cSales);

  spacer();

  // ── Section ⑥：営業外損益－経常利益 ─────────────────────
  writeSecHdr('⑥営業外損益');
  writeColHdr();
  writeData('営業外収益', pNonOpIn, cNonOpIn, false);
  writeData('営業外費用', pNonOpEx, cNonOpEx, false);
  writeData('経常利益', pOrdInc, cOrdInc, true, C.midBlue);
  writeRatioRow('経常利益率（%）', pOrdInc, cOrdInc, pSales, cSales);

  spacer();

  // ── Section ⑦：特別損益－当期純損益 ─────────────────────
  writeSecHdr('⑦当期純損益');
  writeColHdr();
  writeData('特別利益', pSplIn, cSplIn, false);   // ゼロでも表示
  writeData('特別損失', pSplEx, cSplEx, false);   // ゼロでも表示
  writeData('税引前当期純利益', pPreTax, cPreTax, true, C.lightBlue);
  writeData('法人税、住民税及び事業税', pTax, cTax, false);
  writeData('当期純利益', pNet, cNet, true, C.midBlue);
  writeRatioRow('当期純利益率（%）', pNet, cNet, pSales, cSales);

  spacer(); spacer();

  // ── 大見出し「２．法人税・消費税」───────────────────────
  sh.setRowHeight(r, 26);
  st(row6(r).merge(), { bg: C.darkBlue, fg: C.white, bold: true, sz: 11 })
    .setValue('２．法人税・消費税');
  r++;

  // 法人税セクションは見出し後に空行を1行入れる（税目別内訳テキスト行は不要）
  spacer(8);

  // 法人税 列ヘッダー（6列）: 列A は空白
  const TAX_HDR = ['', '前年年税額', '当期年税額', '前期比増減', '中間納付額', '当期確定納付額（仮）'];
  sh.setRowHeight(r, 24);
  row6(r).setValues([TAX_HDR]);
  st(row6(r), { bg: C.darkBlue, fg: C.white, bold: true, sz: 9, ha: 'center' });
  st(cell(r, 1), { ha: 'left' });
  r++;

  // 手入力税行（B〜F すべて黄色）
  const writeTaxRowManual = (label, isBold) => {
    sh.setRowHeight(r, 20);
    st(cell(r, 1), { bold: !!isBold, sz: 10 }).setValue(label);
    // B〜F を一括スタイル設定（5セル分まとめてレンジ操作）
    const range = sh.getRange(r, 2, 1, 5);
    range.setBackground(C.yellow).setNumberFormat(NF_AMT)
      .setHorizontalAlignment('right').setFontSize(10)
      .setFontWeight(isBold ? 'bold' : 'normal');
    r++;
  };

  writeTaxRowManual('法人税及び地方法人税', false);
  writeTaxRowManual('都民税及び事業税等',   false);

  // 法人税合計: B/C/D は PL自動取得、E/F は手入力
  sh.setRowHeight(r, 20);
  st(cell(r, 1), { bold: true, sz: 10 }).setValue('法人税合計');
  st(cell(r, 2), { bold: true, sz: 10, ha: 'right', nf: NF_AMT }).setValue(pTax);
  st(cell(r, 3), { bold: true, sz: 10, ha: 'right', nf: NF_AMT }).setValue(cTax);
  st(cell(r, 4), { bold: true, sz: 10, ha: 'right', nf: NF_DELTA }).setValue(cTax - pTax);
  // E〜F を一括スタイル設定
  sh.getRange(r, 5, 1, 2)
    .setBackground(C.yellow).setNumberFormat(NF_AMT)
    .setHorizontalAlignment('right').setFontSize(10).setFontWeight('bold');
  r++;

  writeTaxRowManual('消費税', false);

  spacer();

  // ── 納付期限・納付額合計（E列ラベル・F列入力セル）────────
  sh.setRowHeight(r, 20);
  st(cell(r, 5), { bold: true, sz: 10, ha: 'right' }).setValue('納付期限：');
  sh.getRange(r, 6).setBackground(C.yellow).setFontSize(10).setHorizontalAlignment('left');
  r++;
  sh.setRowHeight(r, 20);
  st(cell(r, 5), { bold: true, sz: 10, ha: 'right' }).setValue('納付額合計：');
  sh.getRange(r, 6).setBackground(C.yellow).setNumberFormat(NF_AMT)
    .setHorizontalAlignment('right').setFontSize(10);
  r++;

  // ── 枠線（全体） ────────────────────────────────────────
  // 内側細線
  sh.getRange(3, 1, r - 3, 6)
    .setBorder(null, null, null, null, true, true, C.innerBorder, BS);
  // 外枠
  sh.getRange(3, 1, r - 3, 6)
    .setBorder(true, true, true, true, null, null, C.border, BS);

  // ── 一括適用: フォントファミリ・縦位置（st()から除外したものをまとめて）
  sh.getRange(1, 1, r - 1, 7)
    .setFontFamily('メイリオ')
    .setVerticalAlignment('middle');

  SpreadsheetApp.flush();
}
