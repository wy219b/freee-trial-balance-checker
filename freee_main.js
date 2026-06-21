// ============================================================
// JDL内訳書 転記用シート生成スクリプト（freee API 直結版）
// Google Apps Script
// ============================================================
// 【初期設定手順】
//   1. freeeアプリ管理 https://app.secure.freee.co.jp/oauth/applications
//      でアプリを作成。コールバックURL: urn:ietf:wg:oauth:2.0:oob
//   2. GASのプロジェクト設定 → スクリプトプロパティ に以下を登録
//      FREEE_CLIENT_ID     : freeeアプリのクライアントID
//      FREEE_CLIENT_SECRET : freeeアプリのクライアントシークレット
//   3. メニュー「① freee に接続する」→「② 認証コードを入力」の順に実行
//   4. メニュー「③ 事業所・会計年度を設定」を実行 → 設定シートが作成される
//   5. 設定シートで「対象」列にチェック、「会計年度」を選択
// ============================================================

const APP = {
  REDIRECT_URI: 'urn:ietf:wg:oauth:2.0:oob',
  AUTH_URL:     'https://accounts.secure.freee.co.jp/public_api/authorize',
  TOKEN_URL:    'https://accounts.secure.freee.co.jp/public_api/token',
  API_BASE:     'https://api.freee.co.jp',
};

const SETTING_SHEET = '⚙️設定';
const HOME_SHEET    = '🏠 ホーム';

// ============================================================
// ── ホームシート ──────────────────────────────────────────────
// ============================================================

// チェックボックスのカスタム値（参考: freee-file-tool の BTN_EXEC と同方式）
//   checked → 'EXEC' / unchecked → '□'
const BTN_EXEC = 'EXEC';

// ホームシートのレイアウト定数
//   参考UIの freee-file-tool と完全同一の列構成・列幅
//
//   A  (col 1,  10px): 余白
//   B  (col 2, 110px): 行ラベル（グループ名・説明など）
//   C  (col 3, 185px): 入力エリア（将来のドロップダウン等のため確保）
//   D  (col 4, 140px): ボタン左側 ― テキストラベル（右ボーダーなし）
//   E  (col 5,  46px): ボタン右側 ― チェックボックス □ ← クリックする（左ボーダーなし）
//   F  (col 6, 170px): 結果・ステータス表示
//   G  (col 7,  10px): 余白
//
//   D と E を隣接・境界線なしで配置 → 1つのボタンに見える
//   [  ラベルテキスト  ][□]  ← □ をクリックで実行
//
const HOME_CB_COL     = 5;  // E列: チェックボックス
const HOME_STATUS_COL = 6;  // F列: ステータス
const HOME_TOTAL_COLS = 7;  // 全体列数
const BTN_LBL_COL     = 4;  // D列: ボタンラベル
const HOME_ROW_LBL    = 2;  // B列: 行ラベル
const HOME_INPUT_COL  = 3;  // C列: 入力

// ドロップダウン行（事業所・会計年度）
const HOME_COMPANY_ROW = 8;  // 事業所選択行
const HOME_FY_ROW      = 9;  // 会計年度選択行

// ホームシートのボタン定義
//   row   : ボタン行（1始まり）
//   fn    : 実行する関数名
//   label : ボタンに表示するテキスト（D列）
//   color : ボタン背景色  font: ボタン文字色  border: 枠線色
// ボタン色（参考UIと統一）
//   実行ボタン: #1a73e8（青） チェックボックス側: #1557b0（濃い青）
//   サブボタン: #5f6368（グレー）チェックボックス側: #444746
const BTN_BLUE = { color: '#1a73e8', font: '#ffffff', border: '#1557b0' };
const BTN_GRAY = { color: '#5f6368', font: '#ffffff', border: '#444746' };

// HOME_BUTTONS の各フィールド
//   row  : 行番号
//   fn   : 実行する関数名
//   desc : B列に表示する左側ラベルテキスト（説明・機能名）
//   label: D列に表示するボタンテキスト（短め）
//   color/font/border: ボタン色（BTN_BLUE / BTN_GRAY）
// fn は関数参照（文字列ではなく直接参照）。GASは全 .js ファイルの function宣言を
// 事前ホイストするため、ここから参照可能。dispatchHomeButton_ の switch 文を不要にする。
const HOME_BUTTONS = [
  // ── 初期設定（section row 4）─────────────────────────────
  { row:  5, fn: connectFreee,             desc: '① freee認証',                       label: '🔗 接続する',  ...BTN_BLUE },
  { row:  6, fn: setupCompanyList,         desc: '② 事業所設定',                      label: '🏢 設定する',  ...BTN_BLUE },
  // ── メイン操作（section row 10）──────────────────────────
  { row: 11, fn: createPartnerReport,      desc: 'BS・PL・CR（取引先別）',             label: '📊 更新する',  ...BTN_BLUE },
  { row: 12, fn: createComparisonReport,   desc: 'BS・PL・CR（前期比較）',             label: '📊 更新する',  ...BTN_BLUE },
  { row: 13, fn: createGaikyoSheet,        desc: '月次概況シート',                    label: '📋 生成する',  ...BTN_BLUE },
  // ── 照合ツール（section row 15）──────────────────────────
  { row: 16, fn: runPayrollCheck,          desc: '源泉所得税・社会保険料 照合',       label: '💴 照合する',  ...BTN_BLUE },
  { row: 17, fn: setupPayrollKeywordSheet, desc: '照合キーワード設定',                label: '⚙️ 設定する',  ...BTN_BLUE },
  // ── 内訳書シート（section row 19）───────────────────────────
  { row: 20, fn: createFormattedBSPL,      desc: '内訳書形式 BS・PL・CR シート生成',  label: '📄 生成する',  ...BTN_BLUE },
];
// ※ 行番号対応:
//   1=上余白, 2=タイトル, 3=使い方バー
//   4=初期設定ヘッダー, 5=①freee認証, 6=②事業所設定
//   7=事業所・会計年度ヘッダー, 8=事業所dropdown, 9=会計年度dropdown
//   10=メイン操作セクション, 11=BS/PL取引先別, 12=BS/PL前期比較, 13=月次概況
//   14=スペーサー, 15=照合ツールセクション, 16=照合, 17=キーワード設定
//   18=スペーサー, 19=内訳書シートセクション, 20=内訳書形式 BS・PL・CR

// ステータスセル（F列）に色付きテキストを書き込む
function setHomeStatus_(sheet, row, msg, type) {
  const COLORS = { ok: '#137333', error: '#c5221f', info: '#1967d2', warn: '#b06000' };
  sheet.getRange(row, HOME_STATUS_COL)
    .setValue(msg)
    .setFontColor(COLORS[type] || '#444444')
    .setFontSize(10).setFontFamily('メイリオ')
    .setVerticalAlignment('middle');
  SpreadsheetApp.flush();
}

// ホームシートを生成（または再描画）する
//   silent=true のときはアラートを表示しない（rebuildHomeSheet_ から呼ばれる）
function setupHomeSheet(silent) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(HOME_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(HOME_SHEET); // 末尾に挿入（後でsetSheetOrder_で位置を確定）
  } else {
    sheet.clearContents();
    sheet.clearFormats();
    sheet.getDataRange().clearDataValidations();
  }

  const BS = SpreadsheetApp.BorderStyle.SOLID;

  // タブ色
  sheet.setTabColor('#1a73e8');
  sheet.setHiddenGridlines(true);

  // ── 列幅（参考UIと完全一致）──
  sheet.setColumnWidth(1, 10);   // A: 余白
  sheet.setColumnWidth(2, 110);  // B: 行ラベル
  sheet.setColumnWidth(3, 185);  // C: 入力エリア（ドロップダウン行のみ使用）
  sheet.setColumnWidth(4, 140);  // D: ボタンラベルテキスト
  sheet.setColumnWidth(5, 46);   // E: チェックボックス □
  sheet.setColumnWidth(6, 170);  // F: 結果・ステータス
  sheet.setColumnWidth(7, 10);   // G: 余白

  // 全体背景
  sheet.getRange(1, 1, 21, HOME_TOTAL_COLS).setBackground('#ffffff');

  // ── 行1: 上余白
  sheet.setRowHeight(1, 6);

  // ── 行2: タイトルバー
  sheet.setRowHeight(2, 44);
  sheet.getRange(2, 1, 1, HOME_TOTAL_COLS).merge()
    .setValue('試算表・勘定科目内訳確認')
    .setBackground('#1a73e8').setFontColor('#ffffff')
    .setFontSize(16).setFontWeight('bold').setFontFamily('メイリオ')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  // ── 行3: 使い方バー
  sheet.setRowHeight(3, 24);
  sheet.getRange(3, 1, 1, HOME_TOTAL_COLS).merge()
    .setValue('🔔 ボタンの使い方：右端の青い□をクリックすると実行されます（自動で元に戻ります）')
    .setBackground('#fff8e1').setFontColor('#b06000').setFontSize(10)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');

  // ── セクションヘッダー描画ヘルパー
  const section = (row, text, bg, fg) => {
    sheet.setRowHeight(row, 24);
    sheet.getRange(row, 1, 1, HOME_TOTAL_COLS).merge()
      .setValue(text)
      .setBackground(bg || '#e8f0fe').setFontColor(fg || '#1a73e8')
      .setFontSize(11).setFontWeight('bold').setFontFamily('メイリオ')
      .setVerticalAlignment('middle');
  };

  // ── 行4: 初期設定セクションヘッダー（グレー）
  section(4, '⚙️  初期設定（初回のみ）', '#f1f3f4', '#555555');

  // ── 行7: 事業所・会計年度セクション
  section(7, '事業所・会計年度');

  // 行8: 事業所ドロップダウン
  sheet.setRowHeight(HOME_COMPANY_ROW, 34);
  sheet.getRange(HOME_COMPANY_ROW, HOME_ROW_LBL)
    .setValue('🏢 事業所')
    .setFontWeight('bold').setFontSize(11).setFontColor('#444444').setFontFamily('メイリオ')
    .setHorizontalAlignment('left').setVerticalAlignment('middle');
  applyInputStyle_(sheet.getRange(HOME_COMPANY_ROW, HOME_INPUT_COL));
  sheet.getRange(HOME_COMPANY_ROW, HOME_STATUS_COL)
    .setValue('---').setFontColor('#888888').setFontSize(10)
    .setFontFamily('メイリオ').setVerticalAlignment('middle');

  // 行9: 会計年度ドロップダウン
  sheet.setRowHeight(HOME_FY_ROW, 34);
  sheet.getRange(HOME_FY_ROW, HOME_ROW_LBL)
    .setValue('📅 会計年度')
    .setFontWeight('bold').setFontSize(11).setFontColor('#444444').setFontFamily('メイリオ')
    .setHorizontalAlignment('left').setVerticalAlignment('middle');
  applyInputStyle_(sheet.getRange(HOME_FY_ROW, HOME_INPUT_COL));
  sheet.getRange(HOME_FY_ROW, HOME_STATUS_COL)
    .setValue('').setFontColor('#444444').setFontSize(10)
    .setFontFamily('メイリオ').setVerticalAlignment('middle');

  // ── セクション配置 ──
  //   row 10: メイン操作セクション  row11: BS/PL取引先別, row12: BS/PL前期比較, row13: 月次概況
  //   row 14: スペーサー（6px）
  //   row 15: 照合ツールセクション  row16: 照合, row17: キーワード設定
  //   row 18: スペーサー（6px）
  //   row 19: 内訳書シートセクション  row20: 内訳書形式 BS・PL・CR
  section(10, 'メイン操作');
  section(15, '照合ツール');
  section(19, '内訳書シート');

  // セクション間スペーサー行
  sheet.setRowHeight(14, 6);
  sheet.setRowHeight(18, 6);

  // ── ボタン行（ボタン行のみ）──────────────────────────────────
  //   B列 : 機能説明ラベル
  //   C列 : 空白（ボタン行には入力エリアなし）
  //   D列 : ボタンラベルテキスト（右ボーダーなし）
  //   E列 : チェックボックス □（左ボーダーなし）
  //   F列 : ステータス
  //
  HOME_BUTTONS.forEach(btn => {
    sheet.setRowHeight(btn.row, 34);

    // B列: 機能説明ラベル
    sheet.getRange(btn.row, HOME_ROW_LBL)
      .setValue(btn.desc)
      .setFontWeight('bold').setFontSize(11).setFontColor('#444444').setFontFamily('メイリオ')
      .setHorizontalAlignment('left').setVerticalAlignment('middle');

    // C列: 空白（ボタン行にはグレーエリア不要）
    sheet.getRange(btn.row, HOME_INPUT_COL)
      .setBackground('#ffffff').clearFormat();
    sheet.getRange(btn.row, HOME_INPUT_COL)
      .setBackground('#ffffff');

    // D列: ボタンラベルテキスト（右ボーダーなし）
    sheet.getRange(btn.row, BTN_LBL_COL)
      .setValue(btn.label)
      .setBackground(btn.color).setFontColor(btn.font)
      .setFontWeight('bold').setFontSize(11).setFontFamily('メイリオ')
      .setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setBorder(true, true, true, false, false, false, btn.border, BS);

    // E列: チェックボックス □（左ボーダーなし）← クリックする
    const cbCell = sheet.getRange(btn.row, HOME_CB_COL);
    cbCell.insertCheckboxes(BTN_EXEC, '□').setValue('□');
    cbCell
      .setBackground(btn.border).setFontColor('#ffffff')
      .setFontSize(14).setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setBorder(true, false, true, true, false, false, btn.border, BS)
      .setNote('クリックで実行');

    // F列: ステータス（初期は "---"）
    sheet.getRange(btn.row, HOME_STATUS_COL)
      .setValue('---').setFontColor('#888888').setFontSize(10)
      .setFontFamily('メイリオ').setVerticalAlignment('middle');
  });

  // 余分な行・列を非表示
  const MAX_ROW = 22;
  if (sheet.getMaxRows() > MAX_ROW) sheet.hideRows(MAX_ROW + 1, sheet.getMaxRows() - MAX_ROW);

  // ボタン行以外の E列チェックボックスをクリア（スペーサー行等に残骸が出ないように）
  const btnRows = new Set(HOME_BUTTONS.map(b => b.row));
  for (let r = 1; r <= MAX_ROW; r++) {
    if (!btnRows.has(r)) {
      sheet.getRange(r, HOME_CB_COL).clearContent().clearDataValidations();
    }
  }
  if (sheet.getMaxColumns() > HOME_TOTAL_COLS)
    sheet.hideColumns(HOME_TOTAL_COLS + 1, sheet.getMaxColumns() - HOME_TOTAL_COLS);

  // ①② の C列に説明文を追加（ボタンループで白にリセットされるので後から書く）
  sheet.getRange(5, HOME_INPUT_COL)
    .setValue('freeeへのAPI接続を認証します')
    .setFontSize(10).setFontColor('#555555').setFontFamily('メイリオ')
    .setVerticalAlignment('middle');
  sheet.getRange(6, HOME_INPUT_COL)
    .setValue('事業所・会計年度を設定します')
    .setFontSize(10).setFontColor('#555555').setFontFamily('メイリオ')
    .setVerticalAlignment('middle');

  // onEdit トリガーを確認・登録
  setupOnEditTrigger_();

  // F列: ①行の認証ステータス更新
  refreshHomeStatus_();

  // 事業所・会計年度ドロップダウン更新
  refreshHomeDropdowns_(sheet);

  ss.setActiveSheet(sheet);

  if (!silent) {
    SpreadsheetApp.getUi().alert(
      'メニューシートを作成しました。\n\n' +
      '【次の手順】\n' +
      '① freee未接続の場合は「🔗 freeeを接続する」□ をクリック\n' +
      '② 「🏢 事業所・年度を設定する」□ をクリックして事業所を読み込む'
    );
  }
}

// セルに入力エリアスタイル（グレー背景＋枠線）を適用する
function applyInputStyle_(cell) {
  cell.setBackground('#f8f9fa').setFontSize(11).setVerticalAlignment('middle')
    .setBorder(true, true, true, true, false, false, '#cccccc', SpreadsheetApp.BorderStyle.SOLID);
}

// ホームシートを完全再描画（サイレント版）─ 🔄 再生成ボタンから呼ばれる
function rebuildHomeSheet_() {
  setupHomeSheet(true);
}

// 事業所・会計年度ドロップダウンを ⚙️設定 シートから読み込んで更新する
function refreshHomeDropdowns_(sheet) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!sheet) sheet = ss.getSheetByName(HOME_SHEET);
  if (!sheet) return;

  const settingSheet = ss.getSheetByName(SETTING_SHEET);
  if (!settingSheet) return;

  const data = settingSheet.getDataRange().getValues();
  if (data.length < 2) return;

  // 事業所名リストを作成
  const companyNames = [];
  let selectedCompany = '';
  let selectedFyLabel = '';
  let selectedPeriod  = '';

  for (let i = 1; i < data.length; i++) {
    const [companyId, companyName, checked, fyLabel, startDate, endDate] = data[i];
    if (!companyId) continue;
    const name = String(companyName || companyId);
    companyNames.push(name);
    if (checked) {
      selectedCompany = name;
      selectedFyLabel = String(fyLabel || '');
      // 期間テキスト
      const fmt = d => {
        if (!d) return '';
        if (typeof d === 'string') return d;
        return Utilities.formatDate(new Date(d), 'Asia/Tokyo', 'yyyy/MM/dd');
      };
      const s = fmt(startDate), e2 = fmt(endDate);
      selectedPeriod = (s && e2) ? s + ' 〜 ' + e2 : '';
    }
  }

  // C6: 事業所ドロップダウン
  const companyCell = sheet.getRange(HOME_COMPANY_ROW, HOME_INPUT_COL);
  if (companyNames.length > 0) {
    const rule = SpreadsheetApp.newDataValidation()
      .requireValueInList(companyNames, true).setAllowInvalid(false).build();
    companyCell.setDataValidation(rule);
    if (selectedCompany) companyCell.setValue(selectedCompany);
  } else {
    companyCell.clearDataValidations().setValue('（事業所未設定）');
  }
  applyInputStyle_(companyCell);

  // C7: 会計年度ドロップダウン（選択中の事業所の会計年度リスト）
  // まず常にリセット（古いバリデーションが残らないようにする）
  const fyCell = sheet.getRange(HOME_FY_ROW, HOME_INPUT_COL);
  fyCell.clearDataValidations().setValue('（事業所を選択してください）');
  applyInputStyle_(fyCell);

  if (selectedCompany) {
    const companyRow = data.findIndex((r, i) => i > 0 && String(r[1] || r[0]) === selectedCompany);
    if (companyRow > 0) {
      const companyId = data[companyRow][0];
      try {
        const fyList = fetchFiscalYears_(companyId).map(y => y.label);
        if (fyList.length > 0) {
          const fyRule = SpreadsheetApp.newDataValidation()
            .requireValueInList(fyList, true).setAllowInvalid(false).build();
          fyCell.setDataValidation(fyRule);
          fyCell.setValue(selectedFyLabel && fyList.includes(selectedFyLabel) ? selectedFyLabel : fyList[0]);
        } else {
          fyCell.clearDataValidations().setValue('（会計年度なし）');
        }
        applyInputStyle_(fyCell);
      } catch (err) {
        Logger.log('refreshHomeDropdowns_ 会計年度取得失敗: ' + err.message);
        fyCell.clearDataValidations().setValue('（取得失敗）');
        applyInputStyle_(fyCell);
      }
    }
  }

  // F6: 事業所ステータス
  sheet.getRange(HOME_COMPANY_ROW, HOME_STATUS_COL)
    .setValue(selectedCompany ? '✅ 選択中' : '⚠️ 未選択')
    .setFontColor(selectedCompany ? '#137333' : '#b06000')
    .setFontSize(10).setFontFamily('メイリオ').setVerticalAlignment('middle');

  // F7: 対象期間
  sheet.getRange(HOME_FY_ROW, HOME_STATUS_COL)
    .setValue(selectedPeriod)
    .setFontColor('#444444').setFontSize(10)
    .setFontFamily('メイリオ').setVerticalAlignment('middle');
}

// ホームシートの事業所ドロップダウン変更時 → ⚙️設定 シートに反映
function homeCompanyChanged_(sheet, companyName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settingSheet = ss.getSheetByName(SETTING_SHEET);
  if (!settingSheet) return;

  const data = settingSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const name = String(data[i][1] || data[i][0]);
    settingSheet.getRange(i + 1, 3).setValue(name === companyName);
  }
  // 会計年度ドロップダウンを更新
  refreshHomeDropdowns_(sheet);
}

// ホームシートの会計年度ドロップダウン変更時 → ⚙️設定 シートに反映
function homeFiscalYearChanged_(sheet, fyLabel) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const settingSheet = ss.getSheetByName(SETTING_SHEET);
  if (!settingSheet) return;

  const data = settingSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (!data[i][2]) continue; // checked でない行はスキップ
    const companyId = data[i][0];
    if (!companyId) continue;
    try {
      const matched = fetchFiscalYears_(companyId).find(y => y.label === fyLabel);
      if (matched) {
        settingSheet.getRange(i + 1, 4).setValue(fyLabel);
        settingSheet.getRange(i + 1, 5).setValue(matched.startDate);
        settingSheet.getRange(i + 1, 6).setValue(matched.endDate);
      }
    } catch (err) { Logger.log('homeFiscalYearChanged_ 失敗: ' + err.message); }
    break;
  }
  // F7 期間テキスト更新
  refreshHomeDropdowns_(sheet);
}

// 接続ステータスバー（行7）を更新する
function refreshHomeStatus_() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(HOME_SHEET);
  if (!sheet) return;

  let statusText, statusBg, statusFg;
  if (!isAuthorized()) {
    statusText = '⚠️ 未接続  ―  右の「🔗 接続する」を実行してください';
    statusBg   = '#FFF3CD';
    statusFg   = '#7A5500';
  } else {
    try {
      const { companies } = getSelectedCompanies_();
      if (companies.length > 0) {
        const co = companies[0];
        statusText = '✅ freee 接続中  ｜  🏢 ' + co.companyName + '  ｜  📅 ' + co.startDate + ' 〜 ' + co.endDate;
        statusBg   = '#D4EDDA';
        statusFg   = '#155724';
      } else {
        statusText = '✅ freee 接続中  ｜  ⚠️ 事業所が未選択  ―  「🏢 設定する」を実行してください';
        statusBg   = '#FFF3CD';
        statusFg   = '#7A5500';
      }
    } catch (_) {
      statusText = '✅ freee 接続中  ｜  ⚠️ 設定シートなし  ―  「🏢 設定する」を実行してください';
      statusBg   = '#FFF3CD';
      statusFg   = '#7A5500';
    }
  }

  // ①行（row5）の F列（HOME_STATUS_COL）に認証ステータスを書く
  sheet.getRange(5, HOME_STATUS_COL)
    .setValue(statusText)
    .setBackground(statusBg).setFontColor(statusFg)
    .setFontSize(9).setFontWeight('bold').setFontFamily('メイリオ')
    .setHorizontalAlignment('left').setVerticalAlignment('middle')
    .setWrap(false);
}

// HOME_BUTTONS の fn は関数参照になったため、ディスパッチは直接呼び出しで足りる。

// ============================================================
// ── メニュー ─────────────────────────────────────────────────
// ============================================================

function onOpen() {
  const ss   = SpreadsheetApp.getActiveSpreadsheet();
  const home = ss.getSheetByName(HOME_SHEET);
  if (home) {
    refreshHomeStatus_();
    ss.setActiveSheet(home);
  }
}


// (旧トリガー onOpenWithSidebar のクリーンアップ関数は使用済みのため削除)

// ============================================================
// ── 認証モジュール ────────────────────────────────────────────
// ============================================================

// ── トークン保存先：ユーザープロパティ（担当者ごとに独立）────────
function getScriptProps_() { return PropertiesService.getScriptProperties(); }
function getUserProps_()   { return PropertiesService.getUserProperties(); }

function isAuthorized() { return !!getAccessToken(); }

// ── 認証ダイアログを表示（freee_connect.html） ────────────────────
function connectFreee() {
  showAuthSidebar();
}

function showAuthSidebar() {
  const html = HtmlService.createHtmlOutputFromFile('freee_connect')
    .setWidth(360).setHeight(420);
  SpreadsheetApp.getUi().showModalDialog(html, '🔐 freee 認証');
}

// ── 認証URL生成（HTML側で window.open する） ──────────────────────
function getAuthUrl() {
  const clientId = getScriptProps_().getProperty('FREEE_CLIENT_ID');
  if (!clientId) throw new Error('FREEE_CLIENT_ID がスクリプトプロパティに設定されていません。');
  const params = [
    'client_id='    + encodeURIComponent(clientId),
    'redirect_uri=' + encodeURIComponent(APP.REDIRECT_URI),
    'response_type=code',
    'scope='        + encodeURIComponent('accounting invoice'),
  ].join('&');
  return APP.AUTH_URL + '?' + params;
}

// ── 認可コードでトークン取得（HTML から呼ばれる） ─────────────────
function authorizeFreeeWithCode(code) {
  if (!code || code.trim() === '') {
    SpreadsheetApp.getUi().alert('認可コードが入力されていません。');
    return false;
  }
  const clientId     = getScriptProps_().getProperty('FREEE_CLIENT_ID');
  const clientSecret = getScriptProps_().getProperty('FREEE_CLIENT_SECRET');
  const res = UrlFetchApp.fetch(APP.TOKEN_URL, {
    method: 'post',
    payload: {
      grant_type:    'authorization_code',
      client_id:     clientId,
      client_secret: clientSecret,
      code:          code.trim(),
      redirect_uri:  APP.REDIRECT_URI,
    },
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) {
    SpreadsheetApp.getUi().alert('トークン取得失敗: ' + res.getContentText());
    return false;
  }
  saveTokens_(JSON.parse(res.getContentText()));
  return true;
}

// ── アクセストークン取得（期限切れ時自動リフレッシュ） ────────────
function getAccessToken() {
  const props     = getUserProps_();
  const token     = props.getProperty('ACCESS_TOKEN');
  const expiresAt = parseInt(props.getProperty('TOKEN_EXPIRES_AT') || '0');
  if (!token) return null;
  if (expiresAt > 0 && Date.now() > expiresAt - 300000) return refreshToken_();
  return token;
}

function refreshToken_() {
  const clientId     = getScriptProps_().getProperty('FREEE_CLIENT_ID');
  const clientSecret = getScriptProps_().getProperty('FREEE_CLIENT_SECRET');
  const refreshToken = getUserProps_().getProperty('REFRESH_TOKEN');
  if (!refreshToken) return null;
  const res = UrlFetchApp.fetch(APP.TOKEN_URL, {
    method: 'post',
    payload: {
      grant_type:    'refresh_token',
      client_id:     clientId,
      client_secret: clientSecret,
      refresh_token: refreshToken,
    },
    muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) return null;
  const tokens = JSON.parse(res.getContentText());
  saveTokens_(tokens);
  return tokens.access_token;
}

function saveTokens_(tokens) {
  const props = getUserProps_();
  props.setProperty('ACCESS_TOKEN',     tokens.access_token);
  props.setProperty('REFRESH_TOKEN',    tokens.refresh_token || '');
  props.setProperty('TOKEN_EXPIRES_AT', String(Date.now() + tokens.expires_in * 1000));
}

// ── 認証リセット ───────────────────────────────────────────────────
function resetAuth() {
  const ui = SpreadsheetApp.getUi();
  if (ui.alert('freee との接続を解除しますか？', '', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;
  resetAuthSilent();
  ui.alert('🔓 接続を解除しました。');
}

function resetAuthSilent() {
  const props = getUserProps_();
  props.deleteProperty('ACCESS_TOKEN');
  props.deleteProperty('REFRESH_TOKEN');
  props.deleteProperty('TOKEN_EXPIRES_AT');
}

// ── 認証後にシートのステータスセルを更新（HTML から呼ばれる） ──────
function refreshAuthStatusCell() {
  refreshHomeStatus_();
}

// ============================================================
// ── デバッグ ──────────────────────────────────────────────────
// ============================================================

function debugTrialApi() {
  const ui = SpreadsheetApp.getUi();
  if (!isAuthorized()) { ui.alert('未接続です。「① freee に接続する」を実行してください。'); return; }

  let co;
  try {
    const { companies } = getSelectedCompanies_();
    if (!companies.length) { ui.alert('対象事業所が選択されていません。'); return; }
    co = companies[0];
  } catch (e) { ui.alert('設定シートの読み込みエラー: ' + e.message); return; }

  const token = getAccessToken();
  const qs    = 'company_id=' + co.companyId + '&start_date=' + co.startDate + '&end_date=' + co.endDate + '&account_item_display_type=account_item';

  function callApi(endpoint) {
    const url = 'https://api.freee.co.jp/api/1/reports/' + endpoint + '?' + qs;
    try {
      const res  = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
      const code = res.getResponseCode();
      const body = res.getContentText();
      let count  = '（不明）';
      try { const j = JSON.parse(body); const b = j[endpoint]?.balances; count = Array.isArray(b) ? b.length + '件' : 'balancesなし'; } catch (_) {}
      return '  HTTP ' + code + ' / balances: ' + count + '\n  ' + body.substring(0, 300);
    } catch (e) { return '  リクエスト失敗: ' + e.message; }
  }

  ui.alert('API 診断結果', [
    '【事業所情報】', '  名前: ' + co.companyName, '  company_id: ' + co.companyId,
    '  startDate: ' + co.startDate, '  endDate: ' + co.endDate,
    '', '【BS（trial_bs）】', callApi('trial_bs'), '', '【PL（trial_pl）】', callApi('trial_pl'),
  ].join('\n'), ui.ButtonSet.OK);
}

function debugPartnerApi() {
  const ui = SpreadsheetApp.getUi();
  if (!isAuthorized()) { ui.alert('未接続です。'); return; }
  let co;
  try { const { companies } = getSelectedCompanies_(); if (!companies.length) { ui.alert('対象事業所を選択してください。'); return; } co = companies[0]; }
  catch (e) { ui.alert(e.message); return; }

  const token    = getAccessToken();
  const url      = 'https://api.freee.co.jp/api/1/reports/trial_bs?company_id=' + co.companyId +
                   '&start_date=' + co.startDate + '&end_date=' + co.endDate +
                   '&account_item_display_type=account_item&breakdown_display_type=partner';
  const res      = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
  const code     = res.getResponseCode();
  const body     = res.getContentText();
  if (code !== 200) { ui.alert('HTTP ' + code + '\n' + body.substring(0, 500)); return; }

  const balances  = JSON.parse(body).trial_bs?.balances ?? [];
  const withItems = balances.filter(b => (b.items ?? b.partners ?? []).length > 0).slice(0, 3);
  let msg = 'HTTP 200 / balances: ' + balances.length + '件\nitems付き科目: ' + withItems.length + '件\n\n';
  if (withItems.length === 0) {
    balances.slice(0, 3).forEach((b, i) => { msg += '[' + i + '] keys: ' + Object.keys(b).join(', ') + '\n    closing_balance: ' + b.closing_balance + '\n'; });
  } else {
    withItems.forEach((b, i) => {
      const sub = (b.items ?? b.partners ?? [])[0];
      msg += '[' + i + '] ' + b.account_item_name + '\n    sub件数: ' + (b.items ?? b.partners ?? []).length + '\n    sub[0]: ' + JSON.stringify(sub).substring(0, 120) + '\n';
    });
  }
  ui.alert('取引先明細テスト（' + co.companyName + '）', msg, ui.ButtonSet.OK);
}

// ============================================================
// ── freee API 共通 ────────────────────────────────────────────
// ============================================================

// クエリ文字列を構築する（apiGet / apiGetMulti_ 共用）
function buildQueryString_(params) {
  const qsParts = [];
  for (const [k, v] of Object.entries(params || {})) {
    if (v === null || v === undefined || v === '') continue;
    if (Array.isArray(v)) v.forEach(item => qsParts.push(encodeURIComponent(k) + '[]=' + encodeURIComponent(item)));
    else qsParts.push(encodeURIComponent(k) + '=' + encodeURIComponent(v));
  }
  return qsParts.length ? '?' + qsParts.join('&') : '';
}

function apiGet(endpoint, params) {
  const token = getAccessToken();
  if (!token) throw new Error('未認証です。「① freee に接続する」を実行してください。');

  const url = APP.API_BASE + endpoint + buildQueryString_(params);
  Logger.log('[API] GET ' + url);

  // 429 レート制限対策: 最大3回リトライ（待機 2s → 5s → 10s）
  const WAIT_MS = [2000, 5000, 10000];
  for (let attempt = 0; attempt <= WAIT_MS.length; attempt++) {
    const res  = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + token }, muteHttpExceptions: true });
    const code = res.getResponseCode();
    const body = res.getContentText();
    Logger.log('[API] ' + code + ' (試行' + (attempt + 1) + ') → ' + body.substring(0, 300));

    if (code === 429 && attempt < WAIT_MS.length) {
      Logger.log('[API] 429 レート制限: ' + WAIT_MS[attempt] + 'ms 後にリトライ');
      Utilities.sleep(WAIT_MS[attempt]);
      continue;
    }
    if (code === 401) throw new Error('認証エラー。「認証を解除する」→「① freee に接続する」を実行してください。');
    if (code === 403) throw new Error('権限エラー。freee のアクセス権を確認してください。');
    if (code === 404) throw new Error('404: ' + endpoint + ' → ' + body.substring(0, 200));
    if (code !== 200) throw new Error('APIエラー ' + code + ': ' + body.substring(0, 200));
    return JSON.parse(body);
  }
  throw new Error('APIエラー 429: レート制限が続いています。しばらく待ってから再試行してください。');
}

/**
 * 複数のGETリクエストを UrlFetchApp.fetchAll で並列実行する。
 * 429リトライは全体単位（一部失敗時に全部リトライ）。
 * 個別エラーは個別に throw せず、null を返す（呼び出し側でnullチェック）。
 *
 * @param {Array<{endpoint:string, params:Object, key?:string}>} requests
 * @return {Object<string, any>} key（指定なければendpoint+index）→ JSONパース結果 or null
 */
function apiGetMulti_(requests) {
  const token = getAccessToken();
  if (!token) throw new Error('未認証です。「① freee に接続する」を実行してください。');

  const fetchRequests = requests.map(r => ({
    url: APP.API_BASE + r.endpoint + buildQueryString_(r.params),
    method: 'get',
    headers: { Authorization: 'Bearer ' + token },
    muteHttpExceptions: true,
  }));
  fetchRequests.forEach((r, i) => Logger.log('[API multi #' + i + '] GET ' + r.url));

  const WAIT_MS = [2000, 5000, 10000];
  let responses;
  for (let attempt = 0; attempt <= WAIT_MS.length; attempt++) {
    responses = UrlFetchApp.fetchAll(fetchRequests);
    const has429 = responses.some(res => res.getResponseCode() === 429);
    if (!has429) break;
    if (attempt < WAIT_MS.length) {
      Logger.log('[API multi] 429あり: ' + WAIT_MS[attempt] + 'ms 後にリトライ');
      Utilities.sleep(WAIT_MS[attempt]);
    }
  }

  const result = {};
  responses.forEach((res, i) => {
    const r    = requests[i];
    const key  = r.key || (r.endpoint + '#' + i);
    const code = res.getResponseCode();
    const body = res.getContentText();
    if (code === 200) {
      try { result[key] = JSON.parse(body); }
      catch (e) { Logger.log('[API multi] JSONパース失敗 [' + key + ']: ' + e.message); result[key] = null; }
    } else {
      Logger.log('[API multi] HTTP ' + code + ' [' + key + ']: ' + body.substring(0, 200));
      result[key] = null;
    }
  });
  return result;
}

// ============================================================
// ── 設定シート（事業所・会計年度の選択）────────────────────────
// ============================================================
// 列構成:
//   A: 事業所ID  B: 事業所名  C: 対象（チェックボックス）
//   D: 会計年度（ドロップダウン）  E: 開始日  F: 終了日
//   G: 最終実行日時

function setupCompanyList() {
  if (!isAuthorized()) { SpreadsheetApp.getUi().alert('⚠ まず「① freee に接続する」を実行してください。'); return; }

  const ss  = SpreadsheetApp.getActiveSpreadsheet();
  ss.toast('freee から事業所一覧を取得中...', '処理中', 30);
  const data      = apiGet('/api/1/companies');
  const companies = data.companies ?? [];
  if (companies.length === 0) { SpreadsheetApp.getUi().alert('利用可能な事業所が見つかりませんでした。'); return; }

  ss.toast('設定シートを更新中...', '処理中', 30);
  let sheet = ss.getSheetByName(SETTING_SHEET);

  // 再実行時に既存の選択状態・会計年度を事業所IDをキーに退避する
  const existing = {};
  if (sheet && sheet.getLastRow() >= 2) {
    sheet.getRange(2, 1, sheet.getLastRow() - 1, 7).getValues().forEach(r => {
      if (r[0]) existing[String(r[0])] = { checked: r[2], fyLabel: r[3], startDate: r[4], endDate: r[5] };
    });
  }

  if (!sheet) { sheet = ss.insertSheet(SETTING_SHEET, 0); }
  else {
    sheet.clearContents();
    sheet.clearConditionalFormatRules();
    sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).clearDataValidations();
  }

  const headers = ['事業所ID', '事業所名', '対象', '会計年度', '開始日', '終了日', '最終実行日時'];
  sheet.getRange(1, 1, 1, headers.length)
    .setValues([headers]).setBackground('#0D3B66').setFontColor('#ffffff').setFontWeight('bold')
    .setFontFamily('メイリオ').setFontSize(10).setVerticalAlignment('middle');
  sheet.setRowHeight(1, 24);
  sheet.setFrozenRows(1);

  // 全事業所をAPI1回で取得し、事業所ごとのAPI呼び出しは行わない
  // 会計年度はホームシートのドロップダウン選択時に取得する
  const rows = companies.map(c => {
    const prev  = existing[String(c.id)] || {};
    return [
      c.id,
      c.display_name ?? c.name,
      prev.checked   || false,
      prev.fyLabel   || '',
      prev.startDate || '',
      prev.endDate   || '',
      '',
    ];
  });
  sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
  rows.forEach((_, i) => {
    sheet.getRange(i + 2, 3).insertCheckboxes();
    sheet.setRowHeight(i + 2, 22);
  });

  sheet.autoResizeColumns(1, headers.length);
  sheet.setColumnWidth(2, 200);
  setupOnEditTrigger_();

  // ホームシートのドロップダウンを最新状態に更新
  refreshHomeDropdowns_();

  SpreadsheetApp.getUi().alert(
    '✅ ' + companies.length + '件の事業所を設定シートに取得しました。\n\n' +
    '【次の手順】\n' +
    '  ① ホームシートの「事業所」ドロップダウンで対象を選ぶ\n' +
    '  ② 「会計年度」ドロップダウンで対象期を選ぶ\n' +
    '     （設定シートの開始日・終了日が自動更新されます）\n\n' +
    '設定完了後、「📊 更新する」でBS・PL・CR（取引先別＋前期比較）シートを生成できます。'
  );
}

// 会計年度キャッシュ TTL（秒）。会計年度はほぼ変動しないため長めに保持。
const FISCAL_YEARS_CACHE_TTL = 600; // 10分

function fetchFiscalYears_(companyId) {
  const cacheKey = 'fy_' + companyId;
  const cache    = CacheService.getUserCache();
  try {
    const cached = cache.get(cacheKey);
    if (cached) {
      try { return JSON.parse(cached); }
      catch (_) { cache.remove(cacheKey); }
    }
  } catch (_) { /* CacheService失敗時は無視 */ }

  try {
    const data  = apiGet('/api/1/companies/' + companyId);
    const years = data.company?.fiscal_years ?? [];
    const result = years
      .filter(y => y.start_date && y.end_date)
      .sort((a, b) => b.start_date.localeCompare(a.start_date))
      .map(y => ({ label: y.start_date.substring(0, 4), startDate: y.start_date, endDate: y.end_date }));
    try { cache.put(cacheKey, JSON.stringify(result), FISCAL_YEARS_CACHE_TTL); }
    catch (_) { /* キャッシュ書き込み失敗は無視 */ }
    return result;
  } catch (e) { Logger.log('⚠️ 会計年度取得失敗 [' + companyId + ']: ' + e.message); return []; }
}

/** 会計年度キャッシュを明示的にクリア（事業所一覧再取得時などに使用） */
function clearFiscalYearsCache_(companyId) {
  try {
    if (companyId) CacheService.getUserCache().remove('fy_' + companyId);
    // 全社一括クリアはCacheServiceに該当APIなし。個別キーで管理。
  } catch (_) { /* 無視 */ }
}

// 会計年度ドロップダウン変更・ホームシートボタンを処理するトリガー関数
function onEditJDL(e) {
  const sheet = e.range.getSheet();

  // ── ホームシート ─────────────────────────────────────────────
  if (sheet.getName() === HOME_SHEET) {
    const col = e.range.getColumn();
    const row = e.range.getRow();

    // C列: 事業所・会計年度ドロップダウン変更
    if (col === HOME_INPUT_COL) {
      if (row === HOME_COMPANY_ROW && e.value) {
        homeCompanyChanged_(sheet, String(e.value));
      } else if (row === HOME_FY_ROW && e.value) {
        homeFiscalYearChanged_(sheet, String(e.value));
      }
      return;
    }

    // E列: チェックボックスボタン（カスタム値 'EXEC' になったら実行）
    if (col === HOME_CB_COL && e.value === BTN_EXEC) {
      const btn = HOME_BUTTONS.find(b => b.row === row);
      if (btn) {
        e.range.setValue('□');  // すぐリセット

        const BS       = SpreadsheetApp.BorderStyle.SOLID;
        const lblCell  = sheet.getRange(btn.row, BTN_LBL_COL);
        const cbCell2  = sheet.getRange(btn.row, HOME_CB_COL);

        // ── 実行中スタイル（オレンジ） ──
        const applyBtnStyle = (labelColor, labelBorder, cbColor) => {
          lblCell.setBackground(labelColor).setFontColor('#ffffff')
            .setBorder(true, true, true, false, false, false, labelBorder, BS);
          cbCell2.setBackground(cbColor).setFontColor('#ffffff')
            .setBorder(true, false, true, true, false, false, labelBorder, BS);
        };

        applyBtnStyle('#FB8C00', '#E65100', '#E65100');          // オレンジ（実行中）
        setHomeStatus_(sheet, btn.row, '⏳ 実行中...', 'info');
        SpreadsheetApp.flush();

        try {
          if (typeof btn.fn !== 'function') throw new Error('未定義のボタン関数');
          btn.fn();
          applyBtnStyle(btn.color, btn.border, btn.border);      // 元の色に戻す
          setHomeStatus_(sheet, btn.row, '✅ 完了', 'ok');
        } catch (err) {
          applyBtnStyle(btn.color, btn.border, btn.border);      // 元の色に戻す
          setHomeStatus_(sheet, btn.row, '❌ ' + err.message, 'error');
        }
        refreshHomeStatus_();
      }
    }
    return;
  }

  if (sheet.getName() !== SETTING_SHEET) return;
  const col = e.range.getColumn();
  const row = e.range.getRow();

  // C列：チェックボックスをラジオボタン的に動作させる（1社のみ選択可）
  if (col === 3 && row >= 2 && e.range.getValue() === true) {
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const range  = sheet.getRange(2, 3, lastRow - 1, 1);
      const values = range.getValues().map((_, i) => [i + 2 === row]);
      range.setValues(values);
    }
    return;
  }

  // D列：会計年度ドロップダウン変更時に開始日・終了日を自動更新
  if (col !== 4 || row < 2) return;
  const selectedLabel = String(e.range.getValue()).trim();
  const companyId     = sheet.getRange(row, 1).getValue();
  if (!companyId || !selectedLabel) return;
  try {
    const matched = fetchFiscalYears_(companyId).find(y => y.label === selectedLabel);
    if (matched) {
      sheet.getRange(row, 5).setValue(matched.startDate);
      sheet.getRange(row, 6).setValue(matched.endDate);
    }
  } catch (err) { Logger.log('⚠️ 日付自動更新失敗: ' + err.message); }
}

function setupOnEditTrigger_() {
  // 既存の onEditJDL を一度削除して再作成（重複登録を防止）
  ScriptApp.getProjectTriggers().forEach(t => {
    if (t.getHandlerFunction() === 'onEditJDL') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onEditJDL').forSpreadsheet(SpreadsheetApp.getActive()).onEdit().create();
}

function getSelectedCompanies_() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SETTING_SHEET);
  if (!sheet) throw new Error('設定シートが見つかりません。\n「③ 事業所・会計年度を設定」を先に実行してください。');

  const fmt = d => { if (!d) return ''; if (typeof d === 'string') return d; return Utilities.formatDate(new Date(d), 'Asia/Tokyo', 'yyyy-MM-dd'); };

  const selected = [];
  const data     = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const [companyId, companyName, checked, fiscalYearLabel, startDate, endDate] = data[i];
    if (!checked || !companyId) continue;
    selected.push({
      companyId, companyName: companyName || String(companyId),
      fiscalYear: parseInt(String(fiscalYearLabel).substring(0, 4)),
      startDate: fmt(startDate), endDate: fmt(endDate),
      row: i + 1,
    });
  }
  return { companies: selected, sheet };
}

// ============================================================
// ── freee 試算表データ取得 ────────────────────────────────────
// ============================================================

function fetchTrialBS_(co) {
  return apiGet('/api/1/reports/trial_bs', { company_id: co.companyId, start_date: co.startDate, end_date: co.endDate, account_item_display_type: 'account_item' }).trial_bs?.balances ?? [];
}

function fetchTrialPL_(co) {
  return apiGet('/api/1/reports/trial_pl', { company_id: co.companyId, start_date: co.startDate, end_date: co.endDate, account_item_display_type: 'account_item' }).trial_pl?.balances ?? [];
}

function fetchTrialBSWithPartner_(co) {
  try {
    return apiGet('/api/1/reports/trial_bs', { company_id: co.companyId, start_date: co.startDate, end_date: co.endDate, account_item_display_type: 'account_item', breakdown_display_type: 'partner' }).trial_bs?.balances ?? [];
  } catch (e) { Logger.log('⚠ BSパートナー取得フォールバック: ' + e.message); return fetchTrialBS_(co); }
}

function fetchTrialPLWithPartner_(co) {
  try {
    return apiGet('/api/1/reports/trial_pl', { company_id: co.companyId, start_date: co.startDate, end_date: co.endDate, account_item_display_type: 'account_item', breakdown_display_type: 'partner' }).trial_pl?.balances ?? [];
  } catch (e) { Logger.log('⚠ PLパートナー取得フォールバック: ' + e.message); return fetchTrialPL_(co); }
}

function fetchTrialCRWithPartner_(co) {
  // 製造原価科目がない事業所では freee がエラーを返す。
  // シート生成をスキップするために空配列を返す（正常系として扱う）
  try {
    return apiGet('/api/1/reports/trial_cr', { company_id: co.companyId, start_date: co.startDate, end_date: co.endDate, account_item_display_type: 'account_item', breakdown_display_type: 'partner' }).trial_cr?.balances ?? [];
  } catch (e) { Logger.log('ℹ CRデータなし: ' + e.message); return []; }
}

/**
 * 事業所に製造原価科目が登録されているかを /account_items で事前判定する。
 * 旧実装は trial_cr を叩いてエラーを catch する方式で、毎回400応答が発生していた。
 * /account_items の account_category（製造原価系: '材料費','労務費','製造経費' 等）で1件でも該当があれば true。
 * 失敗時は安全側に true を返して trial_cr 取得を試行させる。
 */
function companyHasCR_(companyId) {
  try {
    const data = apiGet('/api/1/account_items', { company_id: companyId });
    const items = data.account_items || [];
    // freeeの製造原価カテゴリ識別: account_category の prefix が 'mfg_' / 名前に 製造 を含む
    const CR_RE = /^(材料費|労務費|外注費|製造|当期製品|期首仕掛品|期末仕掛品|期首製品|期末製品)/;
    return items.some(it => {
      const cat = it.account_category || '';
      const name = it.name || '';
      return /mfg|cost_of_goods|cost_of_sales_mfg|^cost_/.test(cat) || CR_RE.test(name);
    });
  } catch (e) {
    Logger.log('⚠️ CR判定失敗（安全側でtrueを返す）: ' + e.message);
    return true;
  }
}

// 前期比較用：取引先明細なしで取得（比較シートには明細行不要）
function fetchTrialForComparison_(co, dates, type) {
  try {
    return apiGet('/api/1/reports/trial_' + type, { company_id: co.companyId, start_date: dates.startDate, end_date: dates.endDate, account_item_display_type: 'account_item' })['trial_' + type]?.balances ?? [];
  } catch (e) { Logger.log('⚠️ 前期' + type.toUpperCase() + '取得失敗: ' + e.message); return []; }
}

function parseTrialBalance_(balances) {
  const accounts = [];
  for (const item of balances) {
    if (!item.account_item_name) continue;
    const bal     = item.closing_balance || 0;
    // 取引先残高が0の明細は表示しない
    const details = (item.items ?? []).filter(s => (s.closing_balance || 0) !== 0).map(s => ({ name: s.name || '', ref: '', amt: s.closing_balance || 0 }));
    // freeeは残高ゼロの未使用科目も返すため、合計ゼロかつ明細ゼロの科目はスキップする
    if (bal === 0 && details.length === 0) continue;
    accounts.push({ name: item.account_item_name, amt: bal, details });
  }
  return accounts;
}


// ============================================================
// ── BS・PL シート書き出し ─────────────────────────────────────
// ============================================================

function writeTrialSheet_(ss, sheetName, accounts, title) {
  const existing = ss.getSheetByName(sheetName);
  if (existing) ss.deleteSheet(existing);
  const sheet = ss.insertSheet(sheetName, 0);

  sheet.getRange(1, 1, 1, 3).merge().setValue(title).setFontSize(13).setFontWeight('bold').setFontColor('#0D3B66').setBackground('#EBF3FB');
  sheet.getRange(2, 1, 1, 3).setValues([['勘定科目', '相手先 / 摘要', '期末残高']])
    .setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#1F4E79').setHorizontalAlignment('center');

  const rows = [], fmtInfo = [];
  let grandTotal = 0;
  for (const acct of accounts) {
    rows.push([acct.name, '', acct.amt]); fmtInfo.push({ type: 'acct' }); grandTotal += acct.amt;
    (acct.details || []).forEach(d => { rows.push(['', '　・' + d.name, d.amt]); fmtInfo.push({ type: 'detail' }); });
  }
  if (rows.length === 0) { sheet.getRange(3, 1).setValue('（データなし）').setFontColor('#999'); return; }
  rows.push(['合　計', '', grandTotal]); fmtInfo.push({ type: 'total' });

  sheet.getRange(3, 1, rows.length, 3).setValues(rows);
  const numFmt = '#,##0;[Red]-#,##0;"-"';
  for (let i = 0; i < rows.length; i++) {
    const r = i + 3; sheet.getRange(r, 3).setNumberFormat(numFmt);
    if      (fmtInfo[i].type === 'acct')   sheet.getRange(r, 1, 1, 3).setBackground('#D9E1F2').setFontWeight('bold');
    else if (fmtInfo[i].type === 'detail') sheet.getRange(r, 1, 1, 3).setBackground('#FFFFFF').setFontColor('#444444');
    else if (fmtInfo[i].type === 'total')  sheet.getRange(r, 1, 1, 3).setBackground('#BDD7EE').setFontWeight('bold').setFontSize(11).setBorder(true, null, true, null, null, null, '#1F4E79', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  }
  sheet.setColumnWidth(1, 200); sheet.setColumnWidth(2, 230); sheet.setColumnWidth(3, 130); sheet.setFrozenRows(2);
  sheet.getRange(2, 1, rows.length + 1, 3).setBorder(true, true, true, true, true, true, '#BBBBBB', SpreadsheetApp.BorderStyle.SOLID);
}

// ============================================================
// ── BS・PL・前期比較 4シート生成（メニューから直接実行） ───────
// ============================================================

function createPartnerReport() {
  const ui = SpreadsheetApp.getUi();
  if (!isAuthorized()) { ui.alert('⚠ まず「① freee に接続する」を実行してください。'); return; }

  let selected, settingSheet;
  try { ({ companies: selected, sheet: settingSheet } = getSelectedCompanies_()); }
  catch (e) { ui.alert(e.message); return; }
  if (selected.length === 0) { ui.alert('⚠ 対象事業所がありません。\n設定シートで1社チェックを入れてください。'); return; }

  const co = selected[0];
  if (ui.alert('BS・PL・CR シート生成（取引先別）', co.companyName + ' の取引先別試算表をこのファイルに書き出します。\n既存の同名シートは上書きされます。\n実行しますか？', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    const hasCR = companyHasCR_(co.companyId);

    ss.toast(co.companyName + ' — 取引先別データを並列取得中...', '処理中', 120);
    const commonCur = { company_id: co.companyId, start_date: co.startDate, end_date: co.endDate, account_item_display_type: 'account_item' };
    const reqs = [
      { endpoint: '/api/1/reports/trial_bs', params: { ...commonCur, breakdown_display_type: 'partner' }, key: 'bsP' },
      { endpoint: '/api/1/reports/trial_pl', params: { ...commonCur, breakdown_display_type: 'partner' }, key: 'plP' },
    ];
    if (hasCR) reqs.push({ endpoint: '/api/1/reports/trial_cr', params: { ...commonCur, breakdown_display_type: 'partner' }, key: 'crP' });
    const res = apiGetMulti_(reqs);

    ss.toast(co.companyName + ' — シート書き出し中...', '処理中', 120);
    const currPeriod = co.startDate + ' 〜 ' + co.endDate;
    writeBSPLDetailSheet_(ss, 'BS(取引先別)', res.bsP?.trial_bs?.balances ?? [], co.companyName + '　貸借対照表　'    + currPeriod);
    writeBSPLDetailSheet_(ss, 'PL(取引先別)', res.plP?.trial_pl?.balances ?? [], co.companyName + '　損益計算書　'    + currPeriod);
    if (hasCR && (res.crP?.trial_cr?.balances ?? []).length > 0) {
      writeBSPLDetailSheet_(ss, 'CR(取引先別)', res.crP.trial_cr.balances, co.companyName + '　製造原価計算書　' + currPeriod);
    } else {
      ['CR(取引先別)', 'CR(取引先)', 'CR'].forEach(name => { const old = ss.getSheetByName(name); if (old) ss.deleteSheet(old); });
    }

    ['BS', 'PL', 'BS(取引先)', 'PL(取引先)'].forEach(name => { const old = ss.getSheetByName(name); if (old) ss.deleteSheet(old); });
    setSheetOrder_(ss, ['BS(取引先別)', 'PL(取引先別)', 'CR(取引先別)', '前期比較BS', '前期比較PL', '前期比較CR', HOME_SHEET]);
    settingSheet.getRange(co.row, 7).setValue('取引先別 ' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'));
    ss.setActiveSheet(ss.getSheetByName('BS(取引先別)'));
    ui.alert('✅ BS・PL・CR（取引先別）シートを生成しました\n\n' + co.companyName);
  } catch (e) {
    ui.alert('❌ エラーが発生しました。\n' + e.message);
    Logger.log('❌ [' + co.companyName + '] ' + e.message);
  }
}

function createComparisonReport() {
  const ui = SpreadsheetApp.getUi();
  if (!isAuthorized()) { ui.alert('⚠ まず「① freee に接続する」を実行してください。'); return; }

  let selected, settingSheet;
  try { ({ companies: selected, sheet: settingSheet } = getSelectedCompanies_()); }
  catch (e) { ui.alert(e.message); return; }
  if (selected.length === 0) { ui.alert('⚠ 対象事業所がありません。\n設定シートで1社チェックを入れてください。'); return; }

  const co = selected[0];
  if (ui.alert('BS・PL・CR シート生成（前期比較）', co.companyName + ' の前期比較試算表をこのファイルに書き出します。\n既存の同名シートは上書きされます。\n実行しますか？', ui.ButtonSet.YES_NO) !== ui.Button.YES) return;

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  try {
    const prevDates = getPrevFiscalDates_(co);
    const hasCR = companyHasCR_(co.companyId);

    ss.toast(co.companyName + ' — 当期データを並列取得中... (1/2)', '処理中', 120);
    const commonCur = { company_id: co.companyId, start_date: co.startDate, end_date: co.endDate, account_item_display_type: 'account_item' };
    const reqs1 = [
      { endpoint: '/api/1/reports/trial_bs', params: commonCur, key: 'currBs' },
      { endpoint: '/api/1/reports/trial_pl', params: commonCur, key: 'currPl' },
    ];
    if (hasCR) reqs1.push({ endpoint: '/api/1/reports/trial_cr', params: commonCur, key: 'currCr' });
    const res1 = apiGetMulti_(reqs1);

    let prevBsBalances = [], prevPlBalances = [], prevCrBalances = [];
    if (prevDates) {
      ss.toast(co.companyName + ' — 前期データを並列取得中... (2/2)', '処理中', 120);
      const commonPrev = { company_id: co.companyId, start_date: prevDates.startDate, end_date: prevDates.endDate, account_item_display_type: 'account_item' };
      const reqs2 = [
        { endpoint: '/api/1/reports/trial_bs', params: commonPrev, key: 'prevBs' },
        { endpoint: '/api/1/reports/trial_pl', params: commonPrev, key: 'prevPl' },
      ];
      if (hasCR) reqs2.push({ endpoint: '/api/1/reports/trial_cr', params: commonPrev, key: 'prevCr' });
      const res2 = apiGetMulti_(reqs2);
      prevBsBalances = res2.prevBs?.trial_bs?.balances ?? [];
      prevPlBalances = res2.prevPl?.trial_pl?.balances ?? [];
      prevCrBalances = hasCR ? (res2.prevCr?.trial_cr?.balances ?? []) : [];
    }

    ss.toast(co.companyName + ' — シート書き出し中...', '処理中', 120);
    const currPeriod = co.startDate + ' 〜 ' + co.endDate;
    const prevPeriod = prevDates ? prevDates.startDate + ' 〜 ' + prevDates.endDate : '前期データなし';
    const currBsComp = res1.currBs?.trial_bs?.balances ?? [];
    const currPlComp = res1.currPl?.trial_pl?.balances ?? [];
    const currCrComp = hasCR ? (res1.currCr?.trial_cr?.balances ?? []) : [];
    writeComparisonSheet_(ss, '前期比較BS', currBsComp, prevBsBalances, co.companyName + '　貸借対照表　前期比較',       currPeriod, prevPeriod);
    writeComparisonSheet_(ss, '前期比較PL', currPlComp, prevPlBalances, co.companyName + '　損益計算書　前期比較',       currPeriod, prevPeriod);
    if (hasCR && currCrComp.length > 0) {
      writeComparisonSheet_(ss, '前期比較CR', currCrComp, prevCrBalances, co.companyName + '　製造原価計算書　前期比較', currPeriod, prevPeriod);
    } else {
      const old = ss.getSheetByName('前期比較CR'); if (old) ss.deleteSheet(old);
    }

    setSheetOrder_(ss, ['BS(取引先別)', 'PL(取引先別)', 'CR(取引先別)', '前期比較BS', '前期比較PL', '前期比較CR', HOME_SHEET]);
    settingSheet.getRange(co.row, 7).setValue('前期比 ' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'));
    ss.setActiveSheet(ss.getSheetByName('前期比較BS'));
    ui.alert('✅ BS・PL・CR（前期比較）シートを生成しました\n\n' + co.companyName);
  } catch (e) {
    ui.alert('❌ エラーが発生しました。\n' + e.message);
    Logger.log('❌ [' + co.companyName + '] ' + e.message);
  }
}

// ============================================================
// ── 前期日付取得 ──────────────────────────────────────────────
// ============================================================

// 前期日付を fiscal_years から取得する。前期データが存在しない場合は null。
//   旧実装は「年だけ-1」で推定するフォールバックを持っていたが、
//   会計年度の途中変更や 2/29 を含む期間で破綻するため廃止。
//   呼び出し側は null チェックして「前期データなし」と扱うこと。
function getPrevFiscalDates_(co) {
  try {
    const years   = fetchFiscalYears_(co.companyId);
    const currIdx = years.findIndex(y => y.startDate === co.startDate);
    if (currIdx >= 0 && currIdx + 1 < years.length) {
      return { startDate: years[currIdx + 1].startDate, endDate: years[currIdx + 1].endDate };
    }
    Logger.log('ℹ 前期データなし (fiscal_years に該当期なし): ' + co.companyName);
    return null;
  } catch (e) { Logger.log('⚠️ 前期日付取得失敗: ' + e.message); return null; }
}

// ============================================================
// ── BS / PL 詳細シート書き出し ────────────────────────────────
// ============================================================

function getItemDisplayName_(item) { return item.account_item_name || item.account_category_name || item.name || null; }
function getItemRowType_(item)     { if (item.account_item_name) return 'item'; if (item.account_category_name) return 'category'; return 'subtotal'; }

// freee APIの並び順を維持したままカテゴリ単位でグルーピングする。
// 小計行など account_category_name がない行は '__' + 表示名を仮キーとして扱い
// 順序を保持する。
function groupByCategory_(balances) {
  const groups = {}, catOrder = [];
  for (const item of balances) {
    const name = getItemDisplayName_(item);
    if (!name) continue;
    const catKey = item.account_category_name || ('__' + name);
    if (!groups[catKey]) { groups[catKey] = []; catOrder.push(catKey); }
    groups[catKey].push({ name, rowType: getItemRowType_(item) });
  }
  return { groups, catOrder };
}

function writeBSPLDetailSheet_(ss, sheetName, balances, title, companyId, reportType) {
  const existing = ss.getSheetByName(sheetName);
  if (existing) ss.deleteSheet(existing);
  const sheet = ss.insertSheet(sheetName);

  const C = {
    CAT_BG: '#1F4E79', CAT_FG: '#FFFFFF', ACCT_BG: '#D9E1F2', ACCT_FG: '#1F4E79',
    PART_FG: '#555555', SUB_BG: '#BDD7EE', SUB_FG: '#0D3B66', HDR_BG: '#2E75B6', HDR_FG: '#FFFFFF',
    TTL_BG: '#EBF3FB', TTL_FG: '#0D3B66',
  };

  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm 更新');

  // タイトル行：A1:B1 = タイトル、C1 = 更新日時
  const titleRange = sheet.getRange(1, 1, 1, 2).merge();
  titleRange.setValue(title).setFontSize(12).setFontWeight('bold').setFontColor(C.TTL_FG).setBackground(C.TTL_BG);
  sheet.getRange(1, 3).setValue(now)
    .setFontSize(9).setFontColor('#888888').setBackground(C.TTL_BG)
    .setHorizontalAlignment('right').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 28);
  sheet.getRange(2, 1, 1, 3).setValues([['勘定科目', '相手先', '残高']])
    .setFontWeight('bold').setFontColor(C.HDR_FG).setBackground(C.HDR_BG).setHorizontalAlignment('center');
  sheet.setRowHeight(2, 22);

  const rows = [], rowTypes = [];
  for (const item of balances) {
    const displayName = getItemDisplayName_(item);
    if (!displayName) continue;
    const bal     = item.closing_balance || 0;
    const rowType = getItemRowType_(item);
    if (rowType === 'item') {
      // freee APIバージョンによりレスポンスキー名が items / partners / sub_items と異なる
      const partners = (item.items ?? item.partners ?? item.sub_items ?? []).filter(p => (p.closing_balance ?? p.amount ?? 0) !== 0);
      if (bal === 0 && partners.length === 0) continue;
      rows.push([displayName, '', bal]); rowTypes.push('acct');
      partners.forEach(p => { rows.push(['', '　└ ' + (p.name ?? p.partner_name ?? p.display_name ?? ''), p.closing_balance ?? p.amount ?? 0]); rowTypes.push('partner'); });
    } else { rows.push([displayName, '', bal]); rowTypes.push(rowType); }
  }

  if (rows.length === 0) { sheet.getRange(3, 1).setValue('（データなし）').setFontColor('#999'); return; }

  const numFmt = '#,##0;[Red]-#,##0;"-"';
  // データ行：リンクはタイトルセルのHYPERLINKに集約。全列まとめて setValues で書き込む
  sheet.getRange(3, 1, rows.length, 3).setValues(rows);

  for (let i = 0; i < rows.length; i++) {
    const r = i + 3, rt = rowTypes[i];
    sheet.getRange(r, 3).setNumberFormat(numFmt).setHorizontalAlignment('right');
    if      (rt === 'category') { sheet.getRange(r, 1, 1, 3).setBackground(C.CAT_BG).setFontColor(C.CAT_FG).setFontWeight('bold'); sheet.setRowHeight(r, 20); }
    else if (rt === 'acct')     { sheet.getRange(r, 1, 1, 3).setBackground(C.ACCT_BG).setFontColor(C.ACCT_FG).setFontWeight('bold'); sheet.setRowHeight(r, 20); }
    else if (rt === 'partner')  { sheet.getRange(r, 1, 1, 3).setFontColor(C.PART_FG); sheet.setRowHeight(r, 18); }
    else if (rt === 'subtotal') { sheet.getRange(r, 1, 1, 3).setBackground(C.SUB_BG).setFontColor(C.SUB_FG).setFontWeight('bold').setBorder(true, null, true, null, null, null, '#1F4E79', SpreadsheetApp.BorderStyle.SOLID_MEDIUM); sheet.setRowHeight(r, 22); }
  }
  sheet.setColumnWidth(1, 220); sheet.setColumnWidth(2, 220); sheet.setColumnWidth(3, 130); sheet.setFrozenRows(2);
  sheet.getRange(2, 1, rows.length + 1, 3).setBorder(true, true, true, true, true, true, '#BBBBBB', SpreadsheetApp.BorderStyle.SOLID);

  // 取引先行（partner）をグループ化してデフォルト折りたたみにする
  applyPartnerRowGroups_(sheet, rowTypes, 3);
}

// 取引先行（rowType === 'partner'）を行グループで折りたたむ
//   dataStartRow: データ行の開始行番号（1始まり）
function applyPartnerRowGroups_(sheet, rowTypes, dataStartRow) {
  const requests = [];
  const sheetId  = sheet.getSheetId();

  let i = 0;
  while (i < rowTypes.length) {
    if (rowTypes[i] === 'partner') {
      const startIdx = i;
      while (i < rowTypes.length && rowTypes[i] === 'partner') i++;
      // Sheets API は 0-indexed かつ endIndex exclusive
      requests.push({
        addDimensionGroup: {
          range: {
            sheetId,
            dimension: 'ROWS',
            startIndex: startIdx + dataStartRow - 1,
            endIndex:   i       + dataStartRow - 1,
          }
        }
      });
    } else {
      i++;
    }
  }

  if (requests.length === 0) return;

  // グループ追加（Sheets API v4）
  Sheets.Spreadsheets.batchUpdate(
    { requests },
    SpreadsheetApp.getActiveSpreadsheet().getId()
  );

  // すべての行グループを折りたたむ（標準 GAS API）
  sheet.collapseAllRowGroups();
}

// ============================================================
// ── 前期比較シート書き出し ────────────────────────────────────
// ============================================================

// 増減コメントを自動生成する
function generateAutoComment_(curr, prev, diff, rowType) {
  if (rowType === 'category' || rowType === 'subtotal') return '';
  // ① 前期ゼロ・当期あり → 新規計上
  if (prev === 0 && curr !== 0)
    return '新規計上（当期 ' + Math.round(Math.abs(curr) / 1000) + '千円）';
  // ② 当期ゼロ・前期あり → 当期なし
  if (curr === 0 && prev !== 0)
    return '当期なし（前期 ' + Math.round(Math.abs(prev) / 1000) + '千円）';
  // 両方ゼロは対象外
  if (prev === 0) return '';
  const pctChg   = (curr - prev) / Math.abs(prev);
  const absDiff  = Math.abs(diff);
  // ③ 前年比±20%以上 または ④ 増減額±500千円以上
  if (Math.abs(pctChg) >= 0.2 || absDiff >= 500000) {
    const dSign  = diff  >= 0 ? '+' : '▲';
    const pSign  = pctChg >= 0 ? '+' : '▲';
    const pct    = (Math.abs(pctChg) * 100).toFixed(1);
    const diffK  = Math.round(absDiff / 1000);
    return '前期比' + pSign + pct + '%（' + dSign + diffK + '千円）';
  }
  return '';
}

// 増減コメントのルール説明表をシートの右側に表示する
function writeCommentRulesTable_(sheet, startRow, startCol) {
  const BS = SpreadsheetApp.BorderStyle.SOLID;
  const hBg = '#1F4E79', hFg = '#FFFFFF', subBg = '#D9E1F2';
  // ヘッダー
  sheet.getRange(startRow, startCol, 1, 2).merge()
    .setValue('【増減コメント出力】 自動生成ルール')
    .setBackground(hBg).setFontColor(hFg).setFontWeight('bold').setFontSize(9)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sheet.setRowHeight(startRow, 24);
  // 列ヘッダー
  sheet.getRange(startRow + 1, startCol, 1, 2)
    .setValues([['条件', 'コメント形式（J列に出力）']])
    .setBackground(subBg).setFontWeight('bold').setFontSize(9)
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  // ルール行
  const rules = [
    ['前期ゼロ・当期あり', '新規計上（当期 XXX千円）'],
    ['当期ゼロ・前期あり', '当期なし（前期 XXX千円）'],
    ['前年比 ±20% 以上',  '前期比±XX.X%（±XXX千円）'],
    ['増減額 ±500千円以上', '前期比±XX.X%（±XXX千円）'],
    ['※上記いずれかに該当', '（両方該当時も1行で表示）'],
  ];
  sheet.getRange(startRow + 2, startCol, rules.length, 2)
    .setValues(rules).setFontSize(9)
    .setVerticalAlignment('middle')
    .setBorder(true, true, true, true, true, true, '#BBBBBB', BS);
  sheet.setColumnWidth(startCol,     160);
  sheet.setColumnWidth(startCol + 1, 210);
  for (let r = 0; r < rules.length; r++) sheet.setRowHeight(startRow + 2 + r, 22);
}

function writeComparisonSheet_(ss, sheetName, currBalances, prevBalances, title, currPeriod, prevPeriod, companyId, reportType) {
  // 既存シートのI列コメントを勘定科目名をキーとして保存（再生成後に復元）
  const savedComments = {};
  const existing = ss.getSheetByName(sheetName);
  if (existing) {
    const lastRow = existing.getLastRow();
    if (lastRow >= 3) {
      const nameCol    = existing.getRange(3, 1, lastRow - 2, 1).getValues();
      const commentCol = existing.getRange(3, 9, lastRow - 2, 1).getValues();
      for (let i = 0; i < nameCol.length; i++) {
        const name    = String(nameCol[i][0] || '').trim();
        const comment = String(commentCol[i][0] || '').trim();
        if (name && comment) savedComments[name] = comment;
      }
    }
    ss.deleteSheet(existing);
  }
  const sheet = ss.insertSheet(sheetName);

  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm 更新');

  // タイトル行：A1:H1 = タイトル、I1 = 更新日時
  const titleRange = sheet.getRange(1, 1, 1, 8).merge();
  titleRange.setValue(title).setFontSize(12).setFontWeight('bold').setFontColor('#0D3B66').setBackground('#EBF3FB');
  sheet.getRange(1, 9).setValue(now)
    .setFontSize(9).setFontColor('#888888').setBackground('#EBF3FB')
    .setHorizontalAlignment('right').setVerticalAlignment('middle');
  sheet.setRowHeight(1, 28);
  // ヘッダー行：J列（増減コメント出力）を追加して10列に
  sheet.getRange(2, 1, 1, 10)
    .setValues([['勘定科目', prevPeriod + '\n残高', '前期\n構成比', currPeriod + '\n残高', '当期\n構成比', '前年差額', '前年比', '', 'コメント', '増減コメント出力']])
    .setFontWeight('bold').setFontColor('#FFFFFF').setBackground('#1F4E79')
    .setWrap(true).setVerticalAlignment('middle').setHorizontalAlignment('center');
  sheet.setRowHeight(2, 40);

  const currMap = {}, prevMap = {};
  // BSは借方・貸方で符号が反転するため、構成比の分母には絶対値を使う
  let currTotal = 0, prevTotal = 0;
  for (const item of currBalances) { const n = getItemDisplayName_(item); if (!n) continue; currMap[n] = item.closing_balance || 0; if (item.account_item_name) currTotal += Math.abs(item.closing_balance || 0); }
  for (const item of prevBalances) { const n = getItemDisplayName_(item); if (!n) continue; prevMap[n] = item.closing_balance || 0; if (item.account_item_name) prevTotal += Math.abs(item.closing_balance || 0); }

  // 並び順の基準：当期データ（= freee API の内訳書順）を優先し、
  // 前期にのみ存在する科目（廃止科目等）は末尾に追加する。
  const baseBalances = currBalances.length > 0 ? currBalances : prevBalances;
  const addBalances  = currBalances.length > 0 ? prevBalances : [];
  const { groups: baseGroups, catOrder: baseCatOrder } = groupByCategory_(baseBalances);
  const { groups: addGroups,  catOrder: addCatOrder  } = groupByCategory_(addBalances);

  const seenCats = new Set(baseCatOrder);
  const masterCatOrder = [...baseCatOrder];
  addCatOrder.forEach(cat => { if (!seenCats.has(cat)) masterCatOrder.push(cat); });

  const masterItems = [], seenNames = new Set();
  for (const catKey of masterCatOrder) {
    for (const item of (baseGroups[catKey] || [])) { if (seenNames.has(item.name)) continue; seenNames.add(item.name); masterItems.push(item); }
    for (const item of (addGroups[catKey]  || [])) { if (seenNames.has(item.name)) continue; seenNames.add(item.name); masterItems.push(item); }
  }

  const rows = [], rowTypes = [];
  for (const { name, rowType } of masterItems) {
    const curr     = currMap[name] ?? 0;
    const prev     = prevMap[name] ?? 0;
    // 当期・前期ともゼロの科目は非表示（カテゴリ・小計行は除く）
    if (rowType === 'item' && curr === 0 && prev === 0) continue;
    const diff     = curr - prev;
    // 前期ゼロ・当期ゼロ → null（書式で"-"表示）
    // 前期ゼロ・当期あり → '' （Infinity を避けて空欄表示）
    const ratio    = prev === 0 ? (curr === 0 ? null : '') : curr / prev;
    const currComp = currTotal !== 0 ? curr / currTotal : 0;
    const prevComp = prevTotal !== 0 ? prev / prevTotal : 0;
    const autoComment = generateAutoComment_(curr, prev, diff, rowType);
    rows.push([name, prev, prevComp, curr, currComp, diff, ratio, '', '', autoComment]);
    rowTypes.push(rowType);
  }

  if (rows.length === 0) { sheet.getRange(3, 1).setValue('（データなし）').setFontColor('#999'); return; }

  const numFmt = '#,##0;[Red]-#,##0;"-"', pctFmt = '0.0%;;"-"';
  // データ行：10列で書き込む
  sheet.getRange(3, 1, rows.length, 10).setValues(rows);

  sheet.getRange(3, 2, rows.length, 1).setNumberFormat(numFmt);
  sheet.getRange(3, 3, rows.length, 1).setNumberFormat(pctFmt);
  sheet.getRange(3, 4, rows.length, 1).setNumberFormat(numFmt);
  sheet.getRange(3, 5, rows.length, 1).setNumberFormat(pctFmt);
  sheet.getRange(3, 6, rows.length, 1).setNumberFormat(numFmt);
  sheet.getRange(3, 7, rows.length, 1).setNumberFormat(pctFmt);

  for (let i = 0; i < rows.length; i++) {
    const r = i + 3, rt = rowTypes[i];
    if      (rt === 'category') sheet.getRange(r, 1, 1, 10).setBackground('#D9E1F2').setFontWeight('bold');
    else if (rt === 'subtotal') sheet.getRange(r, 1, 1, 10).setBackground('#BDD7EE').setFontWeight('bold').setBorder(true, null, true, null, null, null, '#1F4E79', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  }
  sheet.setColumnWidth(1, 200); sheet.setColumnWidth(2, 120); sheet.setColumnWidth(3, 80);
  sheet.setColumnWidth(4, 120); sheet.setColumnWidth(5, 80);  sheet.setColumnWidth(6, 120);
  sheet.setColumnWidth(7, 80);  sheet.setColumnWidth(8, 20);  sheet.setColumnWidth(9, 200);
  sheet.setColumnWidth(10, 220);

  // I列コメントを勘定科目名で照合して書き戻す
  if (Object.keys(savedComments).length > 0) {
    for (let i = 0; i < rows.length; i++) {
      const name = String(rows[i][0] || '').trim();
      if (name && savedComments[name]) {
        sheet.getRange(i + 3, 9).setValue(savedComments[name]);
      }
    }
  }

  // ルール説明表（L列=12列目 から表示）
  writeCommentRulesTable_(sheet, 1, 12);

  sheet.setFrozenRows(2);
}

// ============================================================
// ── シート並び順の設定 ────────────────────────────────────────
// ============================================================
// 新規ファイル作成時のみ呼び出す。更新時は既存のシート順を保持するため呼ばない。
// names に含まれないシート（デフォルトの「シート1」を除いて削除済みの想定）は無視する。
function setSheetOrder_(ss, names) {
  names.forEach((name, idx) => {
    const sheet = ss.getSheetByName(name);
    if (sheet) { ss.setActiveSheet(sheet); ss.moveActiveSheet(idx + 1); }
  });
}

// ============================================================
// 仕訳明細・源泉照合・月次概況シート生成は別ファイルに分離
//   freee_journal.js  : fetchJournalDetails / fetchJournalForSelection / fetchAllDeals_ 他
//   freee_payroll.js  : runPayrollCheck / setupPayrollKeywordSheet 他
//   freee_overview.js : createGaikyoSheet / writeGaikyoSheet_
// ============================================================
