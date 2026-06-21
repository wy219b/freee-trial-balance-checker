# 試算表・勘定科目内訳確認

**最終更新日**: 2026-06-03（コード現状反映・全面改訂）
**実行環境**: Google Apps Script（Googleスプレッドシートのコンテナバインド）
**clasp script ID**: `1g-t210yHfCELzkSXROaUpTKCTi-pFIc8uhwWVb8ZqYYyOBIrulbcHZ-6`
**デプロイ**: `clasp push --force`（`G:\マイドライブ\JDL内訳書` で実行）

---

## 1. 概要

freee会計APIに接続し、試算表データを取得して内訳書用シート群を自動生成するツール。
貸借対照表・損益計算書・製造原価計算書の取引先別／前期比較／内訳書形式・月次概況・源泉照合・仕訳明細ドリルダウンを一括出力する。
**全シートはツール本体と同一スプレッドシートファイル内に生成される（別ファイル不使用）。**

---

## 2. ファイル構成（モジュール分割後）

| ファイル | 役割 |
|----------|------|
| `freee_main.js` | メイン: ホームUI・freee OAuth・API共通・設定シート・試算表シート(取引先別/前期比較) |
| `freee_mapping.js` | 内訳書形式 BS・PL・CR シート生成（`createFormattedBSPL`） |
| `freee_overview.js` | 月次概況シート生成（`createGaikyoSheet` / `writeGaikyoSheet_`） |
| `freee_payroll.js` | 源泉所得税・社会保険料 照合（`runPayrollCheck` 他） |
| `freee_journal.js` | 仕訳明細 ドリルダウン（`fetchJournalDetails` / `fetchJournalForSelection`） |
| `freee_connect.html` | freee OAuth 認証ダイアログ（モーダル） |
| `appsscript.json` | GAS マニフェスト（Sheets API v4 有効） |
| `.claspignore` | `BK/**`・一時ファイル等を push 除外 |

> GAS はすべての `.js` ファイルを単一グローバルスコープに読み込み、関数宣言は事前ホイストされるため、ファイル間で `apiGet` などの関数や `HOME_SHEET` などの定数を相互参照できる。

---

## 3. 初期設定手順

| ステップ | 操作 | 説明 |
|----------|------|------|
| 1 | freeeアプリ作成 | `https://app.secure.freee.co.jp/oauth/applications`。コールバックURL: `urn:ietf:wg:oauth:2.0:oob` |
| 2 | スクリプトプロパティ登録 | GASプロジェクト設定 → スクリプトプロパティに `FREEE_CLIENT_ID` / `FREEE_CLIENT_SECRET` を登録 |
| 3 | `setupHomeSheet` を1回実行 | GASエディタからホームシートを生成 |
| 4 | ① freee認証 | ホームシートの「🔗 接続する」□ をクリック → 認証ダイアログ |
| 5 | ② 事業所設定 | 「🏢 設定する」□ をクリック → 設定シートに事業所一覧を取得 |
| 6 | 事業所・年度を選択 | ホームシートの「事業所」「会計年度」ドロップダウンで対象を選択 |

---

## 4. ホームシート（`🏠 ホーム`）

### 4-1. レイアウト

```
行  1: 上余白（6px）
行  2: タイトルバー「試算表・勘定科目内訳確認」（青 #1a73e8）
行  3: 使い方バー（黄色 #fff8e1）
行  4: ─── ⚙️ 初期設定（初回のみ）───
行  5: ① freee認証     [freeeへのAPI接続を認証します]    [🔗 接続する][□]  [認証ステータス]
行  6: ② 事業所設定    [事業所・会計年度を設定します]   [🏢 設定する][□]
行  7: ─── 事業所・会計年度 ───
行  8: 🏢 事業所        [ドロップダウン]                                  [✅ 選択中 / ⚠️ 未選択]
行  9: 📅 会計年度      [ドロップダウン]                                  [期間テキスト]
行 10: ─── メイン操作 ───
行 11: BS・PL・CR（取引先別＋前期比較）                  [📊 更新する][□]
行 12: 月次概況シート                                    [📋 生成する][□]
行 13: スペーサー（6px）
行 14: ─── 照合ツール ───
行 15: 源泉所得税・社会保険料 照合                       [💴 照合する][□]
行 16: 照合キーワード設定                                [⚙️ 設定する][□]
行 17: スペーサー（6px）
行 18: ─── 内訳書シート ───
行 19: 内訳書形式 BS・PL・CR シート生成                  [📄 生成する][□]
```

### 4-2. 列構成

| 列 | 幅 | 用途 |
|----|-----|------|
| A（1） | 10px | 余白 |
| B（2） | 110px | 行ラベル・説明 |
| C（3） | 185px | 入力エリア（ドロップダウン / 説明文） |
| D（4） | 140px | ボタンラベルテキスト |
| E（5） | 46px | チェックボックス □（クリックで実行） |
| F（6） | 170px | ステータス・結果表示 |
| G（7） | 10px | 余白 |

### 4-3. ボタン動作（`HOME_BUTTONS`）

D列とE列を隣接・境界線なしで配置し、1つのボタンに見せる。
E列（チェックボックス）を `□` → `EXEC` にクリックすると `onEditJDL` トリガーが発火し、対応関数を実行後 `□` にリセットされる。
`fn` フィールドは関数参照を直接保持（`switch` 文によるディスパッチを廃止）。

| 行 | 関数（参照） | 役割 |
|----|-------------|------|
| 5 | `connectFreee` | freee認証ダイアログを表示 |
| 6 | `setupCompanyList` | 事業所一覧を取得して設定シートを生成 |
| 11 | `createFullBSPLReport` | BS/PL/CR 取引先別＋前期比較シートを生成 |
| 12 | `createGaikyoSheet` | 月次概況シートを生成 |
| 15 | `runPayrollCheck` | 源泉・社会保険料の照合を実行 |
| 16 | `setupPayrollKeywordSheet` | 照合キーワード設定シートを開く／生成 |
| 19 | `createFormattedBSPL` | 内訳書形式 BS・PL・CR シートを生成 |

### 4-4. 認証ステータス（F5）

`refreshHomeStatus_()` が書き込む。`onOpen` および認証操作完了時に自動更新。

| 状態 | 表示例 | 背景色 |
|------|--------|--------|
| 未接続 | ⚠️ 未接続 ― 右の「🔗 接続する」を実行してください | 黄（`#FFF3CD`） |
| 接続済み・事業所未選択 | ✅ freee 接続中 ｜ ⚠️ 事業所が未選択 | 黄 |
| 接続済み・事業所選択済み | ✅ freee 接続中 ｜ 🏢 〇〇株式会社 ｜ 📅 yyyy/MM/dd 〜 yyyy/MM/dd | 緑（`#D4EDDA`） |

---

## 5. freee認証（`freee_connect.html`）

`connectFreee()` → `showAuthSidebar()` から `HtmlService.createHtmlOutputFromFile('freee_connect')` で表示されるモーダルダイアログ（360×420px）。

### OOB方式（認可コード方式）

```
① 「認証URLを開く」ボタン → 新規タブで freee 認証画面を開く
② freeeの画面に表示された認可コードをコピー
③ ダイアログのコード入力欄に貼り付けて「送信」
④ トークンを取得 → UserProperties に保存 → F5のステータスを更新
```

### トークン保存先：UserProperties（担当者ごとに独立）

| プロパティ | 内容 |
|-----------|------|
| `ACCESS_TOKEN` | アクセストークン |
| `REFRESH_TOKEN` | リフレッシュトークン |
| `TOKEN_EXPIRES_AT` | 有効期限（UNIXミリ秒） |

アクセストークンが有効期限5分前を切ると `refreshToken_()` で自動更新。

### スクリプトプロパティ（事業所間で共有）

| キー | 内容 |
|------|------|
| `FREEE_CLIENT_ID` | freeeアプリのクライアントID |
| `FREEE_CLIENT_SECRET` | freeeアプリのクライアントシークレット |

---

## 6. 設定シート（`⚙️設定`）

`setupCompanyList` で生成・更新される。1回のAPIで全事業所を取得し、会計年度はホーム側のドロップダウン操作時に都度取得。

### 列構成（7列）

| 列 | 内容 |
|----|------|
| A | 事業所ID |
| B | 事業所名 |
| C | 対象チェック（TRUE/FALSE） |
| D | 会計年度ラベル（例: `2024`） |
| E | 開始日 |
| F | 終了日 |
| G | 最終実行日時（自動記録） |

### 動作

- **C列（チェックボックス）**: `onEditJDL` トリガーによりラジオボタン動作（1社のみ TRUE 可）
- **再実行時**: 既存の選択状態・会計年度を事業所IDをキーに退避して復元
- **ホームシート連動**: 事業所ドロップダウン変更時に `homeCompanyChanged_` が呼ばれ、C列を更新後 `refreshHomeDropdowns_` でFYドロップダウンを再構築

---

## 7. 会計年度キャッシュ

`fetchFiscalYears_` は **CacheService.getUserCache()** を使い `fy_{companyId}` キーで **10分間** キャッシュする（`FISCAL_YEARS_CACHE_TTL = 600`）。
ドロップダウン変更ごとの再API呼び出しを抑制。`clearFiscalYearsCache_(companyId)` で明示的にクリア可。

---

## 8. シート生成機能

### 8-1. 取引先別＋前期比較（`createFullBSPLReport`）

生成シート:

| シート名 | 内容 |
|----------|------|
| `BS(取引先別)` | 当期 貸借対照表（取引先明細・折りたたみ付き） |
| `PL(取引先別)` | 当期 損益計算書（取引先明細・折りたたみ付き） |
| `CR(取引先別)` | 当期 製造原価計算書（製造原価科目がある事業所のみ） |
| `前期比較BS` | 貸借対照表 前期比較（増減額・増減率・自動コメント） |
| `前期比較PL` | 損益計算書 前期比較 |
| `前期比較CR` | 製造原価計算書 前期比較（製造原価ありの場合のみ） |

**並列API取得**: `apiGetMulti_`（`UrlFetchApp.fetchAll`）で当期4〜6本・前期2〜3本を並列実行。
**CR有無の事前判定**: `companyHasCR_(companyId)` で `/api/1/account_items` を1回叩いて製造原価科目の存在を判定（旧実装の `trial_cr` を叩いてエラー catch する方式を廃止）。

### 8-2. 月次概況（`createGaikyoSheet` / freee_overview.js）

freee PL試算表から月次決算概要を生成。

- **当期PL・前期PL の並列取得**（`apiGetMulti_`）
- **buildMaps**: 個別科目 `itemMap` とカテゴリ合計 `catMap` を**別マップで保持**。
  旧実装の「個別→カテゴリで上書き」による同名衝突の値消失バグを修正。
  ルックアップ `gm()` は `catMap → itemMap` の順で参照（カテゴリ合計優先）。
- **SGA合計フォールバック**: カテゴリ合計が返らないケースでは `itemMap` から `sgaItems` を合算。

シート列構成（7列）:

| 列 | 用途 |
|----|------|
| A(1) | 項目／税目 |
| B(2) | 前期／前年年税額 |
| C(3) | 当期／当期年税額 |
| D(4) | 増減額／前期比増減 |
| E(5) | 増減率／中間納付額 |
| F(6) | コメント／当期確定納付額（仮） |
| G(7) | 余白 |

数値フォーマット:
- 金額: `#,##0;"△ "#,##0`（ゼロ=0）
- 増減率: `0.00%;"△ "0.00%;"-"`
- 利益率: `0.00%;-0.00%;"-"` （プレーン%）

PL セクション構成: ①売上高〜売上総利益／②販管費〜営業利益／⑥営業外損益／⑦特別損益〜当期純損益。
販管費の固定表示科目: `給料手当 / 外注費 / 消耗品費 / 減価償却費 / 法定福利費 / その他販管費`。
法人税セクション: 法人税・住民税・事業税／消費税の手入力欄（黄色セル）と納付期限・納付額合計。

### 8-3. 内訳書形式 BS・PL・CR（`createFormattedBSPL` / freee_mapping.js）

科目のみの「内訳書様式」を3シート生成。
**並列取得**: BS/PL/CR を `apiGetMulti_` で同時取得（CR は事前判定で hasCR の場合のみ含める）。

列構成（10列）:

| 列 | 幅 | 内容 |
|----|----|----|
| A | 20px | 科目行の「・」 |
| B | 30px | 明細行の「・」（BS取引先あり時のみ） |
| C | 220px | 科目名 / 取引先名 |
| D | 260px | 摘要（青文字・空白で手入力を示す）|
| E-G | 1px | 非表示 |
| H | 110px | 金額 |
| I | 20px | 右余白 |
| J | 110px | 科目合計（明細最終行のみ） |

> 現在 BS/PL/CR すべて取引先なし（`withPartner: false`）で生成。

---

## 9. 仕訳明細ドリルダウン（freee_journal.js）

`fetchJournalDetails(params)` または `fetchJournalForSelection()` から「仕訳明細」シートを生成。
BS/PL/CR シートで選択中の科目／取引先行を読み取り、対応する仕訳を取得。

### ページネーション安全上限

```javascript
const JOURNAL_HARD_LIMIT = 3000;
```

- 取引（deals）／振替伝票（manual_journals）それぞれが 3000件上限。
- 上限到達時は戻り値の `truncated: true` フラグでフロー伝播。
- シートタイトル背景が黄色（`#FFF3CD`）になり「⚠ 3000件上限により一部省略」と表示。
- UIアラートで「期間を区切って再実行してください」と案内。

### 列構成（9列）

`日付 | 相手先 | 相手科目 | 借方金額 | 貸方金額 | 税区分 | 品目 | メモタグ | 摘要`

---

## 10. 源泉所得税・社会保険料 照合（freee_payroll.js）

「預り金」勘定の取引から、品目・メモタグ名で源泉所得税・住民税・社会保険料に分類し、月別の天引き／納付／差額を表示。

### 分類カテゴリ（`PAYROLL_CATEGORIES`）

源泉所得税 / 住民税 / 健康保険 / 厚生年金 / 雇用保険 / 介護保険

### キーワードマッチング（`classifyPayrollDetail_`）

**一方向 includes 判定**:
```javascript
if (label.includes(kw.keyword)) return kw.category;
```
旧実装の双方向（`kw.includes(label)` も判定）は、短いラベルが長いキーワードに誤マッチする問題があったため廃止。

### 照合シート構造

| 列 | 内容 |
|----|------|
| 1 | 月（YYYY/MM） |
| 2〜 | カテゴリ×3列（天引き・納付・差額） |

差額が **>0** なら赤（`#FFCCCC` 未納付の可能性）、**<0** なら黄（`#FFF3CD` 過払いの可能性）。
値・書式は **2D配列で一括 setValues/setBackgrounds/setNumberFormats** で書き込み。

未分類仕訳は「📋 未分類仕訳」シートに別途出力。

---

## 11. freee API 共通

- **ベースURL**: `https://api.freee.co.jp`
- **試算表 BS**: `GET /api/1/reports/trial_bs`
- **試算表 PL**: `GET /api/1/reports/trial_pl`
- **試算表 CR**: `GET /api/1/reports/trial_cr`
- **共通パラメータ**: `company_id`, `start_date`, `end_date`, `account_item_display_type: 'account_item'`
- **取引先別**: `breakdown_display_type: 'partner'`

### `apiGet` 単発

- 429リトライ: 2s → 5s → 10s（最大3回）
- 401/403/404 は型付きエラーを `throw`

### `apiGetMulti_` 並列

```javascript
apiGetMulti_([
  { endpoint: '/api/1/reports/trial_bs', params: {...}, key: 'currBs' },
  { endpoint: '/api/1/reports/trial_pl', params: {...}, key: 'currPl' },
]);
```
- `UrlFetchApp.fetchAll` で複数リクエストを並列実行
- 429リトライは全体単位（一部失敗時に全体を再投）
- 個別失敗は `result[key] = null` で返し、呼び出し側でフォールバック

---

## 12. 前期日付の決定（`getPrevFiscalDates_`）

- `fiscal_years` から当期の1期前を取得
- **前期データがない場合は `null` を返す**（旧実装の「年だけ-1で推定」フォールバックは廃止）
- 呼び出し側は `prevDates === null` で「前期データなし」として扱う

---

## 13. パフォーマンス最適化サマリー

| 項目 | 旧実装 | 新実装 |
|------|--------|--------|
| 試算表取得 | 当期3本＋比較2本＋前期2〜3本を逐次（8〜10コール） | `apiGetMulti_` で2フェーズ（最大2回） |
| CR判定 | `trial_cr` を毎回叩いてエラー catch | `companyHasCR_` で `account_items` から事前判定 |
| 月次概況 シート書込 | 逐次 `setBackground`/`setFontFamily` | 全範囲で `setFontFamily('メイリオ').setVerticalAlignment('middle')` を最後に1回 |
| 源泉照合 月×3列×N行 | 個別 `setValue`/`setBackground` ループ | 2D配列で `setValues`/`setBackgrounds`/`setFontColors`/`setHorizontalAlignments`/`setNumberFormats` を一括 |
| 仕訳明細 交互色 | 行ごとに `setBackground` | 2D配列で `setBackgrounds` 一括 |
| 会計年度取得 | ドロップダウン変更ごとにAPI | `CacheService` で10分キャッシュ |

---

## 14. 主要定数

```javascript
// ボタン実行値
const BTN_EXEC = 'EXEC';

// 列番号
const HOME_CB_COL     = 5;   // E列（チェックボックス）
const HOME_STATUS_COL = 6;   // F列（ステータス）
const BTN_LBL_COL     = 4;   // D列（ボタンラベル）
const HOME_ROW_LBL    = 2;   // B列（行ラベル）
const HOME_INPUT_COL  = 3;   // C列（入力エリア）

// ボタン色
const BTN_BLUE = { color: '#1a73e8', font: '#ffffff', border: '#1557b0' };
const BTN_GRAY = { color: '#5f6368', font: '#ffffff', border: '#444746' };

// シート名
const HOME_SHEET    = '🏠 ホーム';
const SETTING_SHEET = '⚙️設定';
const GAIKYO_SHEET  = '月次概況';
const PAYROLL_CHECK_SHEET        = '🔍 源泉・保険 照合';
const PAYROLL_KEYWORD_SHEET      = '⚙️ 照合キーワード設定';
const PAYROLL_UNCLASSIFIED_SHEET = '📋 未分類仕訳';

// 上限・TTL
const JOURNAL_HARD_LIMIT         = 3000;   // 仕訳件数の安全上限
const FISCAL_YEARS_CACHE_TTL     = 600;    // 会計年度キャッシュ 10分
```

---

## 15. 注意事項

- `setupHomeSheet()` はアラートあり。サイレント再生成は `rebuildHomeSheet_()`
- `onEditJDL` はインストール型トリガー（`setupOnEditTrigger_` で登録）
- 仕訳が3000件を超える場合は期間を区切って再実行する旨をユーザに通知
- カテゴリ合計行キー（`'販売費及び一般管理費'` 等）は freee が `account_item_display_type: 'account_item'` 時に返さない場合があるため `sgaItems` 合算フォールバックあり
- ファイル分割後も GAS のグローバルスコープ単一性により関数間参照は維持される

---

## 16. 既知の制約

- 仕訳明細の取得上限 3000件（GAS実行時間とAPIレート制限のため）
- 製造原価科目が登録されていない事業所では CR シートをスキップ
- 前期データが `fiscal_years` に存在しない場合（初年度等）は前期比較セクションが空欄になる
- freee API レート制限: 60req/min（`apiGetMulti_` でも超過時は全体リトライ）
