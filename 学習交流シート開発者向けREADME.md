# 学習交流シート 開発者向けREADME

生徒が授業の「ふりかえり」を入力・保存し、教員がコメント・10段階評価・いいねをつけ、生徒が後日見返せるツールです。データの保存先はGoogleスプレッドシート、バックエンドはGoogle Apps Script（GAS）、フロントエンドは単一のHTMLファイルです。

> 先生向けの導入手順は `先生向けマニュアル.md` を参照してください。本書は開発・保守を行う人向けです。

---

## 1. 全体構成

```
[index.html（フロントエンド）]
        │ fetch(POST, text/plain + JSON文字列)
        ▼
[Code.gs（GAS ウェブアプリ = HTTP API）]
        │ SpreadsheetApp
        ▼
[Googleスプレッドシート（データ本体）]
```

- **1スプレッドシート = 1クラス** の想定です。教師・クラス・生徒・授業・回答・テーマの情報はすべてスプレッドシートに保存され、`index.html` 側には個別設定を一切持ちません（全教師に同一ファイルを配布できます）。
- フロントエンドは `localStorage` 等を使わず、状態はメモリ内のみです。リロードすると接続・ログイン状態は消えます。
- 通信は常に `Content-Type: text/plain;charset=utf-8` のPOSTで、ボディにJSON文字列を載せます。これはGASウェブアプリに対してCORSプリフライト（OPTIONS）を発生させないための定石です。GAS側は `e.postData.contents` をJSONとしてパースします。

## 2. シート構成

スプレッドシートのメニュー「学習交流シート」には次の項目があります。初期化系の2つは、実行前に必ず確認ダイアログ（はい／いいえ）を出し、「いいえ」なら何も変更しません。

| メニュー | 関数 | 動作 |
|---|---|---|
| シートを初期化 | `initializeSheets()` | 5つのシートをすべて消去し、見出しだけの状態に戻す（無いシートは作成）。設定は空、テーマは既定の5つ（`DEFAULT_THEMES`）。先生のパスワード・接続コード・ログインロックも消える |
| 初期テンプレートに戻す | `restoreTemplate()` | 初期化したうえで、見本データ（`TEMPLATE_DATA`：6年2組・担任 山田太郎・生徒30人・テーマ5つ・授業5つ・回答72件・評価とコメント42件）を書き込む。乱数は固定シードなので毎回同じ内容になる（生徒IDだけは毎回新しく振られる） |
| 先生ログインのロックを解除 | `unlockTeacherLogin()` | 先生ログインの一時ロックを即時解除 |
| 先生のパスワードをリセット | `resetTeacherPassword()` | 先生のパスワードを空に戻す（確認ダイアログあり） |

配布用テンプレートは「初期テンプレートに戻す」を実行したスプレッドシートを想定しています。先生は、コピー後に「シートを初期化」で見本データを消してから使い始めます。

各シートの構成は次のとおりです。

| シート | 列 | 備考 |
|---|---|---|
| 設定 | 設定項目 / 値 / 説明 | クラス名、担任名、教師パスワード（ハッシュ。初期値は空）、表示方法（本名/番号/匿名のプルダウン。**現在アプリでは未使用**）、生徒用トークン、生徒登録受付終了（受付終了時刻のepoch millis。空＝受付なし）。C列は先生向けの説明文で、プログラムは読まない |
| 名簿 | 出席番号 / 生徒名 / パスワード / 生徒ID | 生徒名は空欄可（出席番号のみの匿名運用に対応）。パスワードはハッシュ。生徒IDは `S<uuid>` で自動採番 |
| 授業 | 授業ID / 日付 / タイトル / 発問 / 公開 / テーマ / お気に入り / 削除済み | 授業IDは `L<epoch millis>`（`L`以降の数値が作成時刻ミリ秒。フロントはこれを作成時刻表示に利用）。削除は論理削除で、`削除済み` がTRUEの授業は生徒・教師の通常ビューから除外される |
| テーマ | テーマ | 初期値：平和・命・多様性・災害・家族 |
| 回答 | 回答ID / 授業ID / 授業タイトル / 出席番号 / 生徒名 / 回答内容 / 提出日時 / 教師コメント / コメント日時 / 評価 / いいね / 生徒ID | 回答IDは `R<epoch millis>_<生徒ID末尾6桁>`。**回答と生徒の紐づけは生徒ID、授業との紐づけは授業ID**。授業タイトル・出席番号・生徒名は、シートを見たときに分かりやすくするために提出時点の値を書き写したもので、プログラムは照合に使わない（出席番号だけで登録された生徒は生徒名が空欄）。評価は1〜10または空。**列は列名で読み書きする**（`ensureResponseColumns()`）ため、列の並びが違う旧シートでも動く |

### 自己修復（マイグレーション）処理

旧バージョンのスプレッドシートを新コードで動かした場合に備え、以下のヘルパーがアクセス時に不足分を自動補完します。

- `ensureThemeSheet()` … 「テーマ」シートが無ければ既定5テーマ入りで作成
- `ensureLessonThemeColumn()` … 「授業」シートに「テーマ」列が無ければヘッダーを追加
- `ensureLessonFavoriteColumn()` … 「授業」シートに「お気に入り」列が無ければヘッダーを追加
- `ensureLessonDeletedColumn()` … 「授業」シートに「削除済み」列が無ければヘッダーを追加
- `actionGetStudentToken` … 「設定」シートに「生徒用トークン」行が無ければ `appendRow` で追加
- `ensureRosterIds()` … 「名簿」シートに「生徒ID」列が無ければ追加し、IDが空の生徒（シートに手入力された行など）に採番
- `ensureResponseColumns()` … 「回答」シートに足りない列（授業タイトル・出席番号・生徒IDなど）があれば末尾に追加し、列名→列番号の対応を返す

これらの `ensure*Column` は列名でヘッダー検索し、末尾に不足列を追加する方式のため、既存の列順・データには影響しません（`sheetToObjects` も列名アクセス）。

## 3. 認証・セキュリティモデル

残っている制約は「7. 既知の制約」を参照してください。

### スプレッドシートの共有
- ウェブアプリは「実行するユーザー：自分」でデプロイするため、生徒の操作はすべて先生の権限でシートを読み書きします。**スプレッドシートの共有は不要で、共有してはいけません**（共有すると接続コード・パスワードを経由せずに全データが見えるため）。

### パスワードの保存
- 先生・生徒ともに `sha256$<ソルト32桁>$<ハッシュ64桁>` 形式で保存します（`hashPassword` / `verifyPassword`。ソルトは `Utilities.getUuid()`、ダイジェストは `Utilities.computeDigest` のSHA-256）。この形式でない値は照合に必ず失敗します。
- 最低文字数：先生8文字、生徒4文字（`TEACHER_PASSWORD_MIN_LENGTH` / `STUDENT_PASSWORD_MIN_LENGTH`。フロントにも同名の定数あり）。

### 教師
- 「設定」シートの「教師パスワード」と照合。セッションは持たず、**教師系アクションは毎回パスワードをパラメータで送って検証**します（`checkTeacherPassword`）。
- パスワード未設定（空）の場合、フロントは接続直後に初回設定モーダルを表示し、`registerTeacherPassword` を呼びます。このアクションは**既にパスワードが設定済みなら必ず失敗**します（乗っ取り防止）。
- パスワードを忘れた場合は、スプレッドシートのメニュー「先生のパスワードをリセット」（`resetTeacherPassword`）で空に戻します。空に戻してから再設定されるまでの間は誰でも `registerTeacherPassword` できるため、リセット後すぐに再設定する運用です。

### 生徒
- 二要素です：**①生徒用トークン**（クラス共通・教師が発行）＋ **②本人パスワード**（名簿の行ごと）。
- 生徒系アクションはすべて先頭で `checkStudentToken(params)` を実行します。トークン未発行・不一致なら即エラーです。exec URLを直接叩かれても、トークンが無ければ名簿の取得すらできません。
- **個人データを扱うアクション（`getMyRecords` / `submitReflection`）は、トークンに加えて `checkStudentPassword(params)` で本人パスワードも毎回照合します。** これがないと、正規のトークンを持つ生徒が `studentName` を他人の名前に差し替えるだけで、他人の回答の閲覧・なりすまし提出ができてしまうためです（トークンはクラス共通で個人を区別しないため、トークンだけでは本人確認にならない）。教師系が毎回パスワードを送るのと同じ「セッションを持たず毎回照合」方式に揃えています。
- トークンは `Utilities.getUuid()` のハイフン除去（32文字）。`getStudentToken` に `regenerate: 'true'` を渡すと再生成・上書きされ、**旧トークンの接続コードはその瞬間に無効**になります。
- 生徒の初回パスワード登録は「**先生が登録受付中**（設定「生徒登録受付終了」が現在時刻より後）**かつ**名簿のパスワード列が空のときだけ成功」します。受付は `setRegistrationOpen` で開始・終了し、開始から `REGISTRATION_WINDOW_MINUTES`（60分）で自動的に終了扱いになります（時刻比較のみで、トリガーは使いません）。先生による `setStudentPassword` は受付と無関係に実行できます。

### 生徒の識別子と生徒ID
- `getStudentIdentifier(row)` が表示・API用のルールを提供します：**生徒名があれば生徒名、無ければ「出席番号＋番」（例：`5番`）**。APIの `name` / `studentName` はこの識別子です。
- 回答との紐づけは**名簿の生徒ID**で行います。サーバー側で識別子→名簿行→生徒IDを解決し、回答シートは生徒ID列で照合します（`findRosterEntry`）。
- そのため、名簿から削除した生徒と同じ名前で新しく登録しても、前の生徒の回答は表示されません（削除した生徒の回答行はシートに残ります）。また、シート上で生徒名を後から書き換えても生徒IDが同じなら過去の回答とのつながりは保たれます。

### セルへの書き込み
- 生徒の回答・先生のコメント・授業タイトル・発問・テーマ名・生徒名・出席番号・クラス名・担任名は、`toCellText` で先頭に `'` を付けて書き込みます。`=` で始まる文字が数式として実行されたり、`3/4` が日付・`007` が数値に変換されたりするのを防ぐためです。

### 同時書き込み
- 書き込み系アクション（`WRITE_ACTIONS`）は `LockService.getScriptLock()` で直列化します。10秒待っても取れなければ「ただいま混み合っています」エラーを返します。

### レート制限
`CacheService` による簡易実装です（IPアドレスはGASから取得できないため）。
- 教師ログイン：アプリ全体で5回失敗→5分ロック（スプレッドシートのメニュー「先生ログインのロックを解除」＝`unlockTeacherLogin` で即時解除できます）
- 生徒ログイン：名前ごとに6回失敗→5分ロック
- 生徒初回登録：名前ごとに10回失敗→10分ロック
- 教師による `resetStudentPassword` / `setStudentPassword` は該当生徒のロックを解除します

## 4. APIリファレンス

エンドポイントはウェブアプリの exec URL。リクエストは `{ "action": "...", ...params }` のJSON。レスポンスは成功時 `{ ok: true, ... }`、失敗時 `{ ok: false, error: "メッセージ" }`（HTTPステータスは常に200）。

認証列の凡例 … **T**: `password`（教師パスワード）必須 ／ **S**: `token`（生徒用トークン）必須 ／ **S+P**: `token` に加え `password`（本人パスワード）＋`studentName` の照合必須 ／ −: 不要

| action | 認証 | 主なパラメータ | 返り値（抜粋） | 説明 |
|---|---|---|---|---|
| `ping` | − | | `className, teacherName, hasTeacherPassword` | 接続確認。初回モーダルの要否判定に使用 |
| `teacherLogin` | T | | `className, teacherName, lessons[], themes[]` | 授業一覧・テーマ一覧を同梱（通信削減） |
| `registerTeacherPassword` | − | `password` | 同上 | パスワード未設定時のみ成功 |
| `updateTeacherSettings` | T | `teacherName?, className?, newPassword?` | `className, teacherName` | まとめて更新 |
| `getStudentToken` | T | `regenerate?` | `token` | 未発行なら生成。`regenerate:'true'`で再生成 |
| `getStudentTokenStatus` | T | | `token` | 既存トークンの確認のみ（生成しない） |
| `getRegistrationStatus` | T | | `open, closesAt` | 生徒のパスワード登録受付の状態。`closesAt` はepoch millis（受付なしは0） |
| `setRegistrationOpen` | T | `open` | `open, closesAt` | `open:true` で今から60分の受付を開始、`false` で即終了 |
| `getRoster` | S | | `roster[]`（識別子の配列） | 生徒ログインの名前選択肢 |
| `checkStudentAccount` | S | `name` | `hasPassword, registrationOpen` | 初回登録かログインかの分岐。未登録かつ受付外ならフロントは案内画面を出す |
| `registerStudentPassword` | S | `name, password` | `studentName, lessons[], records[]` | 初回のみ・登録受付中のみ。ログイン相当の情報を同梱 |
| `studentLogin` | S | `name, password` | 同上 | |
| `getLessons` | T/S | `role`（`teacher`なら要password、他は要token） | `lessons[]`（各要素に `theme, favorite` を含む） | teacherは全件、それ以外は公開済みのみ。**いずれも論理削除済み（削除済み=TRUE）は除外** |
| `createLesson` | T | `date?, title, question, published?, theme?` | `lessonId` | お気に入り・削除済みはFALSEで作成 |
| `setLessonPublished` | T | `lessonId, published` | | |
| `setLessonTheme` | T | `lessonId, theme` | | 作成後のテーマ変更。空文字で未設定化。登録済みテーマ以外はエラー |
| `setLessonFavorite` | T | `lessonId, favorite` | | お気に入りON/OFF |
| `deleteLesson` | T | `lessonId` | | **論理削除**（削除済み=TRUEを立てるだけ。行は残す） |
| `restoreLesson` | T | `lessonId` | | 論理削除の取り消し（削除済み=FALSE） |
| `purgeLesson` | T | `lessonId` | `deletedResponses` | **完全削除**（`deleteRow` で物理削除。元に戻せない）。**その授業への回答行も削除**し、件数を返す |
| `getDeletedLessons` | T | | `lessons[]`（各要素に `responseCount`） | 論理削除済みの授業だけを返す（「削除した授業」ビュー用） |
| `getThemes` | T | | `themes[]` | |
| `addTheme` | T | `name` | `themes[]` | 重複は不可 |
| `removeTheme` | T | `name` | `themes[]` | **使用中の授業があるテーマは削除不可** |
| `submitReflection` | S+P | `studentName, password, lessonId, text` | `created` or `updated` | 既存回答があれば上書き。本人パスワード照合あり |
| `getResponsesForLesson` | T | `lessonId` | `responses[]`（名簿全員分。未提出者は `submitted:false`） | |
| `saveComment` | T | `lessonId, studentName, comment?, rating?, liked?` | | 評価は1〜10か空。範囲外はエラー |
| `getMyRecords` | S+P | `studentName, password` | `records[]` | 各recordに `theme` を含む。本人パスワード照合あり。**論理削除済み・授業が存在しない（完全削除された）回答は除外**（下記メモ参照） |
| `getAllResponsesForStudent` | T | `studentName` | `records[]` | テーマ別モーダル用の一括取得（タブ切替はフロント側でフィルタ）。`getMyRecordsList` 共用のため上記と同じ除外が効く |
| `getThemeEvaluationSummary` | T | `studentName` | `summary[]`（`{theme, average}`） | 使用中テーマのみ。評価なしは `average: 0`。**論理削除済みの授業は集計対象外** |
| `getRosterAdmin` | T | | `roster[]`（`number, name, hasName, hasPassword`） | パスワード値そのものは返さない |
| `addStudent` | T | `name?, number?`（どちらか必須） | | |
| `removeStudent` | T | `name`（識別子） | | 回答データは残る |
| `resetStudentPassword` | T | `name` | | 空にする＝本人が再登録 |
| `setStudentPassword` | T | `name, newPassword` | | 教師が直接指定 |

## 5. フロントエンド設計メモ

- **単一の `state` オブジェクト＋全画面再描画方式**（`render()` が `innerHTML` を組み直す素朴なSPA）。イベントは `onclick` 属性でグローバル関数を呼びます。
- **認証情報の保持**：教師は `state.teacherPassword`、生徒は `state.studentPassword` にログイン時のパスワードを保持し、以降の要認証アクション（教師系全般、生徒は `getMyRecords` / `submitReflection`）に毎回添えて送ります。GAS側がセッションを持たない毎回照合方式のためで、`handleLogout` で両方クリアします。リロードするとメモリごと消えるため再ログインになります。
- **非同期ハンドラの規約**：`state.busy = true; render();` → try/catch → `finally{ state.busy = false; render(); }`。`finally` の `render()` を忘れると「読み込み中…」で固まります（過去に実際に発生）。
- **通信削減の方針**：ログイン応答に授業一覧（生徒はさらに記録）を同梱／書き込み成功後は再取得せずローカルのstateを直接更新（授業作成・公開切替・評価保存・生徒管理）。応答に同梱データが無い場合は個別取得にフォールバックし、フロントとGASのバージョンずれでも壊れないようにしています。
- **`Promise.allSettled`**：複数の並列取得は1つの失敗が他を巻き込まないようにallSettledを使います（例：生徒管理タブの 名簿＋テーマ＋トークン確認）。
- **モーダル**：高さが変動する「テーマ」「評価まとめ」「削除した授業」は `.modal-overlay.top-aligned` で上端固定（中央揃えだとタブ切替時に見出しが上下に踊るため）。これらのモーダル表示中はグローバルの読み込みオーバーレイを抑制し（`modalHandlesOwnLoading`）、モーダル内のインライン表示に任せます。
- **削除の扱い（論理削除）**：授業の削除は物理削除ではなく「削除済み」列のフラグ立てです。生徒側の2経路（`getLessonsList`＝「授業」タブ、`getMyRecordsList`＝「きろくを見る」）に加え、教師側の通常一覧・テーマ別モーダル・評価まとめからも一貫して除外し、教師は「削除した授業」モーダル（`getDeletedLessons`）でのみ確認・復活（`restoreLesson`）・完全削除（`purgeLesson`）します。`getMyRecordsList` は「削除済みフラグ」に加えて「対応する授業行が存在しないレコード」も除外するため、完全削除された授業の回答も生徒側には出ません（以前の `(削除された授業)` フォールバック表示は生徒側では実質使われません）。復活の一貫性のため、この除外方針は共用関数側にまとめています。
- **作成時刻の表示**：授業一覧カードの日付欄に「作成 HH:MM」を併記します。これは授業ID（`L<epoch millis>`）からフロント側で算出（`creationTimeFromLessonId`）しており、シートに時刻列は持ちません。過去データにもそのまま出ますが、これは「日付」列（先生が選んだ授業日）とは別物である点に注意。
- **カードの折りたたみ**：教師の提出状況カード（`state.expandedResponses`）に加え、生徒の「きろくを見る」も既定で畳んだ状態にし、`state.expandedRecords`（`lessonId` キー）で開閉します。「きろくを見る」タブを開くたびに `expandedRecords` をリセットして全カードを畳みます。
- **テーマ変更UI**：授業一覧の各カードのテーマは、他タブのタグ（`.theme-chip`）に寄せた `<select>` で、ラベルの右に横並び（`.lesson-theme-row`）。現在のテーマがテーマ一覧に無い（手動編集された旧データ等）場合は先頭に補完して選択状態を保ちます。
- **レーダーチャート**：`buildRadarSvg(categories, values, maxValue)` が素のSVG文字列を生成。頂点数はテーマ数に応じて可変、目盛りは1〜10全段階に点線円を描画します。
- **生徒モード**：`index.html#api=<encodeURIComponent(execURL)>&t=<token>` のハッシュで開くと接続画面・教師UIを出さず生徒ログインのみ表示。ローカルファイル運用ではURL共有が意味を持たないため、教師画面では **URLではなく「接続コード」（`api=...&t=...` のテキスト）** を発行し、生徒は接続画面の「生徒の方はこちら」に貼り付けて接続します。
- **登録受付**：生徒管理タブの「生徒のパスワード登録受付」カードで `setRegistrationOpen` を呼びます。表示は `state.registrationOpen` と `state.registrationClosesAt` を見て、終了時刻を過ぎていれば画面上も「受付していません」に切り替わります（`isRegistrationOpenNow`）。生徒ログインは `checkStudentAccount` の `registrationOpen:false` を受けて `studentLoginStep='registrationClosed'` の案内画面を出し、「もう一度ためす」で同じ名前の確認をやり直します。
- **使い方モーダル**：先生・生徒のログイン後画面右上の「使い方」ボタンで `HELP_CONTENT`（先頭の設定値）を表示します。説明文を変えるときは `HELP_CONTENT` だけを編集します。

## 6. 開発の流れ

1. `Code.gs` を修正 → GASエディタに貼り付けて保存
2. **「デプロイを管理」→ 編集（鉛筆）→ バージョン「新しいバージョン」→ デプロイ**
   - 保存しただけでは反映されません。「不明な action です」という既知エラーの原因は、ほぼ再デプロイ漏れです。
3. `index.html` を差し替えてブラウザで開く

デバッグ時は exec URL に直接POSTして `{ok:false, error}` の中身を見るのが早いです。`action=getRoster` をトークンなしで叩いてエラーになることが、生徒トークン保護の動作確認になります。

## 7. 既知の制約

| 項目 | 内容 | 対応案 |
|---|---|---|
| レート制限が簡易 | IPアドレスがGASから取れないため、先生はアプリ全体・生徒は名前単位でカウント。接続コードを知る人は先生のログインを5分間ロックさせられる（メニューから即時解除可） | 自社サーバー移行時にIP単位の制限へ |
| 1シート=1クラス | 複数クラスはスプレッドシートを分ける運用 | クラスコードで接続先を切り替える仕組み |
| 先生パスワードのリセット直後 | 空に戻してから再設定までの間は誰でも初回設定できる | リセット後すぐに再設定する運用で対応 |
| 名簿から削除した生徒の回答 | 回答行はシートに残る（画面には出ない） | 仕様（誤削除時に記録を失わないため） |
| 旧形式データ | 平文パスワード・生徒ID列のない回答は新コードで使えない | 本番は新しいスプレッドシートから開始する前提（移行処理なし） |
| GASの応答速度 | 1リクエスト1秒前後が下限 | 根本対策は専用サーバーへの移行 |

## 8. 拡張のアイデア

- AIによる発問・コメント下書きの生成（Gemini API等）
- 授業中のリアルタイム進行（定期ポーリング等）
- 出版社サーバーへのバックエンド移行：フロントは「接続先URLを差し替えるだけ」で移行できるよう、API境界（本書4章）を維持したまま実装を置き換える設計を推奨
