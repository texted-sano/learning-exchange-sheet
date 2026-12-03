/**
 * 学習交流シート バックエンド
 * ------------------------------------------------------
 * このスクリプトは、Googleスプレッドシートに「コンテナバインド」して使います。
 * 教科書アプリ側（フロントエンド）は、このスクリプトを「ウェブアプリ」として
 * デプロイしたURL（exec URL）に対してAPIリクエストを送り、データの読み書きを行います。
 *
 * できること
 *  - 生徒が、公開された授業に対して「ふりかえり」を入力・保存する
 *  - 教員が、生徒の入力内容を一覧で確認し、コメント・10段階評価・いいねをつけて保存する
 *  - 生徒が、後日「きろくを見る」で自分の過去の入力＋先生のコメント等を見返す
 *  - 生徒は、先生が「登録受付」をONにしている間だけ初回パスワード登録ができ、
 *    以降は名前＋パスワードでログインする
 *
 * 使い方（概要）
 *  1. 新しいGoogleスプレッドシートを作成する
 *  2. 拡張機能 > Apps Script を開き、このファイルの内容を貼り付けて保存する
 *  3. スプレッドシートをリロードすると「学習交流シート」メニューが出るので
 *     「シートを初期化」を実行する（設定/名簿/授業/回答/テーマシートが作られる）
 *  4. Apps Scriptエディタの「デプロイ」>「新しいデプロイ」>
 *     種類「ウェブアプリ」を選び、
 *       - 実行するユーザー: 自分
 *       - アクセスできるユーザー: 全員
 *     でデプロイする
 *  5. 発行されたウェブアプリURL（.../exec）を、index.html の
 *     「接続先URL」欄に入力し、先生用パスワードを設定する
 *  6. クラス名・名簿はアプリの画面から登録する
 *
 * 注意：コードを書き換えたあとは、毎回「デプロイを管理」>「編集」>
 *      「新しいバージョン」でデプロイし直さないと変更が反映されません。
 *
 * セキュリティ：
 *  - スプレッドシートは誰にも共有しないこと（共有設定は「制限付き」のまま）。
 *    生徒の操作はすべてこのスクリプトが先生の権限で代行するため、共有は不要です。
 *  - パスワードはソルト付きSHA-256のハッシュで保存し、平文は保存しません。
 *  - パスワードを忘れた場合は、メニュー「先生のパスワードをリセット」で再設定できます。
 */

const SHEET_SETTINGS = '設定';
const SHEET_ROSTER = '名簿';
const SHEET_LESSONS = '授業';
const SHEET_RESPONSES = '回答';
const SHEET_THEMES = 'テーマ';
const SETTING_STUDENT_TOKEN = '生徒用トークン';
const SETTING_TEACHER_PASSWORD = '教師パスワード';
const SETTING_REGISTRATION_UNTIL = '生徒登録受付終了';
const SETTING_DISPLAY_MODE = '表示方法(本名/番号/匿名)';
const DISPLAY_MODES = ['本名', '番号', '匿名'];
const DEFAULT_THEMES = ['平和', '命', '多様性', '災害', '家族'];

const ROSTER_HEADERS = ['出席番号', '生徒名', 'パスワード', '生徒ID'];
const LESSON_HEADERS = ['授業ID', '日付', 'タイトル', '発問', '公開', 'テーマ', 'お気に入り', '削除済み'];
const RESPONSE_HEADERS = [
  '回答ID', '授業ID', '授業タイトル', '出席番号', '生徒名', '回答内容',
  '提出日時', '教師コメント', 'コメント日時', '評価', 'いいね', '生徒ID',
];

const TEACHER_PASSWORD_MIN_LENGTH = 8;
const STUDENT_PASSWORD_MIN_LENGTH = 4;
const REGISTRATION_WINDOW_MINUTES = 60;
const WRITE_LOCK_TIMEOUT_MS = 10000;
const TEACHER_LOGIN_BUCKET = 'teacherLogin';

// この実行（1回のリクエスト）がすでに持っているスクリプトロック。
// 書き込み系の処理の中から ensureRosterIds が呼ばれたとき、二重に取らないために使う
let HELD_LOCK = null;

const WRITE_ACTIONS = [
  'registerStudentPassword', 'registerTeacherPassword', 'updateTeacherSettings',
  'getStudentToken', 'setRegistrationOpen',
  'createLesson', 'setLessonPublished', 'setLessonTheme', 'setLessonFavorite',
  'deleteLesson', 'restoreLesson', 'purgeLesson', 'addTheme', 'removeTheme',
  'submitReflection', 'saveComment',
  'addStudent', 'removeStudent', 'resetStudentPassword', 'setStudentPassword',
];

// ============================================================
// 初期化（スプレッドシートのメニューから実行する）
// ============================================================

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('学習交流シート')
    .addItem('シートを初期化', 'initializeSheets')
    .addItem('初期テンプレートに戻す', 'restoreTemplate')
    .addSeparator()
    .addItem('先生ログインのロックを解除', 'unlockTeacherLogin')
    .addItem('先生のパスワードをリセット', 'resetTeacherPassword')
    .addToUi();
}

// 先生ログインの一時ロックを解除する（スプレッドシートのメニューから実行する）
function unlockTeacherLogin() {
  clearRateLimit(TEACHER_LOGIN_BUCKET);
  SpreadsheetApp.getUi().alert('先生ログインのロックを解除しました。アプリからログインできます。');
}

// 先生のパスワードを空に戻す（スプレッドシートのメニューから実行する）
function resetTeacherPassword() {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.alert(
    '先生のパスワードをリセットします。\n' +
    'リセット後、アプリを開くと新しいパスワードの設定画面が表示されます。\n' +
    'リセットしたら、すぐにアプリを開いて新しいパスワードを設定してください。\n\n' +
    'リセットしますか？',
    ui.ButtonSet.YES_NO
  );
  if (answer !== ui.Button.YES) return;
  setSettingValue(SETTING_TEACHER_PASSWORD, '');
  clearRateLimit(TEACHER_LOGIN_BUCKET);
  ui.alert('先生のパスワードをリセットしました。アプリを開いて新しいパスワードを設定してください。');
}

// すべてのシートを空の状態に戻す（スプレッドシートのメニューから実行する）
function initializeSheets() {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.alert(
    '【確認】シートを初期化します',
    'すべてのシートの内容を消して、空の状態に戻します。\n\n' +
    '・名簿（生徒の名前とパスワード）\n' +
    '・授業\n' +
    '・生徒の回答、先生の評価とコメント\n' +
    '・設定（クラス名、担任名、先生のパスワード、接続コード）\n\n' +
    'テーマは最初の5つ（平和・命・多様性・災害・家族）に戻ります。\n' +
    '消した内容は元に戻せません。本当に実行しますか？',
    ui.ButtonSet.YES_NO
  );
  if (answer !== ui.Button.YES) {
    ui.alert('初期化を中止しました。');
    return;
  }
  resetAllSheets(DEFAULT_THEMES);
  ui.alert(
    '初期化が完了しました。\n' +
    'アプリを開くと、先生のパスワードを設定する画面が表示されます。\n' +
    '（このスプレッドシートは誰にも共有しないでください）'
  );
}

// ダミーの6年2組のデータが入った「初期テンプレート」の状態に戻す（スプレッドシートのメニューから実行する）
function restoreTemplate() {
  const ui = SpreadsheetApp.getUi();
  const answer = ui.alert(
    '【確認】初期テンプレートに戻します',
    'すべてのシートの内容を消して、見本のデータ（6年2組・生徒30人・授業5つ・回答のサンプル）が入った状態に戻します。\n\n' +
    '今入っている名簿・授業・回答・設定（先生のパスワード、接続コードを含む）はすべて消え、元に戻せません。\n' +
    '本当に実行しますか？',
    ui.ButtonSet.YES_NO
  );
  if (answer !== ui.Button.YES) {
    ui.alert('初期テンプレートへの復元を中止しました。');
    return;
  }
  resetAllSheets(TEMPLATE_DATA.themes);
  writeTemplateData();
  ui.alert(
    '初期テンプレートに戻しました。\n' +
    '実際の授業で使うときは、メニューの「シートを初期化」で見本のデータを消してから使い始めてください。'
  );
}

function getOrCreateSheet(ss, name) {
  return ss.getSheetByName(name) || ss.insertSheet(name);
}

function resetSheet(sheet, headers) {
  sheet.clear();
  sheet.getRange(1, 1, sheet.getMaxRows(), sheet.getMaxColumns()).clearDataValidations();
  sheet.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sheet.setFrozenRows(1);
}

function settingsRows(values) {
  const v = values || {};
  return [
    ['クラス名', v.className || '', 'アプリの画面に表示されるクラス名です。アプリの「設定」タブからも変更できます。'],
    ['担任名', v.teacherName || '', 'アプリの画面に表示される先生の名前です。アプリの「設定」タブからも変更できます。'],
    [SETTING_TEACHER_PASSWORD, '', '先生のパスワードを読み取れない形に変換した値です。直接入力しないでください。変更はアプリの「設定」タブで、忘れたときはメニュー「先生のパスワードをリセット」で行います。'],
    [SETTING_DISPLAY_MODE, v.displayMode || DISPLAY_MODES[0], '生徒の表示方法（本名／番号／匿名）をプルダウンで選びます。※現在のアプリの画面には反映されません（今後の機能のための設定です）。'],
    [SETTING_STUDENT_TOKEN, '', '接続コードのもとになる合言葉です。アプリの「生徒管理」タブで発行・再発行します。直接入力しないでください。'],
    [SETTING_REGISTRATION_UNTIL, '', '生徒のパスワード登録受付が終わる時刻です（アプリが自動で記録します）。直接入力しないでください。'],
  ];
}

// 5つのシートを見出しだけの状態に戻し、設定と指定したテーマを書き込む
function resetAllSheets(themes) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const settings = getOrCreateSheet(ss, SHEET_SETTINGS);
  resetSheet(settings, ['設定項目', '値', '説明']);
  const rows = settingsRows();
  settings.getRange(2, 1, rows.length, 3).setValues(rows);
  applySettingsFormat(settings);

  const roster = getOrCreateSheet(ss, SHEET_ROSTER);
  resetSheet(roster, ROSTER_HEADERS);
  roster.setColumnWidth(1, 90);
  roster.setColumnWidth(2, 160);
  roster.setColumnWidth(3, 160);
  roster.setColumnWidth(4, 160);

  const lessons = getOrCreateSheet(ss, SHEET_LESSONS);
  resetSheet(lessons, LESSON_HEADERS);
  lessons.setColumnWidths(1, LESSON_HEADERS.length, 140);
  lessons.setColumnWidth(3, 220);
  lessons.setColumnWidth(4, 360);

  const themeSheet = getOrCreateSheet(ss, SHEET_THEMES);
  resetSheet(themeSheet, ['テーマ']);
  if (themes && themes.length > 0) {
    themeSheet.getRange(2, 1, themes.length, 1).setValues(themes.map((t) => [t]));
  }
  themeSheet.setColumnWidth(1, 160);

  const responses = getOrCreateSheet(ss, SHEET_RESPONSES);
  resetSheet(responses, RESPONSE_HEADERS);
  responses.setColumnWidths(1, RESPONSE_HEADERS.length, 120);
  responses.setColumnWidth(3, 200);
  responses.setColumnWidth(4, 80);
  responses.setColumnWidth(6, 360);
  responses.setColumnWidth(8, 280);

  clearRateLimit(TEACHER_LOGIN_BUCKET);
}

function applySettingsFormat(sheet) {
  sheet.setColumnWidth(1, 200);
  sheet.setColumnWidth(2, 200);
  sheet.setColumnWidth(3, 520);
  sheet.getRange(2, 3, sheet.getMaxRows() - 1, 1).setWrap(true);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === SETTING_DISPLAY_MODE) {
      const rule = SpreadsheetApp.newDataValidation()
        .requireValueInList(DISPLAY_MODES, true)
        .setAllowInvalid(false)
        .build();
      sheet.getRange(i + 1, 2).setDataValidation(rule);
    }
  }
}

// ============================================================
// 初期テンプレートの見本データ
// ============================================================

const TEMPLATE_DATA = {
  className: '6年2組',
  teacherName: '山田太郎',
  displayMode: '本名',
  themes: ['平和', '多様性', '災害', '家族', '命'],
  students: [
    '青木 さくら', '石川 はると', '上田 ゆい', '遠藤 そうた', '大野 みお',
    '加藤 れん', '木村 あおい', '工藤 ゆうと', '小林 ひなた', '斉藤 けんた',
    '佐々木 りこ', '清水 だいき', '鈴木 ほのか', '高橋 しょう', '田中 めい',
    '千葉 こうき', '土屋 ゆな', '中村 りく', '西田 あかり', '野口 たける',
    '橋本 ことね', '林 そうま', '原田 ちひろ', '藤井 かいと', '前田 まゆ',
    '松本 ゆうき', '三浦 あんな', '村上 たいが', '森 さき', '山口 はやと',
  ],
  lessons: [
    {
      date: '2026-10-06', theme: '平和', favorite: true, submitted: 16, commented: 12,
      title: '平和のために、わたしたちにできること',
      question: '平和な毎日を守るために、自分にできることは何だと思いますか？',
      answers: [
        'けんかをしたときに、相手の話を最後まで聞くことが、小さな平和につながると思いました。',
        '戦争の話を聞いて、今の生活が当たり前ではないと分かりました。家族や友だちを大切にしたいです。',
        'こまっている人がいたら声をかけることが、自分にできる平和だと思います。',
        '悪口を言わないことから始めたいです。言葉で人をきずつけることも争いだと思いました。',
        '世界のニュースをもっと知りたいと思いました。知ることが平和の一歩だと思います。',
        '意見がちがっても、話し合って決めることを大切にしたいです。',
        'おじいちゃんに戦争のころの話を聞いてみたいと思いました。',
        'クラスでだれかが一人になっていたら、さそうようにしたいです。',
      ],
    },
    {
      date: '2026-10-20', theme: '多様性', favorite: false, submitted: 15, commented: 10,
      title: 'ちがいを認め合うクラス',
      question: '自分とちがう考えの人と出会ったとき、どんなことを大切にしたいですか？',
      answers: [
        'ちがう意見を聞くと、自分では気づかなかったことが分かるので、まず聞くことを大切にしたいです。',
        '「なんで？」と思ったときに、すぐに否定しないで理由を聞いてみたいです。',
        '一人ひとり得意なことがちがうから、クラスはおもしろいのだと思いました。',
        '自分の考えも言いながら、相手の考えも大事にできる人になりたいです。',
        '外国から来た友だちの話を聞いて、知らない文化がたくさんあると思いました。',
        'ちがうことは悪いことではなく、ちがうからこそ助け合えると思います。',
        '自分とちがう考えでも、相手の気持ちを想像してみたいです。',
      ],
    },
    {
      date: '2026-11-04', theme: '災害', favorite: false, submitted: 14, commented: 9,
      title: '地震が起きたらどうする？',
      question: '災害が起きたとき、自分や家族を守るためにできることは何ですか？',
      answers: [
        '家族と集まる場所を決めておくことが大切だと思いました。今日、家で話し合います。',
        'まずは自分の身を守ること。机の下にもぐるなど、学校で習ったことを思い出したいです。',
        '非常用のリュックに何が入っているか、家で確認してみようと思います。',
        '小さい子やお年寄りがいたら、声をかけて一緒に避難したいです。',
        'ひなん所の場所を地図で調べてみたら、思っていたより遠かったです。',
        'あわてないために、ふだんから訓練を本気でやることが大事だと思いました。',
        '水や食べ物をどれくらい用意すればいいか、家族で考えたいです。',
      ],
    },
    {
      date: '2026-11-17', theme: '家族', favorite: true, submitted: 15, commented: 8,
      title: '家族のありがとう',
      question: '家族に「ありがとう」を伝えたい場面を思い出して書きましょう。',
      answers: [
        '毎朝お弁当を作ってくれるお母さんに、ありがとうと伝えたいです。',
        'サッカーの試合に負けたとき、お父さんがはげましてくれたことがうれしかったです。',
        '妹が熱を出したとき、おばあちゃんが夜までそばにいてくれました。',
        '宿題を教えてくれたお兄ちゃんに、ちゃんとお礼を言えていなかったので伝えたいです。',
        'いつも話を聞いてくれる家族に、今日はありがとうと言ってみます。',
        '仕事でつかれているのに、休みの日に公園に連れて行ってくれたことに感謝しています。',
        '家族がいるから、安心して学校に来られるのだと思いました。',
      ],
    },
    {
      date: '2026-11-30', theme: '命', favorite: false, submitted: 12, commented: 3,
      title: '命のつながり',
      question: '命がつながっていることを感じた経験や、考えたことを書きましょう。',
      answers: [
        '家で飼っているメダカに赤ちゃんが生まれて、命がつながっていると感じました。',
        'ひいおばあちゃんの写真を見て、自分がいるのはたくさんの人のおかげだと思いました。',
        'ご飯を食べるときの「いただきます」は、命をいただくという意味だと知りました。',
        '自分の命も、友だちの命も、同じように大切にしたいです。',
        '弟が生まれたとき、小さな手をにぎって、命ってすごいと思いました。',
        '植物を育てて、命は毎日少しずつ変わっていくのだと気づきました。',
      ],
    },
  ],
  comments: [
    '自分の言葉でしっかり考えられていますね。',
    'とても大切な気づきです。ぜひ続けてみてください。',
    '具体的な場面が書かれていて、気持ちがよく伝わります。',
    '友だちの意見にもふれていて、考えが深まっていますね。',
    '行動につなげようとしているところがすばらしいです。',
    'この気づきを、ぜひ家族にも話してみてください。',
    'もう少し理由をくわしく書けると、さらによくなります。',
    '前回よりも考えが広がっていますね。',
  ],
};

function seededRandom(seed) {
  let x = seed;
  return function () {
    x = (x * 16807) % 2147483647;
    return x / 2147483647;
  };
}

function jstDate(dateStr, hour, minute) {
  const pad = (n) => ('0' + n).slice(-2);
  return new Date(dateStr + 'T' + pad(hour) + ':' + pad(minute) + ':00+09:00');
}

// 初期テンプレートの見本データを書き込む（resetAllSheets の直後に呼ぶ）
function writeTemplateData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const data = TEMPLATE_DATA;
  const random = seededRandom(20261201);

  setSettingValues({
    'クラス名': toCellText(data.className),
    '担任名': toCellText(data.teacherName),
  });
  setSettingValue(SETTING_DISPLAY_MODE, data.displayMode);

  const students = data.students.map((name, i) => ({
    number: String(i + 1),
    name: name,
    id: newStudentId(),
  }));
  ss.getSheetByName(SHEET_ROSTER)
    .getRange(2, 1, students.length, ROSTER_HEADERS.length)
    .setValues(students.map((st) => [toCellText(st.number), toCellText(st.name), '', st.id]));

  const lessonRows = [];
  const responseRows = [];
  data.lessons.forEach((lesson, lessonIndex) => {
    const lessonId = 'L' + jstDate(lesson.date, 9, 0).getTime();
    lessonRows.push([
      lessonId, lesson.date, toCellText(lesson.title), toCellText(lesson.question),
      true, toCellText(lesson.theme), lesson.favorite, false,
    ]);

    const order = students.map((st, i) => ({ i: i, r: random() }))
      .sort((a, b) => a.r - b.r)
      .slice(0, lesson.submitted)
      .map((o) => o.i)
      .sort((a, b) => a - b);

    order.forEach((studentIndex, k) => {
      const st = students[studentIndex];
      const submittedAt = jstDate(lesson.date, 15, 10 + k * 2);
      const hasComment = k < lesson.commented;
      const commentText = hasComment ? data.comments[(lessonIndex * 3 + k) % data.comments.length] : '';
      const rating = hasComment ? 6 + Math.floor(random() * 5) : '';
      const liked = hasComment ? random() < 0.4 : false;
      responseRows.push([
        'R' + submittedAt.getTime() + '_' + st.id.slice(-6),
        lessonId,
        toCellText(lesson.title),
        toCellText(st.number),
        toCellText(st.name),
        toCellText(lesson.answers[(k + lessonIndex) % lesson.answers.length]),
        submittedAt,
        toCellText(commentText),
        hasComment ? jstDate(lesson.date, 17, 30) : '',
        rating,
        liked,
        st.id,
      ]);
    });
  });

  ss.getSheetByName(SHEET_LESSONS)
    .getRange(2, 1, lessonRows.length, LESSON_HEADERS.length)
    .setValues(lessonRows);
  ss.getSheetByName(SHEET_RESPONSES)
    .getRange(2, 1, responseRows.length, RESPONSE_HEADERS.length)
    .setValues(responseRows);
}

// ============================================================
// リクエストの受け口
// ============================================================

function doGet(e) {
  return handleRequest(e);
}

function doPost(e) {
  return handleRequest(e);
}

function handleRequest(e) {
  let params = {};
  try {
    if (e.postData && e.postData.contents) {
      // フロントエンドは text/plain で JSON 文字列を送ってくる
      // （プリフライトを発生させないための工夫）
      params = JSON.parse(e.postData.contents);
    } else if (e.parameter) {
      params = e.parameter;
    }

    const action = params.action;
    let result;
    let lock = null;

    if (WRITE_ACTIONS.indexOf(action) !== -1) {
      lock = LockService.getScriptLock();
      if (!lock.tryLock(WRITE_LOCK_TIMEOUT_MS)) {
        throw new Error('ただいま混み合っています。少し待ってから、もう一度お試しください。');
      }
      HELD_LOCK = lock;
    }

    try {
      result = dispatchAction(action, params);
    } finally {
      if (lock) lock.releaseLock();
      HELD_LOCK = null;
    }

    return jsonOutput(Object.assign({ ok: true }, result));
  } catch (err) {
    return jsonOutput({ ok: false, error: String(err.message || err) });
  }
}

function dispatchAction(action, params) {
  let result;
  switch (action) {
    case 'ping':
      result = actionPing();
      break;
    case 'getRoster':
      result = actionGetRoster(params);
      break;
    case 'checkStudentAccount':
      result = actionCheckStudentAccount(params);
      break;
    case 'registerStudentPassword':
      result = actionRegisterStudentPassword(params);
      break;
    case 'studentLogin':
      result = actionStudentLogin(params);
      break;
    case 'teacherLogin':
      result = actionTeacherLogin(params);
      break;
    case 'registerTeacherPassword':
      result = actionRegisterTeacherPassword(params);
      break;
    case 'updateTeacherSettings':
      result = actionUpdateTeacherSettings(params);
      break;
    case 'getStudentToken':
      result = actionGetStudentToken(params);
      break;
    case 'getStudentTokenStatus':
      result = actionGetStudentTokenStatus(params);
      break;
    case 'getRegistrationStatus':
      result = actionGetRegistrationStatus(params);
      break;
    case 'setRegistrationOpen':
      result = actionSetRegistrationOpen(params);
      break;
    case 'getLessons':
      result = actionGetLessons(params);
      break;
    case 'createLesson':
      result = actionCreateLesson(params);
      break;
    case 'setLessonPublished':
      result = actionSetLessonPublished(params);
      break;
    case 'setLessonTheme':
      result = actionSetLessonTheme(params);
      break;
    case 'setLessonFavorite':
      result = actionSetLessonFavorite(params);
      break;
    case 'deleteLesson':
      result = actionDeleteLesson(params);
      break;
    case 'restoreLesson':
      result = actionRestoreLesson(params);
      break;
    case 'purgeLesson':
      result = actionPurgeLesson(params);
      break;
    case 'getDeletedLessons':
      result = actionGetDeletedLessons(params);
      break;
    case 'getThemes':
      result = actionGetThemes(params);
      break;
    case 'addTheme':
      result = actionAddTheme(params);
      break;
    case 'removeTheme':
      result = actionRemoveTheme(params);
      break;
    case 'getAllResponsesForStudent':
      result = actionGetAllResponsesForStudent(params);
      break;
    case 'getThemeEvaluationSummary':
      result = actionGetThemeEvaluationSummary(params);
      break;
    case 'submitReflection':
      result = actionSubmitReflection(params);
      break;
    case 'getResponsesForLesson':
      result = actionGetResponsesForLesson(params);
      break;
    case 'saveComment':
      result = actionSaveComment(params);
      break;
    case 'getMyRecords':
      result = actionGetMyRecords(params);
      break;
    case 'getRosterAdmin':
      result = actionGetRosterAdmin(params);
      break;
    case 'addStudent':
      result = actionAddStudent(params);
      break;
    case 'removeStudent':
      result = actionRemoveStudent(params);
      break;
    case 'resetStudentPassword':
      result = actionResetStudentPassword(params);
      break;
    case 'setStudentPassword':
      result = actionSetStudentPassword(params);
      break;
    default:
      throw new Error('不明な action です: ' + action);
  }
  return result;
}

function jsonOutput(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(
    ContentService.MimeType.JSON
  );
}

// ============================================================
// シート読み書きの共通ヘルパー
// ============================================================

function getSheet(name) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(name);
  if (!sheet) {
    throw new Error(
      'シート「' + name + '」が見つかりません。スプレッドシートのメニューから' +
      '「学習交流シート > シートを初期化」を実行してください。'
    );
  }
  return sheet;
}

function sheetToObjects(sheet) {
  const data = sheet.getDataRange().getValues();
  if (data.length < 2) return [];
  const headers = data[0];
  return data
    .slice(1)
    .filter((row) => row.some((cell) => cell !== '' && cell !== null))
    .map((row) => {
      const obj = {};
      headers.forEach((h, i) => (obj[h] = row[i]));
      return obj;
    });
}

function getSettingsMap() {
  const sheet = getSheet(SHEET_SETTINGS);
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return {};
  const data = sheet.getRange(2, 1, lastRow - 1, 2).getValues();
  const map = {};
  data.forEach((row) => {
    if (row[0]) map[row[0]] = row[1];
  });
  return map;
}

// ----- ごく簡易なレート制限（総当たり攻撃対策） -----
// 注：Apps Scriptの doGet/doPost からは呼び出し元のIPアドレスが取得できないため、
// 教師ログインは「アプリ全体」、生徒ログイン／登録は「名前ごと」にカウントする簡易版です。
// ロックされても既存データの破壊・流出は起きません（新たな照合・登録だけを一時停止します）。

function checkRateLimit(bucket) {
  const cache = CacheService.getScriptCache();
  if (cache.get(bucket + '_lock')) {
    throw new Error(
      '試行回数が多いため、しばらく時間（数分程度）をおいてからやり直してください。'
    );
  }
}

function recordFailedAttempt(bucket, maxAttempts, lockSeconds) {
  const cache = CacheService.getScriptCache();
  const countKey = bucket + '_count';
  const count = Number(cache.get(countKey) || '0') + 1;
  if (count >= maxAttempts) {
    cache.put(bucket + '_lock', '1', lockSeconds);
    cache.remove(countKey);
  } else {
    cache.put(countKey, String(count), lockSeconds);
  }
}

function clearRateLimit(bucket) {
  const cache = CacheService.getScriptCache();
  cache.remove(bucket + '_count');
  cache.remove(bucket + '_lock');
}

function checkTeacherPassword(params) {
  const MAX_ATTEMPTS = 5;
  const LOCK_SECONDS = 300; // 5分

  checkRateLimit(TEACHER_LOGIN_BUCKET);

  const settings = getSettingsMap();
  const stored = settings[SETTING_TEACHER_PASSWORD];
  if (!hasPasswordValue(stored)) {
    throw new Error('先生のパスワードが設定されていません。アプリを開き直して設定してください。');
  }
  if (!params.password || !verifyPassword(params.password, stored)) {
    recordFailedAttempt(TEACHER_LOGIN_BUCKET, MAX_ATTEMPTS, LOCK_SECONDS);
    throw new Error('教師パスワードが正しくありません');
  }
  clearRateLimit(TEACHER_LOGIN_BUCKET);
  return settings;
}

// 生徒用トークンの照合（生徒系アクション共通）
function checkStudentToken(params) {
  const settings = getSettingsMap();
  const token = String(settings[SETTING_STUDENT_TOKEN] || '');
  if (!token || String(params.token || '') !== token) {
    throw new Error('生徒用URLが無効です。教師に確認してください。');
  }
}

// 生徒本人の照合（名前＋パスワードが名簿と一致するか）。一致した名簿の行を返す
function verifyStudentLogin(name, password) {
  if (!name) throw new Error('生徒名が必要です');
  if (!password) throw new Error('パスワードを入力してください');

  const bucket = 'studentLogin_' + name;
  const MAX_ATTEMPTS = 6;
  const LOCK_SECONDS = 300;

  checkRateLimit(bucket);

  const entry = findRosterEntry(name);
  if (!entry) throw new Error('名簿に見つかりません');

  if (!hasPasswordValue(entry.password)) {
    throw new Error('まだパスワードが設定されていません。先にパスワード登録を行ってください。');
  }
  if (!verifyPassword(password, entry.password)) {
    recordFailedAttempt(bucket, MAX_ATTEMPTS, LOCK_SECONDS);
    throw new Error('パスワードが正しくありません');
  }
  clearRateLimit(bucket);
  return entry;
}

// 個人データ系アクション共通の本人照合（studentName＋password）
function checkStudentPassword(params) {
  const name = params.studentName && String(params.studentName).trim();
  return verifyStudentLogin(name, params.password);
}

function setSettingValue(key, value) {
  const sheet = getSheet(SHEET_SETTINGS);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === key) {
      sheet.getRange(i + 1, 2).setValue(value);
      return;
    }
  }
  sheet.appendRow([key, value]);
}

// 複数の設定項目をまとめて書き込む（シートの読み込みを1回にまとめて高速化する）
function setSettingValues(updates) {
  const sheet = getSheet(SHEET_SETTINGS);
  const data = sheet.getDataRange().getValues();
  Object.keys(updates).forEach((key) => {
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === key) {
        sheet.getRange(i + 1, 2).setValue(updates[key]);
        return;
      }
    }
    sheet.appendRow([key, updates[key]]);
  });
}

// テーマシートが無い（旧スプレッドシート）場合は既定のテーマで自動作成する
function ensureThemeSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_THEMES);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_THEMES);
    sheet.getRange('A1').setValue('テーマ');
    sheet.getRange(2, 1, DEFAULT_THEMES.length, 1).setValues(DEFAULT_THEMES.map((t) => [t]));
  }
  return sheet;
}

function getThemeList() {
  const sheet = ensureThemeSheet();
  const data = sheet.getDataRange().getValues();
  return data
    .slice(1)
    .map((row) => String(row[0]).trim())
    .filter((t) => !!t);
}

// 授業シートに「テーマ」列が無い（旧スプレッドシート）場合は自動で追加する
function ensureLessonThemeColumn() {
  const sheet = getSheet(SHEET_LESSONS);
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  if (header.indexOf('テーマ') === -1) {
    sheet.getRange(1, lastCol + 1).setValue('テーマ');
  }
}

// 授業シートに「お気に入り」列が無い（旧スプレッドシート）場合は自動で追加する
function ensureLessonFavoriteColumn() {
  const sheet = getSheet(SHEET_LESSONS);
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  if (header.indexOf('お気に入り') === -1) {
    sheet.getRange(1, lastCol + 1).setValue('お気に入り');
  }
}

// 授業シートに「削除済み」列が無い（旧スプレッドシート）場合は自動で追加する
function ensureLessonDeletedColumn() {
  const sheet = getSheet(SHEET_LESSONS);
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  if (header.indexOf('削除済み') === -1) {
    sheet.getRange(1, lastCol + 1).setValue('削除済み');
  }
}

function formatDate(d) {
  if (Object.prototype.toString.call(d) === '[object Date]') {
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return d ? String(d) : '';
}

function formatDateTime(d) {
  if (Object.prototype.toString.call(d) === '[object Date]') {
    return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  }
  return d ? String(d) : '';
}

function isTrue(v) {
  return v === true || v === 'true' || v === 'TRUE' || v === '公開';
}

// 生徒の識別子（生徒名があれば生徒名、無ければ「出席番号＋番」）
function getStudentIdentifier(row) {
  const name = row['生徒名'] && String(row['生徒名']).trim();
  if (name) return name;
  const number = row['出席番号'] && String(row['出席番号']).trim();
  return number ? number + '番' : '';
}

function findRosterRowIndex(data, headers, identifier) {
  const nameCol = headers.indexOf('生徒名');
  const numberCol = headers.indexOf('出席番号');
  for (let i = 1; i < data.length; i++) {
    const row = { '生徒名': data[i][nameCol], '出席番号': data[i][numberCol] };
    if (getStudentIdentifier(row) === identifier) return i;
  }
  return -1;
}

// ----- パスワードのハッシュ化 -----

function bytesToHex(bytes) {
  return bytes.map((b) => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}

function digestPassword(salt, password) {
  const bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    salt + ':' + String(password),
    Utilities.Charset.UTF_8
  );
  return bytesToHex(bytes);
}

function hashPassword(password) {
  const salt = Utilities.getUuid().replace(/-/g, '');
  return 'sha256$' + salt + '$' + digestPassword(salt, password);
}

function verifyPassword(password, stored) {
  const parts = String(stored || '').split('$');
  if (parts.length !== 3 || parts[0] !== 'sha256') return false;
  return digestPassword(parts[1], password) === parts[2];
}

function hasPasswordValue(value) {
  return !!(value && String(value).trim());
}

function validatePasswordLength(password, minLength) {
  if (!password || String(password).length < minLength) {
    throw new Error('パスワードは' + minLength + '文字以上で設定してください');
  }
}

// ----- セルへの書き込み -----

// 入力された文字をそのまま文字として保存する（数式・数値・日付として解釈させない）
function toCellText(value) {
  const text = value === undefined || value === null ? '' : String(value);
  return text === '' ? '' : "'" + text;
}

// ----- 名簿（生徒ID） -----

function newStudentId() {
  return 'S' + Utilities.getUuid().replace(/-/g, '');
}

// 名簿シートに「生徒ID」列が無ければ追加し、IDが空の生徒にIDを振る
// （シートに直接貼り付けた生徒など）。
// 読み込み系の処理からも呼ばれるため、IDを付ける必要があるときだけ
// スクリプトロックを取り、ロックの中で名簿を読み直してから書き込む。
// こうしないと、貼り付け直後に大勢が同時に開いたとき、同じ生徒に
// 別々のIDが付け直され、その間の提出が見えなくなるおそれがある。
function ensureRosterIds() {
  const sheet = getSheet(SHEET_ROSTER);
  if (!rosterNeedsIds(sheet)) return sheet;

  let lock = null;
  if (!HELD_LOCK) {
    lock = LockService.getScriptLock();
    if (!lock.tryLock(WRITE_LOCK_TIMEOUT_MS)) {
      throw new Error('ただいま混み合っています。少し待ってから、もう一度お試しください。');
    }
  }
  try {
    assignMissingRosterIds(sheet);
  } finally {
    if (lock) lock.releaseLock();
  }
  return sheet;
}

// 「生徒ID」列が無い、またはIDが空の生徒がいるかどうか
function rosterNeedsIds(sheet) {
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const idCol = headers.indexOf('生徒ID');
  if (idCol === -1) return true;
  for (let i = 1; i < data.length; i++) {
    const id = data[i][idCol] !== undefined ? String(data[i][idCol]).trim() : '';
    if (!id && rosterRowIdentifier(data[i], headers)) return true;
  }
  return false;
}

// ロックを持った状態で呼ぶ：名簿を読み直し、IDが空の生徒にだけIDを振る
function assignMissingRosterIds(sheet) {
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  let idCol = header.indexOf('生徒ID');
  if (idCol === -1) {
    idCol = lastCol;
    sheet.getRange(1, idCol + 1).setValue('生徒ID');
  }

  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  let changed = false;
  const idColumn = [];
  for (let i = 1; i < data.length; i++) {
    let id = data[i][idCol] !== undefined ? String(data[i][idCol]).trim() : '';
    if (!id && rosterRowIdentifier(data[i], headers)) {
      id = newStudentId();
      changed = true;
    }
    idColumn.push([id]);
  }
  if (changed) {
    sheet.getRange(2, idCol + 1, idColumn.length, 1).setValues(idColumn);
  }
}

function rosterRowIdentifier(row, headers) {
  return getStudentIdentifier({
    '生徒名': row[headers.indexOf('生徒名')],
    '出席番号': row[headers.indexOf('出席番号')],
  });
}

// 名簿の中で、同じ識別子（同じ名前、または名前が空で同じ出席番号）が
// 2人以上いるものの一覧を返す
function findDuplicateIdentifiers(entries) {
  const counts = {};
  entries.forEach((e) => (counts[e.identifier] = (counts[e.identifier] || 0) + 1));
  return Object.keys(counts).filter((k) => counts[k] > 1);
}

function duplicateRosterError(identifier) {
  return new Error(
    '名簿に「' + identifier + '」が2人以上登録されています。' +
    '記録が混ざらないよう、先生が名簿を直すまでこの名前では使えません。先生に伝えてください。'
  );
}

function getRosterEntries() {
  const sheet = ensureRosterIds();
  return sheetToObjects(sheet)
    .map((o) => ({
      id: String(o['生徒ID'] || ''),
      identifier: getStudentIdentifier(o),
      number: o['出席番号'] !== undefined && o['出席番号'] !== null ? String(o['出席番号']) : '',
      hasName: !!(o['生徒名'] && String(o['生徒名']).trim()),
      name: o['生徒名'] ? String(o['生徒名']).trim() : '',
      password: o['パスワード'],
    }))
    .filter((e) => !!e.identifier);
}

// 名簿から1人を探す。同じ識別子が2人以上いるときは、記録が混ざらないよう
// エラーにする（シートに直接入力した場合は重複チェックが働かないため）
function findRosterEntry(identifier) {
  const matches = getRosterEntries().filter((e) => e.identifier === identifier);
  if (matches.length > 1) throw duplicateRosterError(identifier);
  return matches[0] || null;
}

// ----- 回答（生徒ID列） -----

// 回答シートに足りない列があれば末尾に追加し、列名→列番号（0始まり）の対応を返す
function ensureResponseColumns() {
  const sheet = getSheet(SHEET_RESPONSES);
  const lastCol = Math.max(sheet.getLastColumn(), 1);
  const header = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  const missing = RESPONSE_HEADERS.filter((h) => header.indexOf(h) === -1);
  if (missing.length > 0) {
    const start = header.filter((h) => h !== '' && h !== null).length;
    sheet.getRange(1, start + 1, 1, missing.length).setValues([missing]);
    missing.forEach((h, i) => (header[start + i] = h));
  }
  const cols = {};
  RESPONSE_HEADERS.forEach((h) => (cols[h] = header.indexOf(h)));
  cols.width = Math.max.apply(null, RESPONSE_HEADERS.map((h) => cols[h])) + 1;
  return cols;
}

function ensureResponseStudentIdColumn() {
  return ensureResponseColumns()['生徒ID'];
}

function findLessonTitle(lessonId) {
  const lesson = sheetToObjects(getSheet(SHEET_LESSONS)).find(
    (l) => String(l['授業ID']) === String(lessonId)
  );
  return lesson ? String(lesson['タイトル'] || '') : '';
}

// ----- 生徒の登録受付 -----

function getRegistrationUntil(settings) {
  const until = Number(settings[SETTING_REGISTRATION_UNTIL] || 0);
  return isNaN(until) ? 0 : until;
}

function isRegistrationOpen(settings) {
  return getRegistrationUntil(settings) > new Date().getTime();
}

// ============================================================
// 各アクション
// ============================================================

// 接続確認＋クラス名の取得（ログイン画面に表示する）
function actionPing() {
  const settings = getSettingsMap();
  return {
    className: settings['クラス名'] || '',
    teacherName: settings['担任名'] || '',
    hasTeacherPassword: hasPasswordValue(settings[SETTING_TEACHER_PASSWORD]),
  };
}

// 生徒ログイン画面の名前選択肢
function actionGetRoster(params) {
  checkStudentToken(params);
  const roster = getRosterEntries().map((e) => e.identifier);
  return { roster: roster };
}

// 選んだ生徒がパスワード登録済みかどうか、登録受付中かどうかを確認する
function actionCheckStudentAccount(params) {
  checkStudentToken(params);
  const name = params.name && String(params.name).trim();
  if (!name) throw new Error('名前を選んでください');

  const entry = findRosterEntry(name);
  if (!entry) throw new Error('名簿に見つかりません');

  return {
    hasPassword: hasPasswordValue(entry.password),
    registrationOpen: isRegistrationOpen(getSettingsMap()),
  };
}

// 初回パスワード登録（先生が登録受付中にしていて、パスワード列が空のときだけ成功する）
function actionRegisterStudentPassword(params) {
  checkStudentToken(params);
  const name = params.name && String(params.name).trim();
  if (!name) throw new Error('名前を選んでください');
  const password = params.password;
  validatePasswordLength(password, STUDENT_PASSWORD_MIN_LENGTH);

  if (!isRegistrationOpen(getSettingsMap())) {
    throw new Error('いまはパスワードの登録を受け付けていません。先生に「登録受付」を始めてもらってください。');
  }

  const bucket = 'studentRegister_' + name;
  checkRateLimit(bucket);

  const sheet = ensureRosterIds();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const pwCol = headers.indexOf('パスワード');
  if (pwCol === -1) throw new Error('名簿シートに「パスワード」列がありません');

  const sameCount = data.slice(1).filter((row) => rosterRowIdentifier(row, headers) === name).length;
  if (sameCount > 1) throw duplicateRosterError(name);

  const rowIndex = findRosterRowIndex(data, headers, name);
  if (rowIndex === -1) {
    recordFailedAttempt(bucket, 10, 600);
    throw new Error('名簿に見つかりません');
  }

  const existing = data[rowIndex][pwCol];
  if (hasPasswordValue(existing)) {
    throw new Error('すでにパスワードが設定されています。ログインからお試しください。');
  }

  sheet.getRange(rowIndex + 1, pwCol + 1).setValue(hashPassword(password));
  clearRateLimit(bucket);
  const studentId = String(data[rowIndex][headers.indexOf('生徒ID')]);
  return {
    studentName: name,
    lessons: getLessonsList('student'),
    records: getMyRecordsList(studentId),
  };
}

// 生徒ログイン（名前＋パスワード）
function actionStudentLogin(params) {
  checkStudentToken(params);
  const name = params.name && String(params.name).trim();
  if (!name) throw new Error('名前を選んでください');
  const entry = verifyStudentLogin(name, params.password);
  return {
    studentName: entry.identifier,
    lessons: getLessonsList('student'),
    records: getMyRecordsList(entry.id),
  };
}

// 教師ログイン（パスワード確認のみ。セッションは持たず、毎回パスワードを送る方式）
function actionTeacherLogin(params) {
  const settings = checkTeacherPassword(params);
  return {
    className: settings['クラス名'] || '',
    teacherName: settings['担任名'] || '',
    lessons: getLessonsList('teacher'),
    themes: getThemeList(),
  };
}

// 教師の初回パスワード登録（パスワードが未設定のときだけ成功する）
function actionRegisterTeacherPassword(params) {
  const password = params.password;
  validatePasswordLength(password, TEACHER_PASSWORD_MIN_LENGTH);
  const settings = getSettingsMap();
  if (hasPasswordValue(settings[SETTING_TEACHER_PASSWORD])) {
    throw new Error('すでにパスワードが設定されています。ログインからお試しください。');
  }
  setSettingValue(SETTING_TEACHER_PASSWORD, hashPassword(password));
  return {
    className: settings['クラス名'] || '',
    teacherName: settings['担任名'] || '',
    lessons: getLessonsList('teacher'),
    themes: getThemeList(),
  };
}

// 教師の設定（名前・クラス名・パスワード）を更新する
function actionUpdateTeacherSettings(params) {
  const settings = checkTeacherPassword(params);
  const updates = {};
  const result = { className: settings['クラス名'] || '', teacherName: settings['担任名'] || '' };
  if (params.teacherName !== undefined) {
    updates['担任名'] = toCellText(params.teacherName);
    result.teacherName = String(params.teacherName);
  }
  if (params.className !== undefined) {
    updates['クラス名'] = toCellText(params.className);
    result.className = String(params.className);
  }
  if (params.newPassword) {
    validatePasswordLength(params.newPassword, TEACHER_PASSWORD_MIN_LENGTH);
    updates[SETTING_TEACHER_PASSWORD] = hashPassword(params.newPassword);
  }
  if (Object.keys(updates).length > 0) {
    setSettingValues(updates);
  }
  return result;
}

// 生徒のパスワード登録受付の状態を返す（教師のみ）
function actionGetRegistrationStatus(params) {
  const settings = checkTeacherPassword(params);
  const open = isRegistrationOpen(settings);
  return { open: open, closesAt: open ? getRegistrationUntil(settings) : 0 };
}

// 生徒のパスワード登録受付を開始・終了する（教師のみ。開始から一定時間で自動終了）
function actionSetRegistrationOpen(params) {
  checkTeacherPassword(params);
  const open = isTrue(params.open);
  const closesAt = open ? new Date().getTime() + REGISTRATION_WINDOW_MINUTES * 60 * 1000 : 0;
  setSettingValue(SETTING_REGISTRATION_UNTIL, closesAt ? closesAt : '');
  return { open: open, closesAt: closesAt };
}

// 授業一覧の中身を組み立てる（teacher は全件、それ以外は公開済みのみ）
function getLessonsList(role) {
  ensureLessonThemeColumn();
  ensureLessonFavoriteColumn();
  ensureLessonDeletedColumn();
  const sheet = getSheet(SHEET_LESSONS);
  const objs = sheetToObjects(sheet);
  let lessons = objs
    .filter((o) => !isTrue(o['削除済み']))
    .map((o) => ({
      lessonId: String(o['授業ID']),
      date: formatDate(o['日付']),
      title: o['タイトル'] || '',
      question: o['発問'] || '',
      published: isTrue(o['公開']),
      theme: o['テーマ'] || '',
      favorite: isTrue(o['お気に入り']),
    }));
  if (role !== 'teacher') {
    lessons = lessons.filter((l) => l.published);
  }
  lessons.sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : 0));
  return lessons;
}

// 授業一覧（teacher は全件、student は公開済みのみ）
function actionGetLessons(params) {
  if (params.role === 'teacher') {
    checkTeacherPassword(params);
  } else {
    checkStudentToken(params);
  }
  return { lessons: getLessonsList(params.role) };
}

// 授業を新規作成（教師のみ）
function actionCreateLesson(params) {
  checkTeacherPassword(params);
  if (!params.title) throw new Error('タイトルを入力してください');
  if (!params.question) throw new Error('発問（ふりかえりの問い）を入力してください');

  ensureLessonThemeColumn();
  ensureLessonFavoriteColumn();
  ensureLessonDeletedColumn();
  const sheet = getSheet(SHEET_LESSONS);
  const lessonId = 'L' + new Date().getTime();
  const published = isTrue(params.published);
  sheet.appendRow([
    lessonId,
    params.date || formatDate(new Date()),
    toCellText(params.title),
    toCellText(params.question),
    published,
    toCellText(params.theme || ''),
    false,
    false,
  ]);
  return { lessonId: lessonId };
}

// 授業の公開／非公開を切り替える（教師のみ）
function actionSetLessonPublished(params) {
  checkTeacherPassword(params);
  if (!params.lessonId) throw new Error('授業IDが必要です');
  const sheet = getSheet(SHEET_LESSONS);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(params.lessonId)) {
      sheet.getRange(i + 1, 5).setValue(isTrue(params.published));
      return {};
    }
  }
  throw new Error('対象の授業が見つかりません');
}

// 授業のテーマを変更する（教師のみ）
function actionSetLessonTheme(params) {
  checkTeacherPassword(params);
  if (!params.lessonId) throw new Error('授業IDが必要です');
  const theme = params.theme ? String(params.theme).trim() : '';
  if (theme && getThemeList().indexOf(theme) === -1) {
    throw new Error('登録されていないテーマです');
  }
  ensureLessonThemeColumn();
  const sheet = getSheet(SHEET_LESSONS);
  const data = sheet.getDataRange().getValues();
  const themeCol = data[0].indexOf('テーマ');
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(params.lessonId)) {
      sheet.getRange(i + 1, themeCol + 1).setValue(toCellText(theme));
      return {};
    }
  }
  throw new Error('対象の授業が見つかりません');
}

// 授業のお気に入りを切り替える（教師のみ）
function actionSetLessonFavorite(params) {
  checkTeacherPassword(params);
  if (!params.lessonId) throw new Error('授業IDが必要です');
  ensureLessonFavoriteColumn();
  const sheet = getSheet(SHEET_LESSONS);
  const data = sheet.getDataRange().getValues();
  const favCol = data[0].indexOf('お気に入り');
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(params.lessonId)) {
      sheet.getRange(i + 1, favCol + 1).setValue(isTrue(params.favorite));
      return {};
    }
  }
  throw new Error('対象の授業が見つかりません');
}

// 授業を削除する（論理削除。スプレッドシートにはデータを残し「削除済み」フラグだけ付ける・教師のみ）
function actionDeleteLesson(params) {
  checkTeacherPassword(params);
  if (!params.lessonId) throw new Error('授業IDが必要です');
  ensureLessonDeletedColumn();
  const sheet = getSheet(SHEET_LESSONS);
  const data = sheet.getDataRange().getValues();
  const delCol = data[0].indexOf('削除済み');
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(params.lessonId)) {
      sheet.getRange(i + 1, delCol + 1).setValue(true);
      return {};
    }
  }
  throw new Error('対象の授業が見つかりません');
}

// 削除済みの授業を元に戻す（教師のみ）
function actionRestoreLesson(params) {
  checkTeacherPassword(params);
  if (!params.lessonId) throw new Error('授業IDが必要です');
  ensureLessonDeletedColumn();
  const sheet = getSheet(SHEET_LESSONS);
  const data = sheet.getDataRange().getValues();
  const delCol = data[0].indexOf('削除済み');
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(params.lessonId)) {
      sheet.getRange(i + 1, delCol + 1).setValue(false);
      return {};
    }
  }
  throw new Error('対象の授業が見つかりません');
}

// 授業をスプレッドシートから完全に削除する（元に戻せない・教師のみ。その授業への生徒の回答も削除する）
function actionPurgeLesson(params) {
  checkTeacherPassword(params);
  if (!params.lessonId) throw new Error('授業IDが必要です');
  const sheet = getSheet(SHEET_LESSONS);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(params.lessonId)) {
      sheet.deleteRow(i + 1);
      const deletedResponses = deleteResponsesForLesson(params.lessonId);
      return { deletedResponses: deletedResponses };
    }
  }
  throw new Error('対象の授業が見つかりません');
}

// 指定した授業への回答行をすべて削除し、削除した件数を返す
function deleteResponsesForLesson(lessonId) {
  const lessonCol = ensureResponseColumns()['授業ID'];
  const sheet = getSheet(SHEET_RESPONSES);
  const data = sheet.getDataRange().getValues();
  const rowNumbers = [];
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][lessonCol]) === String(lessonId)) rowNumbers.push(i + 1);
  }
  let end = rowNumbers.length - 1;
  while (end >= 0) {
    let start = end;
    while (start > 0 && rowNumbers[start - 1] === rowNumbers[start] - 1) start--;
    sheet.deleteRows(rowNumbers[start], end - start + 1);
    end = start - 1;
  }
  return rowNumbers.length;
}

function countResponsesByLesson() {
  const counts = {};
  const lessonCol = ensureResponseColumns()['授業ID'];
  const data = getSheet(SHEET_RESPONSES).getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const id = String(data[i][lessonCol]);
    counts[id] = (counts[id] || 0) + 1;
  }
  return counts;
}

// 削除済み（論理削除）の授業一覧を返す（教師のみ）
function actionGetDeletedLessons(params) {
  checkTeacherPassword(params);
  ensureLessonThemeColumn();
  ensureLessonFavoriteColumn();
  ensureLessonDeletedColumn();
  const objs = sheetToObjects(getSheet(SHEET_LESSONS));
  const responseCounts = countResponsesByLesson();
  const lessons = objs
    .filter((o) => isTrue(o['削除済み']))
    .map((o) => ({
      lessonId: String(o['授業ID']),
      date: formatDate(o['日付']),
      title: o['タイトル'] || '',
      question: o['発問'] || '',
      published: isTrue(o['公開']),
      theme: o['テーマ'] || '',
      favorite: isTrue(o['お気に入り']),
      responseCount: responseCounts[String(o['授業ID'])] || 0,
    }));
  lessons.sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : 0));
  return { lessons: lessons };
}

// テーマの一覧（教師のみ）
function actionGetThemes(params) {
  checkTeacherPassword(params);
  return { themes: getThemeList() };
}

// テーマを新規追加（教師のみ）
function actionAddTheme(params) {
  checkTeacherPassword(params);
  const name = params.name && String(params.name).trim();
  if (!name) throw new Error('テーマ名を入力してください');

  const themes = getThemeList();
  if (themes.indexOf(name) !== -1) {
    throw new Error('同じテーマが既に登録されています');
  }
  ensureThemeSheet().appendRow([toCellText(name)]);
  return { themes: getThemeList() };
}

// テーマを削除（使用中の授業があるテーマは削除できない・教師のみ）
function actionRemoveTheme(params) {
  checkTeacherPassword(params);
  const name = params.name && String(params.name).trim();
  if (!name) throw new Error('テーマ名が必要です');

  ensureLessonThemeColumn();
  const lessonObjs = sheetToObjects(getSheet(SHEET_LESSONS));
  const inUse = lessonObjs.some((l) => String(l['テーマ'] || '') === name);
  if (inUse) {
    throw new Error('このテーマは使用中の授業があるため削除できません');
  }

  const sheet = ensureThemeSheet();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim() === name) {
      sheet.deleteRow(i + 1);
      return { themes: getThemeList() };
    }
  }
  throw new Error('テーマが見つかりません');
}

// 生徒が「ふりかえり」を提出（既存があれば上書き更新）
function actionSubmitReflection(params) {
  checkStudentToken(params);
  const entry = checkStudentPassword(params);
  if (!params.lessonId) throw new Error('授業IDが必要です');

  const cols = ensureResponseColumns();
  const sheet = getSheet(SHEET_RESPONSES);
  const data = sheet.getDataRange().getValues();
  const now = new Date();

  for (let i = 1; i < data.length; i++) {
    if (
      String(data[i][cols['授業ID']]) === String(params.lessonId) &&
      String(data[i][cols['生徒ID']]) === entry.id
    ) {
      sheet.getRange(i + 1, cols['回答内容'] + 1).setValue(toCellText(params.text || ''));
      sheet.getRange(i + 1, cols['提出日時'] + 1).setValue(now);
      return { updated: true };
    }
  }

  const row = [];
  for (let c = 0; c < cols.width; c++) row.push('');
  row[cols['回答ID']] = 'R' + now.getTime() + '_' + entry.id.slice(-6);
  row[cols['授業ID']] = params.lessonId;
  row[cols['授業タイトル']] = toCellText(findLessonTitle(params.lessonId));
  row[cols['出席番号']] = toCellText(entry.number);
  row[cols['生徒名']] = toCellText(entry.name);
  row[cols['回答内容']] = toCellText(params.text || '');
  row[cols['提出日時']] = now;
  row[cols['いいね']] = false;
  row[cols['生徒ID']] = entry.id;
  sheet.appendRow(row);
  return { created: true };
}

// 教師がある授業の全生徒の回答状況・内容を見る
function actionGetResponsesForLesson(params) {
  checkTeacherPassword(params);
  if (!params.lessonId) throw new Error('授業IDが必要です');

  ensureResponseStudentIdColumn();
  const respObjs = sheetToObjects(getSheet(SHEET_RESPONSES)).filter(
    (o) => String(o['授業ID']) === String(params.lessonId)
  );
  const roster = getRosterEntries();

  const byId = {};
  respObjs.forEach((o) => {
    byId[String(o['生徒ID'] || '')] = o;
  });

  const responses = roster.map((entry) => {
    const r = byId[entry.id];
    return {
      studentName: entry.identifier,
      submitted: !!r,
      text: r ? r['回答内容'] || '' : '',
      submittedAt: r ? formatDateTime(r['提出日時']) : '',
      comment: r ? r['教師コメント'] || '' : '',
      commentedAt: r ? formatDateTime(r['コメント日時']) : '',
      rating: r && r['評価'] !== '' && r['評価'] !== null && r['評価'] !== undefined ? Number(r['評価']) : null,
      liked: r ? isTrue(r['いいね']) : false,
    };
  });

  return { responses: responses };
}

// 教師がコメント・評価・いいねを保存する
function actionSaveComment(params) {
  checkTeacherPassword(params);
  if (!params.lessonId || !params.studentName) {
    throw new Error('授業IDと生徒名が必要です');
  }

  let rating = params.rating;
  if (rating !== undefined && rating !== null && String(rating).trim() !== '') {
    rating = Number(rating);
    if (isNaN(rating) || rating < 1 || rating > 10) {
      throw new Error('評価は1から10の範囲で指定してください');
    }
  } else {
    rating = '';
  }
  const liked = isTrue(params.liked);

  const entry = findRosterEntry(String(params.studentName).trim());
  if (!entry) throw new Error('名簿に見つかりません');

  const cols = ensureResponseColumns();
  const sheet = getSheet(SHEET_RESPONSES);
  const data = sheet.getDataRange().getValues();
  const now = new Date();

  for (let i = 1; i < data.length; i++) {
    if (
      String(data[i][cols['授業ID']]) === String(params.lessonId) &&
      String(data[i][cols['生徒ID']]) === entry.id
    ) {
      sheet.getRange(i + 1, cols['教師コメント'] + 1).setValue(toCellText(params.comment || ''));
      sheet.getRange(i + 1, cols['コメント日時'] + 1).setValue(now);
      sheet.getRange(i + 1, cols['評価'] + 1).setValue(rating);
      sheet.getRange(i + 1, cols['いいね'] + 1).setValue(liked);
      return {};
    }
  }
  throw new Error('対象の回答が見つかりません（生徒がまだ提出していない可能性があります）');
}

// 生徒の過去の記録（ふりかえり＋先生のコメント等）の中身を組み立てる
// 削除済み（論理削除）の授業に紐づく回答は除外する
function getMyRecordsList(studentId) {
  if (!studentId) return [];
  ensureResponseStudentIdColumn();
  const respObjs = sheetToObjects(getSheet(SHEET_RESPONSES)).filter(
    (o) => String(o['生徒ID'] || '') === String(studentId)
  );
  const lessonObjs = sheetToObjects(getSheet(SHEET_LESSONS));
  const lessonMap = {};
  const deletedLessonIds = {};
  lessonObjs.forEach((l) => {
    const id = String(l['授業ID']);
    lessonMap[id] = l;
    if (isTrue(l['削除済み'])) deletedLessonIds[id] = true;
  });

  const records = respObjs
    .filter((o) => {
      const id = String(o['授業ID']);
      // 授業が存在しない（完全削除など）／論理削除済みの授業に紐づく回答は生徒側に出さない
      return lessonMap[id] && !deletedLessonIds[id];
    })
    .map((o) => {
      const lesson = lessonMap[String(o['授業ID'])] || {};
      return {
        lessonId: String(o['授業ID']),
        title: lesson['タイトル'] || '(削除された授業)',
        date: formatDate(lesson['日付']),
        question: lesson['発問'] || '',
        theme: lesson['テーマ'] || '',
        text: o['回答内容'] || '',
        submittedAt: formatDateTime(o['提出日時']),
        comment: o['教師コメント'] || '',
        commentedAt: formatDateTime(o['コメント日時']),
        rating: o['評価'] !== '' && o['評価'] !== null && o['評価'] !== undefined ? Number(o['評価']) : null,
        liked: isTrue(o['いいね']),
      };
    });

  records.sort((a, b) => (a.date < b.date ? 1 : a.date > b.date ? -1 : 0));
  return records;
}

// 生徒が自分の過去の記録（ふりかえり＋先生のコメント等）を見る
function actionGetMyRecords(params) {
  checkStudentToken(params);
  const entry = checkStudentPassword(params);
  return { records: getMyRecordsList(entry.id) };
}

// 特定の生徒の全回答履歴をまとめて返す（テーマ別タブはフロント側で振り分ける・教師のみ）
function actionGetAllResponsesForStudent(params) {
  checkTeacherPassword(params);
  const studentName = params.studentName && String(params.studentName).trim();
  if (!studentName) throw new Error('生徒名が必要です');
  const entry = findRosterEntry(studentName);
  if (!entry) throw new Error('名簿に見つかりません');
  ensureLessonThemeColumn();
  return { records: getMyRecordsList(entry.id) };
}

// 生徒用トークンが既に発行済みかどうかを確認する（教師のみ・新規発行はしない）
function actionGetStudentTokenStatus(params) {
  checkTeacherPassword(params);
  const settings = getSettingsMap();
  return { token: String(settings[SETTING_STUDENT_TOKEN] || '') };
}

// 特定の生徒の、テーマごとの平均評価（現在使用中のテーマだけを頂点にする・教師のみ）
function actionGetThemeEvaluationSummary(params) {
  checkTeacherPassword(params);
  const studentName = params.studentName && String(params.studentName).trim();
  if (!studentName) throw new Error('生徒名が必要です');
  const entry = findRosterEntry(studentName);
  if (!entry) throw new Error('名簿に見つかりません');

  ensureLessonThemeColumn();
  ensureResponseStudentIdColumn();
  const lessonObjs = sheetToObjects(getSheet(SHEET_LESSONS));
  const themeByLessonId = {};
  const usedThemes = [];
  lessonObjs.forEach((l) => {
    if (isTrue(l['削除済み'])) return;
    const theme = String(l['テーマ'] || '').trim();
    themeByLessonId[String(l['授業ID'])] = theme;
    if (theme && usedThemes.indexOf(theme) === -1) usedThemes.push(theme);
  });

  const sums = {};
  const counts = {};
  sheetToObjects(getSheet(SHEET_RESPONSES))
    .filter((o) => String(o['生徒ID'] || '') === entry.id)
    .forEach((o) => {
      const theme = themeByLessonId[String(o['授業ID'])];
      if (!theme) return;
      const rating = o['評価'];
      if (rating === '' || rating === null || rating === undefined) return;
      const n = Number(rating);
      if (isNaN(n)) return;
      sums[theme] = (sums[theme] || 0) + n;
      counts[theme] = (counts[theme] || 0) + 1;
    });

  const summary = usedThemes.map((theme) => ({
    theme: theme,
    average: counts[theme] ? Math.round((sums[theme] / counts[theme]) * 10) / 10 : 0,
  }));

  return { summary: summary };
}

// 生徒用URLのトークンを発行／再発行する（教師のみ）
function actionGetStudentToken(params) {
  checkTeacherPassword(params);

  const sheet = getSheet(SHEET_SETTINGS);
  const data = sheet.getDataRange().getValues();
  let rowIndex = -1;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === SETTING_STUDENT_TOKEN) {
      rowIndex = i;
      break;
    }
  }

  let token = rowIndex !== -1 ? String(data[rowIndex][1] || '') : '';
  if (!token || isTrue(params.regenerate)) {
    token = Utilities.getUuid().replace(/-/g, '');
    if (rowIndex !== -1) {
      sheet.getRange(rowIndex + 1, 2).setValue(token);
    } else {
      sheet.appendRow([SETTING_STUDENT_TOKEN, token]);
    }
  }

  return { token: token };
}

// 名簿の一覧（パスワードの値そのものは返さず、設定済みかどうかだけ返す）
function actionGetRosterAdmin(params) {
  checkTeacherPassword(params);
  const entries = getRosterEntries();
  const roster = entries.map((e) => ({
    number: e.number,
    name: e.identifier,
    hasName: e.hasName,
    hasPassword: hasPasswordValue(e.password),
  }));
  // 同じ名前（または同じ出席番号）の重複。先生の画面に警告を出すために返す
  return { roster: roster, duplicates: findDuplicateIdentifiers(entries) };
}

// 生徒を名簿に追加する（パスワードは空のまま＝本人が登録受付中に初回ログインして設定。
// 生徒名を空にして出席番号だけで登録することもできる）
function actionAddStudent(params) {
  checkTeacherPassword(params);
  const name = params.name && String(params.name).trim();
  const number = params.number && String(params.number).trim();
  if (!name && !number) {
    throw new Error('生徒名か出席番号のどちらかを入力してください');
  }

  const sheet = ensureRosterIds();
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const identifier = getStudentIdentifier({ '生徒名': name, '出席番号': number });

  if (findRosterRowIndex(data, headers, identifier) !== -1) {
    throw new Error('同じ生徒（名前または出席番号）が既に登録されています');
  }

  const row = headers.map(() => '');
  row[headers.indexOf('出席番号')] = toCellText(number || '');
  row[headers.indexOf('生徒名')] = toCellText(name || '');
  row[headers.indexOf('生徒ID')] = newStudentId();
  sheet.appendRow(row);
  return {};
}

// 生徒を名簿から削除する（過去の回答データは「回答」シートに残るが、
// 生徒IDで紐づけているため、同じ名前で新しく登録した生徒には表示されない）
function actionRemoveStudent(params) {
  checkTeacherPassword(params);
  const name = params.name && String(params.name).trim();
  if (!name) throw new Error('生徒名が必要です');

  const sheet = getSheet(SHEET_ROSTER);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const rowIndex = findRosterRowIndex(data, headers, name);
  if (rowIndex === -1) throw new Error('名簿に見つかりません');

  sheet.deleteRow(rowIndex + 1);
  return {};
}

// 教師がパスワードをリセットする（空にする＝登録受付中に本人が再登録）
function actionResetStudentPassword(params) {
  checkTeacherPassword(params);
  const name = params.name && String(params.name).trim();
  if (!name) throw new Error('生徒名が必要です');

  const sheet = getSheet(SHEET_ROSTER);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const pwCol = headers.indexOf('パスワード');
  const rowIndex = findRosterRowIndex(data, headers, name);
  if (rowIndex === -1) throw new Error('名簿に見つかりません');

  sheet.getRange(rowIndex + 1, pwCol + 1).setValue('');
  clearRateLimit('studentLogin_' + name);
  clearRateLimit('studentRegister_' + name);
  return {};
}

// 教師がパスワードを直接指定して設定する
function actionSetStudentPassword(params) {
  checkTeacherPassword(params);
  const name = params.name && String(params.name).trim();
  if (!name) throw new Error('生徒名が必要です');
  const newPassword = params.newPassword;
  validatePasswordLength(newPassword, STUDENT_PASSWORD_MIN_LENGTH);

  const sheet = getSheet(SHEET_ROSTER);
  const data = sheet.getDataRange().getValues();
  const headers = data[0];
  const pwCol = headers.indexOf('パスワード');
  const rowIndex = findRosterRowIndex(data, headers, name);
  if (rowIndex === -1) throw new Error('名簿に見つかりません');

  sheet.getRange(rowIndex + 1, pwCol + 1).setValue(hashPassword(newPassword));
  clearRateLimit('studentLogin_' + name);
  return {};
}
