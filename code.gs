/**
 * タスク送信スクリプト
 * スプレッドシートのタスク一覧を読み取り、優先度順に並び替えて
 * 出退勤時の報告メールをGmailの下書きとして自動生成します。
 *
 * v2.7 (2026/12/22 優先度・予定作業時間・実作業時間のいずれかが入力されたタスクのみ抽出)
 */

/**
 * スプレッドシートを開いたときにカスタムメニューを追加する
 */
function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('タスク送信')
    .addItem('出勤時（予定報告）', 'createTaskReportDraft_Start')
    .addItem('退勤時（実績報告）', 'createTaskReportDraft_End')
    .addToUi();
}

/**
 * セルに値が入っているかを判定する（空欄・空白・改行のみはfalse）
 */
function hasValue(val) {
  if (val === null || val === undefined) return false;
  return String(val).trim() !== '';
}

/**
 * 優先度の値を数値に変換する（全角数字対応・空欄や空白のみは末尾の9999にする）
 */
function parsePriority(val) {
  if (val === null || val === undefined) return 9999;
  const str = String(val)
    .replace(/[０-９．]/g, s => String.fromCharCode(s.charCodeAt(0) - 0xFEE0))
    .trim();
  if (str === '') return 9999;
  const num = Number(str);
  return isNaN(num) ? 9999 : num;
}

/**
 * 作業時間の値を整形する（空欄は'0'、全角数字や'h'付きにも対応）
 */
function formatHours(val) {
  if (val === null || val === undefined) return '0';
  const str = String(val)
    .replace(/[０-９．]/g, s => String.fromCharCode(s.charCodeAt(0) - 0xFEE0))
    .replace(/[hH時間]/g, '')
    .trim();
  return str === '' ? '0' : str;
}

/**
 * 共通処理：スプレッドシートからタスクリスト（HTML）を生成する
 */
function generateTaskHtml(isEnd) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const data = sheet.getDataRange().getValues();

  if (data.length <= 1) return '';

  // 見出し行を自動特定（1行目以外にあっても対応）
  let headerIndex = 0;
  for (let r = 0; r < data.length; r++) {
    if (data[r].indexOf('プロジェクト名') !== -1) {
      headerIndex = r;
      break;
    }
  }

  const headers = data[headerIndex].map(h => String(h).trim());
  const colYusen = headers.indexOf('優先');
  const colProject = headers.indexOf('プロジェクト名');
  const colDetail = headers.indexOf('詳細');
  const colRequester = headers.indexOf('依頼者');
  const colState = headers.indexOf('状態');

  // 予定・実作業時間の列を取得（「作業」「取組」どちらの表記にも対応）
  const colPlannedTime = headers.findIndex(h => h.includes('予定作業時間') || h.includes('予定取組時間'));
  const colActualTime = headers.findIndex(h => h.includes('実取組時間') || h.includes('実作業時間'));

  if (colProject === -1) {
    Browser.msgBox("エラー：「プロジェクト名」の列が見つかりません。");
    return '';
  }

  let tasks = [];

  for (let i = headerIndex + 1; i < data.length; i++) {
    if (sheet.isRowHiddenByUser(i + 1) || sheet.isRowHiddenByFilter(i + 1)) continue;

    let row = data[i];
    if (!row[colProject] && !row[colDetail]) continue;
    if (!isEnd && colState !== -1 && row[colState] === '完了') continue;

    let priority = colYusen !== -1 ? row[colYusen] : '';
    let plannedTime = colPlannedTime !== -1 ? row[colPlannedTime] : '';
    let actualTime = colActualTime !== -1 ? row[colActualTime] : '';

    // 優先度・予定作業時間・実作業時間のいずれかが入力されているもののみ抽出
    if (!hasValue(priority) && !hasValue(plannedTime) && !hasValue(actualTime)) continue;

    tasks.push({
      priority: priority,
      project: row[colProject],
      requester: colRequester !== -1 ? row[colRequester] : '',
      state: colState !== -1 ? row[colState] : '',
      plannedTime: plannedTime,
      actualTime: actualTime
    });
  }

  if (tasks.length === 0) return '';

  // 優先度順にソート（1 → 2 → ... → 数字なし）
  tasks.sort((a, b) => parsePriority(a.priority) - parsePriority(b.priority));

  // 状態ごとの背景色定義（予定作業時間または実作業時間があるタスクに適用）
  const stateColors = {
    '完了': '#e6cff2',
    '未着手': '#ffcfc9',
    '作成・校正中': '#ffe5a0',
    '連絡待ち': '#bfe1f6'
  };

  let taskHtml = '<ol style="font-family: Arial, sans-serif; font-size: 10pt; color: #222;">';

  tasks.forEach((t) => {
    let planned = formatHours(t.plannedTime);
    let actual = formatHours(t.actualTime);
    let isHighlighted = Number(planned) > 0 || Number(actual) > 0;

    // 状態表示（予定時間または実績時間があり、色が定義されている場合に背景色を付与）
    let state = '';
    if (t.state) {
      let stateText = `[${t.state}]`;
      if (isHighlighted && stateColors[t.state]) {
        state = `<span style="background-color: ${stateColors[t.state]}; padding: 1px 4px; border-radius: 3px;">${stateText}</span> `;
      } else {
        state = `${stateText} `;
      }
    }

    // プロジェクト名（予定時間または実績時間がある場合にボールド）
    let projectText = t.project ? String(t.project).replace(/\r?\n/g, ' ') : '';
    let project = projectText
      ? (isHighlighted ? `<b>${projectText}</b>` : projectText)
      : '';

    let requester = t.requester ? ` （${t.requester}さん）` : '';

    let timeText = isEnd
      ? `（${planned}時間予定→${actual}時間）`
      : `（${planned}時間予定）`;

    taskHtml += `
      <li style="margin-bottom: 10px;">
        ${state}${project}${requester}<br>
        <span style="color: #555;">${timeText}</span>
      </li>`;
  });
  taskHtml += '</ol>';

  return taskHtml;
}

/**
 * 共通処理：メールの下書きを作成する
 */
function createDraftEmail(subjectSuffix, bodyContent, isReply) {
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "M月d日");
  let subject = `${today}${CONFIG.subjectTag}（${CONFIG.role}：${CONFIG.name}）`;

  if (isReply) {
    subject = `Re: ${subject}`;
  }

  // 配列で指定された宛先をカンマ区切りの文字列に変換するヘルパー
  const joinAddresses = (addr) => Array.isArray(addr) ? addr.join(', ') : (addr || '');

  // 自由記述の署名の改行をHTMLの<br>に変換
  const formattedSignature = CONFIG.signature
    ? CONFIG.signature.trim().replace(/\r?\n/g, '<br>')
    : '';

  const plainBody = "HTML形式でメールを表示してください。";
  const htmlBody = `
    <div style="font-family: Arial, sans-serif; font-size: 10pt; color: #222; line-height: 1.6;">
      ${bodyContent}
      <div style="margin-top: 16px; color: #444; font-size: 9.5pt;">
        ${formattedSignature}
      </div>
    </div>
  `;

  const options = {
    cc: joinAddresses(CONFIG.cc),
    bcc: joinAddresses(CONFIG.bcc),
    replyTo: joinAddresses(CONFIG.replyTo),
    name: CONFIG.senderDisplayName,
    htmlBody: htmlBody
  };

  const aliases = GmailApp.getAliases();
  if (CONFIG.fromAddress && aliases.includes(CONFIG.fromAddress)) {
    options.from = CONFIG.fromAddress;
  }

  GmailApp.createDraft(joinAddresses(CONFIG.to), subject, plainBody, options);
  Browser.msgBox(`【${subjectSuffix}】 Gmailの下書きに保存しました。`);
}

/**
 * 【出勤時】の処理
 */
function createTaskReportDraft_Start() {
  const taskHtml = generateTaskHtml(false);
  if (!taskHtml) {
    Browser.msgBox("対象となるタスクデータがありません。");
    return;
  }

  const bodyContent = `
      <p>${CONFIG.recipientName}</p>
      <p>お疲れ様です。<br>${CONFIG.role}の${CONFIG.name}です。</p>
      <p>以下にて行う予定の業務を報告させていただきます。</p>

      ${taskHtml}

      <p>以上になります。</p>
  `;

  createDraftEmail("出勤時", bodyContent, false);
}

/**
 * 【退勤時】の処理
 */
function createTaskReportDraft_End() {
  const taskHtml = generateTaskHtml(true);
  if (!taskHtml) {
    Browser.msgBox("対象となるタスクデータがありません。");
    return;
  }

  const bodyContent = `
      <p>${CONFIG.recipientName}</p>
      <p>お疲れ様です。<br>${CONFIG.role}の${CONFIG.name}です。</p>
      <p>以下にて行った業務を報告させていただきます。</p>

      ${taskHtml}

      <p>次回の勤務は◯月◯日です。</p>
      <p>以上になります。<br>お疲れ様でした。</p>
  `;

  createDraftEmail("退勤時", bodyContent, true);
}
