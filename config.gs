/**
 * 設定ファイルのサンプル
 * このファイルを `config.gs` にコピーし、自分の環境に合わせて書き換えてください。
 */
const CONFIG = {
  // 自分の情報
  name: '山田 太郎',
  role: 'アルバイト',
  senderDisplayName: 'Taro Yamada / 山田 太郎',

  // 送信先の設定（「表示名 <メールアドレス>」の形式で指定）
  recipientName: '〇〇様', // メール本文の宛名
  to: [
    '宛先 太郎 <recipient@example.com>'
  ],
  cc: [
    '担当者A <cc1@example.com>',
    '勤怠管理 <kintai@example.com>',
    '担当者B <cc2@example.com>'
  ],
  bcc: [
    'Taro Yamada <taro@example.com>'
  ],
  replyTo: 'Taro Yamada <taro@example.com>',
  fromAddress: 'alias@example.com', // エイリアスを使わない場合は空文字 ''

  // 件名のタグ
  subjectTag: '【タスク】',

  // 署名（自由記述・改行がそのまま反映されます）
  signature: `山田 太郎 (0000X000)

〇〇大学
〇〇学部 〇〇学科
example.com / taro@example.com
（タスク送信スクリプト送信）`
};
