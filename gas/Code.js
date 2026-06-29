/**
 * 公文式 入退室メール LINE通知スクリプト
 * 
 * LINE Developers / LINE Messaging API を使用して、
 * Gmailで受信した公文式の入退室メールを LINE に通知します。
 */

// スクリプトプロパティから設定を取得
const PROPERTIES = PropertiesService.getScriptProperties();

// 定数定義（プロパティが設定されていない場合のデフォルト値）
const DEFAULT_GMAIL_QUERY = 'from:k-info@kumonmail.jp newer_than:1d';

/**
 * 1. Gmailを検索し、新規の公文メールをLINEに通知するメイン関数
 * 定期実行（トリガー）用の関数として設定してください。
 */
function checkEmailsAndNotify() {
  const now = new Date();
  
  // 火曜日・金曜日の 15:30 - 18:30 (JST) のみ実行する判定
  const weekday = Utilities.formatDate(now, 'Asia/Tokyo', 'E');
  const jstTimeStr = Utilities.formatDate(now, 'Asia/Tokyo', 'HH:mm');
  
  const isTuesday = (weekday === 'Tue' || weekday === '火' || weekday === 'Tuesday');
  const isFriday = (weekday === 'Fri' || weekday === '金' || weekday === 'Friday');
  const isInTimeRange = (jstTimeStr >= '15:30' && jstTimeStr <= '18:30');
  
  if (!(isTuesday || isFriday) || !isInTimeRange) {
    // 範囲外の時間帯はAPI呼び出しをせず静かに処理を終了します (無料枠/クォータ節約のため)
    return;
  }

  const token = PROPERTIES.getProperty('LINE_CHANNEL_ACCESS_TOKEN');
  const targetId = PROPERTIES.getProperty('LINE_NOTIFY_TARGET_ID');
  const query = PROPERTIES.getProperty('GMAIL_SEARCH_QUERY') || DEFAULT_GMAIL_QUERY;

  if (!token) {
    console.error('エラー: LINE_CHANNEL_ACCESS_TOKEN が設定されていません。');
    return;
  }
  if (!targetId) {
    console.error('エラー: LINE_NOTIFY_TARGET_ID が設定されていません。');
    return;
  }

  // 過去に通知済みのメッセージIDリストをスクリプトプロパティから読み込む
  const processedIdsStr = PROPERTIES.getProperty('PROCESSED_MESSAGE_IDS') || '';
  let processedIds = processedIdsStr.split(',').filter(id => id.length > 0);
  let hasNewNotified = false;

  console.log('Gmail検索クエリ: ' + query);
  const threads = GmailApp.search(query);
  console.log('検索一致スレッド数: ' + threads.length);

  for (let i = 0; i < threads.length; i++) {
    const thread = threads[i];
    const messages = thread.getMessages();
    
    for (let j = 0; j < messages.length; j++) {
      const message = messages[j];
      const messageId = message.getId();
      
      // すでに通知済みの場合はスキップ
      if (processedIds.indexOf(messageId) !== -1) {
        continue;
      }
      
      const subject = message.getSubject();
      const body = message.getPlainBody();
      const date = message.getDate();
      
      console.log('新規メール処理中: ' + subject + ' (' + date + ')');
      
      // メールの解析
      const parsed = parseEmail(subject, body, date);
      
      // LINE通知メッセージの組み立て
      let lineMessage = '';
      if (parsed.isParsed) {
        const emojiAction = parsed.action.includes('入室') || parsed.action.includes('登校') || parsed.action.includes('開始') ? '🔔' : '🔕';
        lineMessage = `${emojiAction} 【公文】${parsed.action}のお知らせ\n` +
                      `👤 お名前: ${parsed.name} 様\n` +
                      `⏰ 日時: ${parsed.time}\n`;
        if (parsed.classroom) {
          lineMessage += `🏫 教室: ${parsed.classroom}`;
        }
      } else {
        // パースできなかった場合のフォールバック（メール本文の一部を表示）
        lineMessage = `✉️ 公文式メールを受信しました\n` +
                      `────────────────\n` +
                      `【件名】${subject}\n` +
                      `【日時】${Utilities.formatDate(date, Session.getScriptTimeZone(), 'MM/dd HH:mm')}\n` +
                      `【本文】\n${getExcerpt(body, 5)}`;
      }
      
      // LINEにメッセージ送信
      const success = pushMessage(token, targetId, lineMessage);
      
      if (success) {
        // 送信成功したらIDリストに追加
        processedIds.push(messageId);
        hasNewNotified = true;
        console.log('LINE通知完了、IDを記録しました: ' + messageId);
      } else {
        console.error('LINEへの通知送信に失敗しました。');
      }
    }
  }

  // 新しい通知があった場合のみ、スクリプトプロパティを更新
  if (hasNewNotified) {
    // データ肥大化を防ぐため、最新の100件のみ保持する
    if (processedIds.length > 100) {
      processedIds = processedIds.slice(processedIds.length - 100);
    }
    PROPERTIES.setProperty('PROCESSED_MESSAGE_IDS', processedIds.join(','));
    console.log('通知済みIDリストを更新しました（現在の保持数: ' + processedIds.length + '）');
  }
}

/**
 * 2. メール本文の解析用ヘルパー関数
 */
function parseEmail(subject, body, date) {
  // 改行コードの統一とトリミング
  const cleanBody = body.replace(/\r\n/g, '\n').replace(/\r/g, '\n').trim();
  
  const result = {
    name: '',
    time: '',
    action: '',
    classroom: '',
    isParsed: false
  };

  // 1. 教室名の抽出 (例: 「公文式 〇〇教室」または「〇〇教室」)
  // 単語境界や改行、特定の助詞・記号を考慮して、誤検知を防ぐ
  const classroomMatch = cleanBody.match(/(公文式\s*\S+教室|\S+教室)(?:\s|　|より|から|のご案内|$)/);
  if (classroomMatch) {
    result.classroom = classroomMatch[1].trim();
  }

  // 2. 正規表現パターンでのマッチング
  
  // 名前文字クラス（漢字、ひらがな、カタカナ、英数字、々）
  const nameChars = '[a-zA-Z\\u3040-\\u30ff\\u4e00-\\u9faf\\u3005]+';
  
  // パターンA:「〇月〇日(曜日)〇時〇分に、〇〇 〇〇様が入室（または退室・学習終了）しました。」
  // 曜日表記「(金)」「(火)」や、助詞「は」「が」、敬称「さん」「様」、アクション「学習終了」に対応
  const patternA = /(?:\d+年)?(\d+月\d+日(?:\([月火水木金土日]\))?\s*\d+時\d+分)\s*(?:に、?|に)?\s*(.+?)(?:様|さま|さん)?(?:は|が)(入室|退室|学習終了|学習開始|登校|下校)しました/;
  const matchA = cleanBody.match(patternA);
  if (matchA) {
    result.time = matchA[1].trim();
    result.name = matchA[2].trim();
    result.action = matchA[3].trim();
    result.isParsed = true;
    return result;
  }

  // パターンB:「〇月〇日(金) 〇:〇 入室： 〇〇 〇〇」 (外部システム等の形式)
  const patternB = /(\d+月\d+日.*?\d+:\d+)\s*(入室|退室|登校|下校|学習終了|学習開始)\s*[:：]\s*(.+)/;
  const matchB = cleanBody.match(patternB);
  if (matchB) {
    result.time = matchB[1].trim();
    result.action = matchB[2].trim();
    result.name = matchB[3].trim();
    result.isParsed = true;
    return result;
  }

  // パターンC: 件名に生徒名とアクションが含まれる場合
  // 例:「【入退室通知】山田太郎様が入室しました」
  // 件名先頭の【タグ】を無視し、助詞や敬称、学習終了に対応
  const patternC = /(?:【[^】]+】|\[[^\]]+\]|\s)*([^\s]+?)(?:様|さま|さん)?(?:は|が|)(入室|退室|学習終了|学習開始)しました/;
  const matchC = subject.match(patternC);
  if (matchC) {
    result.name = matchC[1].trim();
    result.action = matchC[2].trim();
    result.time = Utilities.formatDate(date, Session.getScriptTimeZone(), 'MM/dd HH:mm');
    result.isParsed = true;
    return result;
  }

  // パターンD: 件名からアクションを推測し、本文から名前を推測するシンプルな形式
  // 例: 件名「公文式〇〇教室 入室のお知らせ」、本文「山田 太郎様」
  let guessedAction = '';
  if (subject.includes('入退室')) {
    // どちらも含んでいる場合は推測しない
  } else if (subject.includes('入室') || subject.includes('登校') || subject.includes('到着')) {
    guessedAction = '入室';
  } else if (subject.includes('退室') || subject.includes('下校') || subject.includes('出発')) {
    guessedAction = '退室';
  }

  if (guessedAction) {
    // 本文から「〇〇 〇〇様」を抽出 (名前文字クラスのみを許容)
    const patternNameOnly = new RegExp('(' + nameChars + '(?:\\s+' + nameChars + ')?)\\s*(様|さま|さん)');
    const nameMatch = cleanBody.match(patternNameOnly);
    if (nameMatch) {
      result.name = nameMatch[1].trim();
      result.action = guessedAction;
      result.time = Utilities.formatDate(date, Session.getScriptTimeZone(), 'MM/dd HH:mm');
      result.isParsed = true;
      return result;
    }
  }

  return result;
}

/**
 * 本文のプレビュー（先頭の数行のみ抽出）を取得するヘルパー
 */
function getExcerpt(text, linesCount) {
  const lines = text.split('\n').map(l => l.trim()).filter(l => l.length > 0);
  return lines.slice(0, linesCount).join('\n');
}

/**
 * 3. LINE Messaging API を使用して Push メッセージを送信する
 */
function pushMessage(token, targetId, text) {
  const url = 'https://api.line.me/v2/bot/message/push';
  const payload = {
    to: targetId,
    messages: [
      {
        type: 'text',
        text: text
      }
    ]
  };
  
  const options = {
    method: 'post',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': 'Bearer ' + token
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    const code = response.getResponseCode();
    const resText = response.getContentText();
    console.log(`LINE Pushレスポンスコード: ${code}, レスポンス: ${resText}`);
    return code === 200;
  } catch (e) {
    console.error('LINE Push通信エラー: ' + e.toString());
    return false;
  }
}

/**
 * 4. Webhook 用の doPost 関数 (LINE からのリクエストを受信)
 * ボット宛のメッセージやグループ参加イベントを検知し、IDを返信します。
 */
function doPost(e) {
  try {
    const token = PROPERTIES.getProperty('LINE_CHANNEL_ACCESS_TOKEN');
    if (!token) {
      console.error('エラー: LINE_CHANNEL_ACCESS_TOKEN が設定されていません。');
      return HtmlService.createHtmlOutput('TOKEN_NOT_SET');
    }

    const json = JSON.parse(e.postData.contents);
    const events = json.events;

    for (let i = 0; i < events.length; i++) {
      const event = events[i];
      const replyToken = event.replyToken;
      const source = event.source;
      
      // メッセージ送信、またはグループ/ルーム参加時にIDを返信する
      if (replyToken && (event.type === 'message' || event.type === 'join')) {
        let typeName = 'ユーザー (1対1トーク)';
        let targetId = source.userId;

        if (source.type === 'group') {
          typeName = 'グループ';
          targetId = source.groupId;
        } else if (source.type === 'room') {
          typeName = 'ルーム';
          targetId = source.roomId;
        }

        const replyText = `【公文通知ボット 設定支援】\n` +
                          `通知用の送信先IDを検出しました。\n\n` +
                          `●種別: ${typeName}\n` +
                          `●ID: ${targetId}\n\n` +
                          `この値を GAS スクリプトプロパティの「LINE_NOTIFY_TARGET_ID」に設定してください。`;

        replyMessage(token, replyToken, replyText);
      }
    }
  } catch (err) {
    console.error('doPostエラー: ' + err.toString());
  }

  // LINE Webhook に対してステータス 200 OK を返す
  return ContentService.createTextOutput(JSON.stringify({ content: 'post ok' }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * LINE Messaging API を使用して Reply メッセージを送信する
 */
function replyMessage(token, replyToken, text) {
  const url = 'https://api.line.me/v2/bot/message/reply';
  const payload = {
    replyToken: replyToken,
    messages: [
      {
        type: 'text',
        text: text
      }
    ]
  };

  const options = {
    method: 'post',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': 'Bearer ' + token
    },
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  };

  try {
    const response = UrlFetchApp.fetch(url, options);
    console.log(`LINE Replyレスポンスコード: ${response.getResponseCode()}`);
  } catch (e) {
    console.error('LINE Reply通信エラー: ' + e.toString());
  }
}
