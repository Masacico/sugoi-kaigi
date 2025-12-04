// すごい会議アプリ - Google Apps Script Backend

// スプレッドシートIDを取得する関数（毎回最新の値を取得）
function getSpreadsheetId() {
  return PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
}

// スプレッドシートIDを設定する関数（初回セットアップ用）
function setSpreadsheetId(spreadsheetId) {
  PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', spreadsheetId);
  Logger.log('SPREADSHEET_ID を設定しました: ' + spreadsheetId);
  return {
    success: true,
    message: 'スプレッドシートIDを設定しました: ' + spreadsheetId
  };
}

// 初回セットアップ - この関数をApps Scriptエディタで実行してください
function setupSpreadsheet() {
  setSpreadsheetId('1JCLay4sHX-IoAPHQ3XUq0FhjnFwmw1cgl1qMyuOMH4o');
  initializeSheets();
  Logger.log('セットアップ完了');
}

// 現在のスプレッドシートIDを取得
function getCurrentSpreadsheetId() {
  const id = getSpreadsheetId();
  Logger.log('Current SPREADSHEET_ID: ' + id);
  return {
    success: true,
    spreadsheetId: id,
    message: id ? 'スプレッドシートIDが設定されています' : 'スプレッドシートIDが設定されていません。setupSpreadsheet()を実行してください。'
  };
}

// テスト用の簡単な関数
function testConnection() {
  return {
    success: true,
    message: 'サーバー接続OK',
    timestamp: new Date().toString()
  };
}

// デバッグ用: 直接getMeetingInfoをテスト
function debugGetMeetingInfo(meetingId) {
  try {
    Logger.log('=== debugGetMeetingInfo START ===');
    Logger.log('Received meetingId parameter: ' + meetingId);
    Logger.log('meetingId type: ' + typeof meetingId);
    Logger.log('meetingId is null: ' + (meetingId === null));
    Logger.log('meetingId is undefined: ' + (meetingId === undefined));

    // まず簡単なテスト
    if (!meetingId) {
      return {
        success: false,
        message: 'meetingId が空です',
        receivedValue: meetingId,
        receivedType: typeof meetingId
      };
    }

    const result = getMeetingInfo(meetingId);
    Logger.log('Result type: ' + typeof result);
    Logger.log('Result is null: ' + (result === null));

    if (result === null || result === undefined) {
      return {
        success: false,
        message: 'getMeetingInfo returned null or undefined',
        meetingId: meetingId
      };
    }

    Logger.log('Result: ' + JSON.stringify(result));
    Logger.log('=== debugGetMeetingInfo END ===');
    return result;
  } catch (error) {
    Logger.log('debugGetMeetingInfo caught error: ' + error.message);
    Logger.log('Error stack: ' + error.stack);
    return {
      success: false,
      message: 'Debug error: ' + error.message,
      stack: error.stack
    };
  }
}

// 超シンプルなテスト関数
function simpleGetMeetingInfo(meetingId) {
  return {
    success: true,
    message: 'Function called successfully',
    receivedMeetingId: meetingId,
    receivedType: typeof meetingId
  };
}

// 別名でgetMeetingInfoをテスト
function testMeetingInfoAlternative(meetingId) {
  try {
    Logger.log('testMeetingInfoAlternative called with: ' + meetingId);

    if (!meetingId) {
      return {
        success: false,
        message: 'No meetingId provided'
      };
    }

    // getMeetingInfo を直接呼ばずに、同じロジックを実装
    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return {
        success: false,
        message: 'SPREADSHEET_ID not set'
      };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName('会議室');

    if (!sheet) {
      return {
        success: false,
        message: '会議室シートが見つかりません'
      };
    }

    const data = sheet.getDataRange().getValues();
    Logger.log('Found ' + (data.length - 1) + ' meetings');

    // meetingIdを文字列に変換して検索
    const searchId = String(meetingId);

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === searchId) {
        return {
          success: true,
          meeting: {
            meetingId: String(data[i][0]),
            topic: data[i][1],
            decisionMaker: data[i][2],
            timeLimit: data[i][3],
            status: data[i][4],
            phase: data[i][5],
            createdAt: data[i][6] ? data[i][6].toString() : '',
            startedAt: data[i][7] ? data[i][7].toString() : ''
          }
        };
      }
    }

    return {
      success: false,
      message: '会議が見つかりません'
    };

  } catch (error) {
    Logger.log('testMeetingInfoAlternative error: ' + error.message);
    return {
      success: false,
      message: 'Error: ' + error.message
    };
  }
}

// Apps Script エディタで直接実行するテスト関数
function manualTestGetMeetingInfo() {
  Logger.clear();
  Logger.log('=== Manual Test START ===');

  // 実際の会議IDを使用
  const testMeetingId = '77dd99a7';
  Logger.log('Testing with meetingId: ' + testMeetingId);

  const result = debugGetMeetingInfo(testMeetingId);
  Logger.log('Final result: ' + JSON.stringify(result));
  Logger.log('=== Manual Test END ===');

  // 結果を返す
  return result;
}

// デバッグ用: スプレッドシートの全会議を取得
function debugListAllMeetings() {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName('会議室');
    if (!sheet) {
      return {
        success: false,
        message: '会議室シートが存在しません'
      };
    }
    const data = sheet.getDataRange().getValues();
    const meetings = [];
    for (let i = 1; i < data.length; i++) {
      meetings.push({
        meetingId: data[i][0],
        topic: data[i][1],
        decisionMaker: data[i][2],
        status: data[i][4],
        phase: data[i][5]
      });
    }
    return {
      success: true,
      count: meetings.length,
      meetings: meetings
    };
  } catch (error) {
    Logger.log('debugListAllMeetings error: ' + error.message);
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

// WebアプリのベースURLを取得
function getWebAppUrl() {
  return ScriptApp.getService().getUrl();
}

// Webアプリのエントリーポイント
function doGet(e) {
  const mode = e.parameter.mode || 'index';

  if (mode === 'test') {
    return HtmlService.createHtmlOutputFromFile('test')
      .setTitle('Test Page')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } else if (mode === 'facilitator-simple') {
    return HtmlService.createHtmlOutputFromFile('facilitator-simple')
      .setTitle('すごい会議 - ファシリテーター（シンプル版）')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } else if (mode === 'facilitator') {
    return HtmlService.createHtmlOutputFromFile('facilitator')
      .setTitle('すごい会議 - ファシリテーター')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } else if (mode === 'participant') {
    return HtmlService.createHtmlOutputFromFile('participant')
      .setTitle('すごい会議 - 参加者')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } else if (mode === 'display') {
    return HtmlService.createHtmlOutputFromFile('display')
      .setTitle('すごい会議 - 共有表示')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } else {
    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('すごい会議')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }
}

// スプレッドシート取得
function getSpreadsheet() {
  try {
    const spreadsheetId = getSpreadsheetId();
    let ss;
    if (spreadsheetId) {
      Logger.log('Opening existing spreadsheet: ' + spreadsheetId);
      try {
        ss = SpreadsheetApp.openById(spreadsheetId);
      } catch (error) {
        Logger.log('Failed to open spreadsheet: ' + error.message);
        throw new Error('スプレッドシートを開けません。IDを確認してください: ' + spreadsheetId);
      }
    } else {
      Logger.log('Creating new spreadsheet');
      ss = SpreadsheetApp.create('すごい会議データ');
      const newId = ss.getId();
      PropertiesService.getScriptProperties().setProperty('SPREADSHEET_ID', newId);
      Logger.log('新しいスプレッドシートを作成しました: ' + ss.getUrl() + ' ID: ' + newId);
    }
    return ss;
  } catch (error) {
    Logger.log('getSpreadsheet error: ' + error.message);
    throw error;
  }
}

// スプレッドシート初期化
function initializeSheets() {
  const ss = getSpreadsheet();

  // 会議室シート
  let meetingSheet = ss.getSheetByName('会議室');
  if (!meetingSheet) {
    meetingSheet = ss.insertSheet('会議室');
    meetingSheet.appendRow(['会議ID', '議題', '意思決定者', '制限時間(分)', 'ステータス', '現在のフェーズ', '作成日時', '開始日時']);
    meetingSheet.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#4285f4').setFontColor('white');
  }

  // 付箋シート
  let stickySheet = ss.getSheetByName('付箋');
  if (!stickySheet) {
    stickySheet = ss.insertSheet('付箋');
    stickySheet.appendRow(['付箋ID', '会議ID', '参加者名', '内容', '枕詞タイプ', 'タイムスタンプ']);
    stickySheet.getRange(1, 1, 1, 6).setFontWeight('bold').setBackground('#4285f4').setFontColor('white');
  }

  // リアクションシート
  let reactionSheet = ss.getSheetByName('リアクション');
  if (!reactionSheet) {
    reactionSheet = ss.insertSheet('リアクション');
    reactionSheet.appendRow(['リアクションID', '付箋ID', '参加者名', 'リアクション種別', 'タイムスタンプ']);
    reactionSheet.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#4285f4').setFontColor('white');
  }

  // 提案質問シート
  let proposalSheet = ss.getSheetByName('提案質問');
  if (!proposalSheet) {
    proposalSheet = ss.insertSheet('提案質問');
    proposalSheet.appendRow(['提案質問ID', '会議ID', '参加者名', '種別', '内容', 'タイムスタンプ', '付箋ID', '親提案質問ID']);
    proposalSheet.getRange(1, 1, 1, 8).setFontWeight('bold').setBackground('#4285f4').setFontColor('white');
  }

  // 決定シート
  let decisionSheet = ss.getSheetByName('決定');
  if (!decisionSheet) {
    decisionSheet = ss.insertSheet('決定');
    decisionSheet.appendRow(['決定ID', '会議ID', '決定内容', '決定者', 'タイムスタンプ']);
    decisionSheet.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#4285f4').setFontColor('white');
  }

  // 参加者シート
  let participantSheet = ss.getSheetByName('参加者');
  if (!participantSheet) {
    participantSheet = ss.insertSheet('参加者');
    participantSheet.appendRow(['参加者ID', '会議ID', '参加者名', '入室時刻']);
    participantSheet.getRange(1, 1, 1, 4).setFontWeight('bold').setBackground('#4285f4').setFontColor('white');
  }

  // パス状態シート
  let passStatusSheet = ss.getSheetByName('パス状態');
  if (!passStatusSheet) {
    passStatusSheet = ss.insertSheet('パス状態');
    passStatusSheet.appendRow(['会議ID', 'ラウンド', '参加者名', 'パス済み', 'タイムスタンプ']);
    passStatusSheet.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#4285f4').setFontColor('white');
  }

  return {
    success: true,
    message: 'スプレッドシートを初期化しました',
    spreadsheetUrl: ss.getUrl()
  };
}

// ===== 会議室管理 =====

function createMeeting(topic, decisionMaker, timeLimit) {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName('会議室');
    if (!sheet) {
      initializeSheets();
      return createMeeting(topic, decisionMaker, timeLimit);
    }

    // 8桁の数字のみの会議IDを生成（10000000 〜 99999999）
    const meetingId = String(Math.floor(Math.random() * 90000000) + 10000000);
    const now = new Date();

    sheet.appendRow([
      meetingId,
      topic,
      decisionMaker,
      timeLimit,
      '待機中',
      '意見入力',
      now,
      ''
    ]);

    return {
      success: true,
      meetingId: meetingId,
      message: '会議室を作成しました'
    };
  } catch (error) {
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

function getMeetingInfo(meetingId) {
  // 代替関数と全く同じロジックを使用
  return testMeetingInfoAlternative(meetingId);
}

function updateMeetingPhase(meetingId, phase, facilitatorName) {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName('会議室');
    const data = sheet.getDataRange().getValues();
    const searchId = String(meetingId);

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === searchId) {
        sheet.getRange(i + 1, 6).setValue(phase);

        // 意見入力フェーズ開始時に会議開始時刻を記録
        if (phase === '意見入力' && !data[i][7]) {
          sheet.getRange(i + 1, 8).setValue(new Date());
          sheet.getRange(i + 1, 5).setValue('進行中');
        }

        // 発表フェーズ開始時に発表順を初期化
        if (phase === '発表' && facilitatorName) {
          const presenterResult = startPresentationPhase(meetingId, facilitatorName);
          if (!presenterResult.success) {
            Logger.log('startPresentationPhase failed: ' + presenterResult.message);
          }
        }

        // 意思決定フェーズで会議終了
        if (phase === '完了') {
          sheet.getRange(i + 1, 5).setValue('完了');
        }

        return {
          success: true,
          message: 'フェーズを更新しました: ' + phase
        };
      }
    }

    return {
      success: false,
      message: '会議室が見つかりません'
    };
  } catch (error) {
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

// ===== 参加者管理 =====

function joinMeeting(meetingId, participantName) {
  try {
    Logger.log('joinMeeting called with meetingId: ' + meetingId + ', participantName: ' + participantName);

    const ss = getSpreadsheet();
    if (!ss) {
      Logger.log('joinMeeting error: Spreadsheet not found');
      return {
        success: false,
        message: 'スプレッドシートが見つかりません'
      };
    }

    let sheet = ss.getSheetByName('参加者');

    // シートが存在しない場合は初期化
    if (!sheet) {
      Logger.log('joinMeeting: Initializing sheets');
      initializeSheets();
      sheet = ss.getSheetByName('参加者');
      if (!sheet) {
        Logger.log('joinMeeting error: Failed to create 参加者 sheet');
        return {
          success: false,
          message: 'シートの初期化に失敗しました'
        };
      }
    }

    // 既に参加しているかチェック
    const data = sheet.getDataRange().getValues();
    Logger.log('joinMeeting: Checking existing participants, rows: ' + data.length);
    const searchId = String(meetingId);

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1]) === searchId && data[i][2] === participantName) {
        Logger.log('joinMeeting: Participant already joined');
        return {
          success: true,
          message: '既に参加しています'
        };
      }
    }

    const participantId = Utilities.getUuid().substring(0, 8);
    sheet.appendRow([
      participantId,
      searchId,
      participantName,
      new Date()
    ]);

    Logger.log('joinMeeting success: participantId = ' + participantId);
    return {
      success: true,
      participantId: participantId,
      message: '会議室に参加しました'
    };
  } catch (error) {
    Logger.log('joinMeeting error: ' + error.message + ', stack: ' + error.stack);
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

function getParticipants(meetingId) {
  try {
    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return {
        success: false,
        message: 'SPREADSHEET_ID not set'
      };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName('参加者');

    if (!sheet) {
      return {
        success: true,
        participants: []
      };
    }

    const data = sheet.getDataRange().getValues();
    const searchId = String(meetingId);

    const participants = [];
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1]) === searchId) {
        participants.push({
          participantId: data[i][0],
          participantName: data[i][2],
          joinedAt: data[i][3] ? data[i][3].toString() : ''
        });
      }
    }

    return {
      success: true,
      participants: participants
    };
  } catch (error) {
    Logger.log('getParticipants error: ' + error.message);
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

// ===== 付箋管理 =====

function addSticky(meetingId, participantName, content, prefixType) {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName('付箋');

    const stickyId = Utilities.getUuid().substring(0, 8);
    sheet.appendRow([
      stickyId,
      String(meetingId),
      participantName,
      content,
      prefixType,
      new Date()
    ]);

    return {
      success: true,
      stickyId: stickyId,
      message: '付箋を追加しました'
    };
  } catch (error) {
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

function getStickies(meetingId) {
  try {
    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return {
        success: false,
        message: 'SPREADSHEET_ID not set'
      };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName('付箋');

    if (!sheet) {
      return {
        success: true,
        stickies: []
      };
    }

    const data = sheet.getDataRange().getValues();
    const searchId = String(meetingId);

    const stickies = [];
    // 付箋シートの構造: A=stickyId, B=meetingId, C=participantName, D=content, E=prefixType, F=timestamp, G=presented
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1]) === searchId) {
        stickies.push({
          stickyId: data[i][0],
          participantName: data[i][2],
          content: data[i][3],
          prefixType: data[i][4],
          timestamp: data[i][5] ? data[i][5].toString() : '',
          presented: data[i][6] || ''
        });
      }
    }

    return {
      success: true,
      stickies: stickies
    };
  } catch (error) {
    Logger.log('getStickies error: ' + error.message);
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

// ===== リアクション管理 =====

function addReaction(stickyId, participantName, reactionType) {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName('リアクション');

    // リアクションIDを生成して追加（複数回押せるように重複チェックは削除）
    const reactionId = Utilities.getUuid().substring(0, 8);
    sheet.appendRow([
      reactionId,
      stickyId,
      participantName,
      reactionType,
      new Date()
    ]);

    return {
      success: true,
      reactionId: reactionId,
      message: 'リアクションを追加しました'
    };
  } catch (error) {
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

function getReactions(stickyId) {
  try {
    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName('リアクション');

    if (!sheet) {
      return { success: true, reactions: [] };
    }

    const data = sheet.getDataRange().getValues();

    const reactions = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === stickyId) {
        reactions.push({
          reactionId: data[i][0],
          participantName: data[i][2],
          reactionType: data[i][3],
          timestamp: data[i][4] ? data[i][4].toString() : ''
        });
      }
    }

    return {
      success: true,
      reactions: reactions
    };
  } catch (error) {
    Logger.log('getReactions error: ' + error.message);
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

// 最近のリアクションを取得（過去5秒以内）
function getRecentReactions(stickyId, sinceSeconds = 5) {
  try {
    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName('リアクション');

    if (!sheet) {
      return { success: true, reactions: [] };
    }

    const data = sheet.getDataRange().getValues();
    const now = new Date();
    const cutoffTime = new Date(now.getTime() - sinceSeconds * 1000);

    const reactions = [];
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] === stickyId) {
        const timestamp = data[i][4];
        if (timestamp && timestamp >= cutoffTime) {
          reactions.push({
            reactionId: data[i][0],
            participantName: data[i][2],
            reactionType: data[i][3],
            timestamp: timestamp.toString()
          });
        }
      }
    }

    return {
      success: true,
      reactions: reactions
    };
  } catch (error) {
    Logger.log('getRecentReactions error: ' + error.message);
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

function getAllReactions(meetingId) {
  try {
    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const stickySheet = ss.getSheetByName('付箋');
    const reactionSheet = ss.getSheetByName('リアクション');

    if (!stickySheet || !reactionSheet) {
      return { success: true, reactionCounts: {} };
    }

    const stickyData = stickySheet.getDataRange().getValues();
    const reactionData = reactionSheet.getDataRange().getValues();
    const searchId = String(meetingId);

    // 会議の付箋IDを取得
    const stickyIds = [];
    for (let i = 1; i < stickyData.length; i++) {
      if (String(stickyData[i][1]) === searchId) {
        stickyIds.push(stickyData[i][0]);
      }
    }

    // リアクション数を集計
    const reactionCounts = {};
    for (let i = 1; i < reactionData.length; i++) {
      const stickyId = reactionData[i][1];
      if (stickyIds.includes(stickyId)) {
        if (!reactionCounts[stickyId]) {
          reactionCounts[stickyId] = { yo: 0, iine: 0 };
        }
        if (reactionData[i][3] === 'よ') {
          reactionCounts[stickyId].yo++;
        } else if (reactionData[i][3] === 'いいね') {
          reactionCounts[stickyId].iine++;
        }
      }
    }

    return {
      success: true,
      reactionCounts: reactionCounts
    };
  } catch (error) {
    Logger.log('getAllReactions error: ' + error.message);
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

// ===== 提案・質問管理 =====

function addProposal(meetingId, participantName, type, content, stickyId, parentProposalId) {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName('提案質問');

    const proposalId = Utilities.getUuid().substring(0, 8);
    sheet.appendRow([
      proposalId,
      String(meetingId),
      participantName,
      type,
      content,
      new Date(),
      stickyId || '',  // 付箋ID（オプション）
      parentProposalId || ''  // 親提案質問ID（オプション）
    ]);

    return {
      success: true,
      proposalId: proposalId,
      message: type + 'を追加しました'
    };
  } catch (error) {
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

function getProposals(meetingId) {
  try {
    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName('提案質問');

    if (!sheet) {
      return { success: true, proposals: [] };
    }

    const data = sheet.getDataRange().getValues();
    const searchId = String(meetingId);

    const proposals = [];
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1]) === searchId) {
        proposals.push({
          proposalId: data[i][0],
          participantName: data[i][2],
          type: data[i][3],
          content: data[i][4],
          timestamp: data[i][5] ? data[i][5].toString() : '',
          stickyId: data[i][6] || '',  // 付箋ID
          parentProposalId: data[i][7] || ''  // 親提案質問ID
        });
      }
    }

    return {
      success: true,
      proposals: proposals
    };
  } catch (error) {
    Logger.log('getProposals error: ' + error.message);
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

// ===== 意思決定 =====

function addDecision(meetingId, decisionMaker, content) {
  try {
    const ss = getSpreadsheet();
    const sheet = ss.getSheetByName('決定');

    const decisionId = Utilities.getUuid().substring(0, 8);
    sheet.appendRow([
      decisionId,
      String(meetingId),
      content,
      decisionMaker,
      new Date()
    ]);

    // 会議を完了状態にする
    updateMeetingPhase(meetingId, '完了');

    // 会議サマリーシートを作成
    const summaryResult = createMeetingSummarySheet(meetingId);
    const summaryMessage = summaryResult.success
      ? `\n会議サマリーシート「${summaryResult.sheetName}」を作成しました`
      : '';

    return {
      success: true,
      decisionId: decisionId,
      message: '意思決定を記録しました' + summaryMessage,
      summarySheetName: summaryResult.success ? summaryResult.sheetName : null
    };
  } catch (error) {
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

function getDecision(meetingId) {
  try {
    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName('決定');

    if (!sheet) {
      return { success: false, message: '意思決定がまだありません' };
    }

    const data = sheet.getDataRange().getValues();
    const searchId = String(meetingId);

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1]) === searchId) {
        return {
          success: true,
          decision: {
            decisionId: data[i][0],
            content: data[i][2],
            decisionMaker: data[i][3],
            timestamp: data[i][4] ? data[i][4].toString() : ''
          }
        };
      }
    }

    return {
      success: false,
      message: '意思決定がまだありません'
    };
  } catch (error) {
    Logger.log('getDecision error: ' + error.message);
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

// 会議サマリーシートを作成
function createMeetingSummarySheet(meetingId) {
  try {
    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);

    // 会議情報を取得
    const meetingInfo = getMeetingInfo(meetingId);
    if (!meetingInfo.success) {
      return { success: false, message: '会議情報の取得に失敗しました' };
    }
    const meeting = meetingInfo.meeting;

    // 参加者を取得
    const participantsResult = getParticipants(meetingId);
    const participants = participantsResult.success ? participantsResult.participants : [];

    // 付箋を取得
    const stickiesResult = getStickies(meetingId);
    const stickies = stickiesResult.success ? stickiesResult.stickies : [];

    // 提案・質問を取得
    const proposalsResult = getProposals(meetingId);
    const proposals = proposalsResult.success ? proposalsResult.proposals : [];

    // 決定を取得
    const decisionResult = getDecision(meetingId);
    const decision = decisionResult.success && decisionResult.decision ? decisionResult.decision : null;

    // 新しいシートを作成
    const timestamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmmss');
    const sheetName = `会議サマリー_${meetingId}_${timestamp}`;
    let summarySheet = ss.getSheetByName(sheetName);

    // 既存のシートがあれば削除
    if (summarySheet) {
      ss.deleteSheet(summarySheet);
    }

    summarySheet = ss.insertSheet(sheetName);

    // ヘッダー行
    let currentRow = 1;

    // 会議情報セクション
    summarySheet.getRange(currentRow, 1).setValue('【会議情報】');
    summarySheet.getRange(currentRow, 1).setFontWeight('bold').setBackground('#4285f4').setFontColor('white');
    currentRow++;

    summarySheet.getRange(currentRow, 1).setValue('会議ID:');
    summarySheet.getRange(currentRow, 2).setValue(meetingId);
    currentRow++;

    summarySheet.getRange(currentRow, 1).setValue('議題:');
    summarySheet.getRange(currentRow, 2).setValue(meeting.topic);
    currentRow++;

    summarySheet.getRange(currentRow, 1).setValue('意思決定者:');
    summarySheet.getRange(currentRow, 2).setValue(meeting.decisionMaker);
    currentRow++;

    summarySheet.getRange(currentRow, 1).setValue('作成日時:');
    summarySheet.getRange(currentRow, 2).setValue(meeting.createdAt);
    currentRow++;

    currentRow++; // 空行

    // 参加者セクション
    summarySheet.getRange(currentRow, 1).setValue('【参加者一覧】');
    summarySheet.getRange(currentRow, 1).setFontWeight('bold').setBackground('#34a853').setFontColor('white');
    currentRow++;

    summarySheet.getRange(currentRow, 1).setValue('参加者名');
    summarySheet.getRange(currentRow, 1).setFontWeight('bold').setBackground('#d9ead3');
    currentRow++;

    participants.forEach(p => {
      summarySheet.getRange(currentRow, 1).setValue(p.participantName);
      currentRow++;
    });

    currentRow++; // 空行

    // 付箋セクション（発表済みのみ）
    summarySheet.getRange(currentRow, 1).setValue('【付箋一覧（発表済み）】');
    summarySheet.getRange(currentRow, 1, 1, 3).mergeAcross();
    summarySheet.getRange(currentRow, 1).setFontWeight('bold').setBackground('#fbbc04').setFontColor('white');
    currentRow++;

    summarySheet.getRange(currentRow, 1, 1, 3).setValues([['枕詞', '内容', '参加者名']]);
    summarySheet.getRange(currentRow, 1, 1, 3).setFontWeight('bold').setBackground('#fff2cc');
    currentRow++;

    // 発表済みの付箋のみフィルタリング
    const presentedStickies = stickies.filter(s => s.presented === 'yes');
    presentedStickies.forEach(s => {
      summarySheet.getRange(currentRow, 1).setValue(s.prefixType);
      summarySheet.getRange(currentRow, 2).setValue(s.content);
      summarySheet.getRange(currentRow, 3).setValue(s.participantName);
      currentRow++;
    });

    currentRow++; // 空行

    // 提案・質問・回答セクション
    summarySheet.getRange(currentRow, 1).setValue('【提案・質問・回答】');
    summarySheet.getRange(currentRow, 1, 1, 4).mergeAcross();
    summarySheet.getRange(currentRow, 1).setFontWeight('bold').setBackground('#ea4335').setFontColor('white');
    currentRow++;

    summarySheet.getRange(currentRow, 1, 1, 4).setValues([['種別', '内容', '参加者名', '対象付箋ID/親提案ID']]);
    summarySheet.getRange(currentRow, 1, 1, 4).setFontWeight('bold').setBackground('#f4cccc');
    currentRow++;

    proposals.forEach(p => {
      summarySheet.getRange(currentRow, 1).setValue(p.type);
      summarySheet.getRange(currentRow, 2).setValue(p.content);
      summarySheet.getRange(currentRow, 3).setValue(p.participantName);
      const reference = p.parentProposalId ? `親提案: ${p.parentProposalId}` : (p.stickyId ? `付箋: ${p.stickyId}` : '');
      summarySheet.getRange(currentRow, 4).setValue(reference);
      currentRow++;
    });

    currentRow++; // 空行

    // 最終決定セクション
    summarySheet.getRange(currentRow, 1).setValue('【最終決定】');
    summarySheet.getRange(currentRow, 1, 1, 3).mergeAcross();
    summarySheet.getRange(currentRow, 1).setFontWeight('bold').setBackground('#9900ff').setFontColor('white');
    currentRow++;

    if (decision) {
      summarySheet.getRange(currentRow, 1).setValue('決定内容:');
      summarySheet.getRange(currentRow, 2, 1, 2).mergeAcross();
      summarySheet.getRange(currentRow, 2).setValue(decision.content);
      summarySheet.getRange(currentRow, 2).setWrap(true);
      currentRow++;

      summarySheet.getRange(currentRow, 1).setValue('決定者:');
      summarySheet.getRange(currentRow, 2).setValue(decision.decisionMaker);
      currentRow++;

      summarySheet.getRange(currentRow, 1).setValue('決定日時:');
      summarySheet.getRange(currentRow, 2).setValue(decision.timestamp);
      currentRow++;
    } else {
      summarySheet.getRange(currentRow, 1).setValue('決定がまだ記録されていません');
      currentRow++;
    }

    // 列幅を調整
    summarySheet.setColumnWidth(1, 150);
    summarySheet.setColumnWidth(2, 400);
    summarySheet.setColumnWidth(3, 150);
    summarySheet.setColumnWidth(4, 200);

    return {
      success: true,
      sheetName: sheetName,
      message: '会議サマリーシートを作成しました'
    };

  } catch (error) {
    Logger.log('createMeetingSummarySheet error: ' + error.message);
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

// ===== 発表管理 =====

// 発表中の付箋を設定
function setPresentingSticky(meetingId, stickyId, participantName) {
  try {
    if (!meetingId) {
      return { success: false, message: 'meetingId が指定されていません' };
    }

    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName('会議室');
    if (!sheet) {
      return { success: false, message: '会議室シートが見つかりません' };
    }

    // 会議室シートの構造: A=meetingId, B=topic, C=decisionMaker, D=timeLimit, E=status, F=phase, G=createdAt, H=startedAt, I=presentingStickyId, J=presentingParticipant
    const data = sheet.getDataRange().getValues();
    const searchId = String(meetingId);
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === searchId) {
        // I列に発表中のstickyId、J列に発表者名を設定
        sheet.getRange(i + 1, 9).setValue(stickyId || ''); // I列
        sheet.getRange(i + 1, 10).setValue(participantName || ''); // J列

        // 付箋を発表済みにマーク（stickyIdが空でない場合）
        if (stickyId) {
          const stickySheet = ss.getSheetByName('付箋');
          if (stickySheet) {
            const stickyData = stickySheet.getDataRange().getValues();
            // 付箋シートの構造: A=stickyId, B=meetingId, C=participantName, D=content, E=prefixType, F=timestamp, G=presented
            for (let j = 1; j < stickyData.length; j++) {
              if (stickyData[j][0] === stickyId) {
                stickySheet.getRange(j + 1, 7).setValue('yes'); // G列に発表済みマーク
                break;
              }
            }
          }
        }

        return {
          success: true,
          message: '発表中の付箋を設定しました',
          stickyId: stickyId,
          participantName: participantName
        };
      }
    }
    return { success: false, message: '会議が見つかりません' };
  } catch (error) {
    Logger.log('setPresentingSticky error: ' + error.message);
    return { success: false, message: 'エラー: ' + error.message };
  }
}

// 発表中の付箋を取得
function getPresentingSticky(meetingId) {
  try {
    if (!meetingId) {
      return { success: false, message: 'meetingId が指定されていません' };
    }

    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName('会議室');
    if (!sheet) {
      return { success: false, message: '会議室シートが見つかりません' };
    }

    const data = sheet.getDataRange().getValues();
    const searchId = String(meetingId);
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === searchId) {
        const presentingStickyId = data[i][8]; // I列
        const presentingParticipant = data[i][9]; // J列

        if (!presentingStickyId) {
          return { success: true, presenting: null };
        }

        // 付箋の詳細情報を取得
        const stickySheet = ss.getSheetByName('付箋');
        if (!stickySheet) {
          return { success: false, message: '付箋シートが見つかりません' };
        }

        const stickyData = stickySheet.getDataRange().getValues();
        for (let j = 1; j < stickyData.length; j++) {
          if (stickyData[j][0] === presentingStickyId) {
            return {
              success: true,
              presenting: {
                stickyId: stickyData[j][0],
                meetingId: stickyData[j][1],
                participantName: stickyData[j][2],
                content: stickyData[j][3],
                prefixType: stickyData[j][4],
                timestamp: stickyData[j][5] ? stickyData[j][5].toString() : '',
                presentingParticipant: presentingParticipant
              }
            };
          }
        }
        return { success: true, presenting: null, message: '付箋が見つかりません' };
      }
    }
    return { success: false, message: '会議が見つかりません' };
  } catch (error) {
    Logger.log('getPresentingSticky error: ' + error.message);
    return { success: false, message: 'エラー: ' + error.message };
  }
}

// 発表済みの付箋のみを取得
function getPresentedStickies(meetingId) {
  try {
    if (!meetingId) {
      return { success: false, message: 'meetingId が指定されていません' };
    }

    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName('付箋');
    if (!sheet) {
      return { success: true, stickies: [] };
    }

    const data = sheet.getDataRange().getValues();
    const stickies = [];
    const searchId = String(meetingId);

    // 付箋シートの構造: A=stickyId, B=meetingId, C=participantName, D=content, E=prefixType, F=timestamp, G=presented
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][1]) === searchId && data[i][6] === 'yes') { // G列が'yes'の付箋のみ
        stickies.push({
          stickyId: data[i][0],
          meetingId: data[i][1],
          participantName: data[i][2],
          content: data[i][3],
          prefixType: data[i][4],
          timestamp: data[i][5] ? data[i][5].toString() : '',
          presented: data[i][6] || ''
        });
      }
    }

    return {
      success: true,
      stickies: stickies
    };
  } catch (error) {
    Logger.log('getPresentedStickies error: ' + error.message);
    return {
      success: false,
      message: 'エラー: ' + error.message
    };
  }
}

// ===== タイマー管理 =====

// タイマー開始を記録
function startTimerForMeeting(meetingId) {
  try {
    if (!meetingId) {
      return { success: false, message: 'meetingId が指定されていません' };
    }

    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName('会議室');
    if (!sheet) {
      return { success: false, message: '会議室シートが見つかりません' };
    }

    // 会議室シートの構造: A=meetingId, ..., K=timerStarted
    const data = sheet.getDataRange().getValues();
    const searchId = String(meetingId);
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === searchId) {
        sheet.getRange(i + 1, 11).setValue('yes'); // K列にタイマー開始フラグ
        return {
          success: true,
          message: 'タイマーを開始しました'
        };
      }
    }
    return { success: false, message: '会議が見つかりません' };
  } catch (error) {
    Logger.log('startTimerForMeeting error: ' + error.message);
    return { success: false, message: 'エラー: ' + error.message };
  }
}

// タイマー開始状態を取得
function getTimerStatus(meetingId) {
  try {
    if (!meetingId) {
      return { success: false, message: 'meetingId が指定されていません' };
    }

    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const sheet = ss.getSheetByName('会議室');
    if (!sheet) {
      return { success: false, message: '会議室シートが見つかりません' };
    }

    const data = sheet.getDataRange().getValues();
    const searchId = String(meetingId);
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]) === searchId) {
        const timerStarted = data[i][10] === 'yes'; // K列
        return {
          success: true,
          timerStarted: timerStarted
        };
      }
    }
    return { success: false, message: '会議が見つかりません' };
  } catch (error) {
    Logger.log('getTimerStatus error: ' + error.message);
    return { success: false, message: 'エラー: ' + error.message };
  }
}

// ===== 発表順番管理 =====

// 付箋を発表して次の参加者に移動
function presentStickyAndMoveNext(meetingId, stickyId, participantName, facilitatorName) {
  try {
    // まず付箋を発表
    const presentResult = setPresentingSticky(meetingId, stickyId, participantName);
    if (!presentResult.success) {
      return presentResult;
    }

    // 次の参加者に移動
    const moveResult = moveToNextPresenter(meetingId, facilitatorName);

    return {
      success: true,
      message: '付箋を発表しました',
      stickyId: stickyId,
      participantName: participantName,
      nextPresenter: moveResult.success ? moveResult.currentPresenter : null,
      roundCompleted: moveResult.roundCompleted || false
    };
  } catch (error) {
    Logger.log('presentStickyAndMoveNext error: ' + error.message);
    return { success: false, message: 'エラー: ' + error.message };
  }
}

// パス処理（次の参加者に移動）
function passPresentation(meetingId, facilitatorName) {
  try {
    // パス状態を記録
    recordPassStatus(meetingId, facilitatorName);
    return moveToNextPresenter(meetingId, facilitatorName);
  } catch (error) {
    Logger.log('passPresentation error: ' + error.message);
    return { success: false, message: 'エラー: ' + error.message };
  }
}

// パス状態を記録
function recordPassStatus(meetingId, participantName) {
  try {
    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);

    // 現在のラウンドを取得
    const meetingSheet = ss.getSheetByName('会議室');
    if (!meetingSheet) {
      return { success: false, message: '会議室シートが見つかりません' };
    }

    const meetingData = meetingSheet.getDataRange().getValues();
    const searchId = String(meetingId);
    let currentRound = 1;
    for (let i = 1; i < meetingData.length; i++) {
      if (String(meetingData[i][0]) === searchId) {
        currentRound = meetingData[i][12] || 1; // M列
        break;
      }
    }

    // パス状態シートに記録
    const passStatusSheet = ss.getSheetByName('パス状態');
    if (!passStatusSheet) {
      initializeSheets();
      return recordPassStatus(meetingId, participantName);
    }

    const passData = passStatusSheet.getDataRange().getValues();

    // 既に記録されているかチェック
    for (let i = 1; i < passData.length; i++) {
      if (passData[i][0] === meetingId &&
          passData[i][1] === currentRound &&
          passData[i][2] === participantName) {
        // 既に記録済み
        return { success: true, message: '既に記録済み' };
      }
    }

    // 新規記録
    passStatusSheet.appendRow([
      meetingId,
      currentRound,
      participantName,
      'yes',
      new Date()
    ]);

    return { success: true, message: 'パス状態を記録しました' };
  } catch (error) {
    Logger.log('recordPassStatus error: ' + error.message);
    return { success: false, message: 'エラー: ' + error.message };
  }
}

// パス状態を取得
function getPassStatus(meetingId, facilitatorName) {
  try {
    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);

    // 現在のラウンドを取得
    const meetingSheet = ss.getSheetByName('会議室');
    if (!meetingSheet) {
      return { success: false, message: '会議室シートが見つかりません' };
    }

    const meetingData = meetingSheet.getDataRange().getValues();
    const searchId = String(meetingId);
    let currentRound = 1;
    for (let i = 1; i < meetingData.length; i++) {
      if (String(meetingData[i][0]) === searchId) {
        currentRound = meetingData[i][12] || 1; // M列
        break;
      }
    }

    // 全参加者リストを取得
    const participantSheet = ss.getSheetByName('参加者');
    if (!participantSheet) {
      return { success: false, message: '参加者シートが見つかりません' };
    }

    const participantData = participantSheet.getDataRange().getValues();
    const allParticipants = [];
    for (let i = 1; i < participantData.length; i++) {
      if (String(participantData[i][1]) === searchId) {
        allParticipants.push(participantData[i][2]);
      }
    }

    // パス状態を取得
    const passStatusSheet = ss.getSheetByName('パス状態');
    const passStatus = [];

    if (passStatusSheet) {
      const passData = passStatusSheet.getDataRange().getValues();
      const searchId3 = String(meetingId);
      for (let i = 1; i < passData.length; i++) {
        if (String(passData[i][0]) === searchId3 && passData[i][1] === currentRound) {
          passStatus.push({
            participantName: passData[i][2],
            passed: passData[i][3] === 'yes',
            timestamp: passData[i][4] ? passData[i][4].toString() : ''
          });
        }
      }
    }

    // パスした参加者のリスト
    const passedParticipants = passStatus.filter(p => p.passed).map(p => p.participantName);

    // 全員がパスしたかどうか
    const allPassed = allParticipants.length > 0 &&
                      allParticipants.every(p => passedParticipants.includes(p));

    return {
      success: true,
      currentRound: currentRound,
      totalParticipants: allParticipants.length,
      passedCount: passedParticipants.length,
      passedParticipants: passedParticipants,
      allParticipants: allParticipants,
      allPassed: allPassed,
      passStatus: passStatus
    };
  } catch (error) {
    Logger.log('getPassStatus error: ' + error.message);
    return { success: false, message: 'エラー: ' + error.message };
  }
}

// 新しいラウンドが始まったらパス状態をリセット（moveToNextPresenterで自動的に新しいラウンドになる）

// 発表フェーズを開始（最初の発表者を設定）
function startPresentationPhase(meetingId, facilitatorName) {
  try {
    if (!meetingId || !facilitatorName) {
      return { success: false, message: 'meetingId または facilitatorName が指定されていません' };
    }

    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);

    // 参加者リストを取得（参加順）
    const participantSheet = ss.getSheetByName('参加者');
    if (!participantSheet) {
      return { success: false, message: '参加者シートが見つかりません' };
    }

    const participantData = participantSheet.getDataRange().getValues();
    const participants = [];
    const searchId = String(meetingId);
    for (let i = 1; i < participantData.length; i++) {
      if (String(participantData[i][1]) === searchId && participantData[i][2] !== facilitatorName) {
        participants.push(participantData[i][2]); // 参加者名
      }
    }

    // ファシリテーターを最後に追加
    participants.push(facilitatorName);

    if (participants.length === 0) {
      return { success: false, message: '参加者がいません' };
    }

    // 会議室シートで現在の発表者を設定
    const meetingSheet = ss.getSheetByName('会議室');
    if (!meetingSheet) {
      return { success: false, message: '会議室シートが見つかりません' };
    }

    const meetingData = meetingSheet.getDataRange().getValues();
    const searchId2 = String(meetingId);
    for (let i = 1; i < meetingData.length; i++) {
      if (String(meetingData[i][0]) === searchId2) {
        meetingSheet.getRange(i + 1, 12).setValue(participants[0]); // L列: currentPresenter
        meetingSheet.getRange(i + 1, 13).setValue(1); // M列: presentationRound
        return {
          success: true,
          currentPresenter: participants[0],
          allParticipants: participants,
          round: 1
        };
      }
    }

    return { success: false, message: '会議が見つかりません' };
  } catch (error) {
    Logger.log('startPresentationPhase error: ' + error.message);
    return { success: false, message: 'エラー: ' + error.message };
  }
}

// 次の発表者に移動（発表 or パス後に呼ばれる）
function moveToNextPresenter(meetingId, facilitatorName) {
  try {
    if (!meetingId || !facilitatorName) {
      return { success: false, message: 'meetingId または facilitatorName が指定されていません' };
    }

    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);

    // 参加者リストを取得（参加順）
    const participantSheet = ss.getSheetByName('参加者');
    if (!participantSheet) {
      return { success: false, message: '参加者シートが見つかりません' };
    }

    const participantData = participantSheet.getDataRange().getValues();
    const participants = [];
    const searchId = String(meetingId);
    for (let i = 1; i < participantData.length; i++) {
      if (String(participantData[i][1]) === searchId && participantData[i][2] !== facilitatorName) {
        participants.push(participantData[i][2]);
      }
    }
    participants.push(facilitatorName);

    // 現在の発表者とラウンドを取得
    const meetingSheet = ss.getSheetByName('会議室');
    if (!meetingSheet) {
      return { success: false, message: '会議室シートが見つかりません' };
    }

    const meetingData = meetingSheet.getDataRange().getValues();
    const searchId2 = String(meetingId);
    for (let i = 1; i < meetingData.length; i++) {
      if (String(meetingData[i][0]) === searchId2) {
        const currentPresenter = meetingData[i][11]; // L列
        const currentRound = meetingData[i][12] || 1; // M列

        // 現在の発表者のインデックスを探す
        const currentIndex = participants.indexOf(currentPresenter);
        if (currentIndex === -1) {
          return { success: false, message: '現在の発表者が見つかりません' };
        }

        // 次の発表者を決定
        let nextIndex = currentIndex + 1;
        let nextRound = currentRound;
        let roundCompleted = false;

        if (nextIndex >= participants.length) {
          // 全員終了 → 次のラウンドへ
          nextIndex = 0;
          nextRound = currentRound + 1;
          roundCompleted = true;
        }

        const nextPresenter = participants[nextIndex];

        // 更新
        meetingSheet.getRange(i + 1, 12).setValue(nextPresenter); // L列
        meetingSheet.getRange(i + 1, 13).setValue(nextRound); // M列

        return {
          success: true,
          currentPresenter: nextPresenter,
          round: nextRound,
          roundCompleted: roundCompleted,
          allParticipants: participants
        };
      }
    }

    return { success: false, message: '会議が見つかりません' };
  } catch (error) {
    Logger.log('moveToNextPresenter error: ' + error.message);
    return { success: false, message: 'エラー: ' + error.message };
  }
}

// 現在の発表者情報を取得
function getCurrentPresenter(meetingId, facilitatorName) {
  try {
    if (!meetingId) {
      return { success: false, message: 'meetingId が指定されていません' };
    }

    const spreadsheetId = getSpreadsheetId();
    if (!spreadsheetId) {
      return { success: false, message: 'SPREADSHEET_ID not set' };
    }

    const ss = SpreadsheetApp.openById(spreadsheetId);
    const meetingSheet = ss.getSheetByName('会議室');
    if (!meetingSheet) {
      return { success: false, message: '会議室シートが見つかりません' };
    }

    const meetingData = meetingSheet.getDataRange().getValues();
    const searchId2 = String(meetingId);
    for (let i = 1; i < meetingData.length; i++) {
      if (String(meetingData[i][0]) === searchId2) {
        const currentPresenter = meetingData[i][11] || ''; // L列
        const round = meetingData[i][12] || 0; // M列

        // 参加者リストも取得
        const participantSheet = ss.getSheetByName('参加者');
        const participantData = participantSheet ? participantSheet.getDataRange().getValues() : [];
        const participants = [];
        for (let j = 1; j < participantData.length; j++) {
          if (String(participantData[j][1]) === searchId2 && participantData[j][2] !== facilitatorName) {
            participants.push(participantData[j][2]);
          }
        }
        if (facilitatorName) {
          participants.push(facilitatorName);
        }

        return {
          success: true,
          currentPresenter: currentPresenter,
          round: round,
          allParticipants: participants
        };
      }
    }

    return { success: false, message: '会議が見つかりません' };
  } catch (error) {
    Logger.log('getCurrentPresenter error: ' + error.message);
    return { success: false, message: 'エラー: ' + error.message };
  }
}

// ===== ユーティリティ =====

function getSpreadsheetUrl() {
  const ss = getSpreadsheet();
  return ss.getUrl();
}
