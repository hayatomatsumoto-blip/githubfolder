// ★★★ この doGet(e) 関数を、既存のものと完全に置き換えてください ★★★
/**
 * Webアプリにアクセスしたときに呼ばれる関数
 * URLのパラメータを見て、表示するHTMLを切り替えるルーターとして機能する
 * @param {Object} e - URLパラメータなどを含むイベントオブジェクト
 */
function doGet(e) {
  try {
    const page = e.parameter.page;

    if (page === 'ai') {
      return HtmlService.createHtmlOutputFromFile('ai_interface')
        .setTitle('AI Project Modifier');
    } else if (page === 'survey') {
      return HtmlService.createHtmlOutputFromFile('survey')
        .setTitle('AI勉強会 事前アンケート')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
    } else {
      const template = HtmlService.createTemplateFromFile('index');
      console.log('テンプレート作成完了');
      
      const htmlOutput = template.evaluate()
          .setTitle('ヨシカワ 変動費入力アプリ')
        .addMetaTag('viewport', 'width=device-width, initial-scale=1');
      
      console.log('HTML出力作成完了');
      return htmlOutput;
    }
  } catch (err) {
    console.error('doGet Error:', err.toString());
    return HtmlService.createHtmlOutput(`<h1>エラーが発生しました</h1><p>${err.message}</p>`);
  }
}

/**
 * 変動費項目のヘッダー情報を取得する関数
 */
function getVariableCostHeaders() {
  try {
    console.log('=== getVariableCostHeaders 開始 ===');
    
    // まず、利用可能なスプレッドシートを確認
    const allSpreadsheets = DriveApp.getFilesByType(MimeType.GOOGLE_SHEETS);
    console.log('利用可能なGoogleスプレッドシートの数:', allSpreadsheets.hasNext() ? '複数存在' : 'なし');

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    console.log('アクティブなスプレッドシート名:', ss.getName());
    console.log('アクティブなスプレッドシートID:', ss.getId());
    console.log('アクティブなスプレッドシートURL:', ss.getUrl());
    
    let sheet = ss.getSheetByName('変動費記録シート');
    
    if (!sheet) {
      console.log('変動費記録シートが見つかりません');
      // シートが存在しない場合は、デフォルトのヘッダーを作成
      sheet = ss.insertSheet('変動費記録シート');
      const defaultHeaders = [
        '記録日時', '作業日付', '備考', '合計',
        '外注費', '接待交際費', '雑費', '消耗品費（文具・現場備品）', 
        '車両費（ガソリン）', 'アルバイト費', '廃材処分費', 'レンタル賃料（トラック・現場工具）'
      ];
      sheet.appendRow(defaultHeaders);
      console.log('デフォルトヘッダーを作成しました');
      return defaultHeaders;
    }
    
    console.log('変動費記録シートが見つかりました');
    console.log('シート名:', sheet.getName());
    console.log('シートID:', sheet.getSheetId());
    
    // 既存のヘッダー行を取得
    const headerRow = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const filteredHeaders = headerRow.filter(header => header && header.toString().trim() !== '');
    console.log('取得したヘッダー:', filteredHeaders);
    console.log('=== getVariableCostHeaders 完了 ===');
    return filteredHeaders;

  } catch (e) {
    console.error('getVariableCostHeaders Error: ' + e.toString());
    console.error('エラーの詳細:', e.stack);
    // エラー時はデフォルトのヘッダーを返す
    return [
      '記録日時', '作業日付', '備考', '合計',
      '外注費', '接待交際費', '雑費', '消耗品費（文具・現場備品）', 
      '車両費（ガソリン）', 'アルバイト費', '廃材処分費', 'レンタル賃料（トラック・現場工具）'
    ];
  }
}

/**
 * 変動費記録データを最新日順に取得する関数
 */
function getVariableCostRecords() {
  try {
    console.log('=== getVariableCostRecords 開始 ===');
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    console.log('アクティブなスプレッドシート名:', ss.getName());
    console.log('アクティブなスプレッドシートID:', ss.getId());
    
    let sheet = ss.getSheetByName('変動費記録シート');
    
    if (!sheet) {
      console.log('変動費記録シートが見つかりません');
      return [];
    }
    
    console.log('シート名:', sheet.getName());
    console.log('シートID:', sheet.getSheetId());
    
    const lastRow = sheet.getLastRow();
    const lastColumn = sheet.getLastColumn();
    console.log('最終行数:', lastRow);
    console.log('最終列数:', lastColumn);
    
    if (lastRow < 2) {
      console.log('データ行がありません（ヘッダーのみ）');
      return [];
    }
    
    // データ取得の開始時間を記録
    const startTime = new Date();
    console.log('データ取得開始時刻:', startTime);
    
    // ヘッダー行を除いてデータを取得
    const dataRange = sheet.getRange(2, 1, lastRow - 1, lastColumn);
    console.log('データ取得範囲:', `R2C1:R${lastRow}C${lastColumn}`);
    
    const data = dataRange.getValues();
    const endTime = new Date();
    console.log('データ取得完了時刻:', endTime);
    console.log('データ取得にかかった時間:', endTime - startTime, 'ミリ秒');
    
    console.log('取得したデータ行数:', data.length);
    console.log('取得したデータ列数:', data[0] ? data[0].length : 0);
    
    // データの内容をログ出力（デバッグ用）
    if (data.length > 0) {
      console.log('最初のデータ行:', data[0]);
      console.log('最後のデータ行:', data[data.length - 1]);
      
      // 各行の作業日付をチェック（最初の5行のみ）
      const checkRows = Math.min(5, data.length);
      for (let i = 0; i < checkRows; i++) {
        const row = data[i];
        const workDate = row[1];
        console.log(`行${i + 2}の作業日付:`, workDate, '型:', typeof workDate, '値:', workDate);
        
        // 作業日付の形式を確認
        if (workDate) {
          try {
            let parsedDate;
            if (workDate instanceof Date) {
              parsedDate = workDate;
            } else if (typeof workDate === 'string' && workDate.trim()) {
              const dateStr = workDate.trim();
              if (dateStr.includes('/')) {
                if (dateStr.includes('2025/')) {
                  // "2025/08/01" 形式の場合
                  parsedDate = new Date(dateStr);
                } else {
                  // "8/1" 形式の場合
                  const [month, day] = dateStr.split('/');
                  parsedDate = new Date(2025, parseInt(month) - 1, parseInt(day));
                }
              } else {
                parsedDate = new Date(dateStr);
              }
            } else {
              parsedDate = new Date(workDate);
            }
            
            console.log(`  -> パース結果:`, parsedDate, '有効:', !isNaN(parsedDate.getTime()));
          } catch (e) {
            console.log(`  -> パースエラー:`, e.message);
          }
        } else {
          console.log(`  -> 作業日付が空です`);
        }
      }
    }
    
    console.log('ソート処理開始');
    const sortStartTime = new Date();
    
    // 作業日付でソート（最新日順）
    data.sort((a, b) => {
      let dateA, dateB;
      
      // 作業日付の処理を改善
      try {
        if (a[1] instanceof Date) {
          dateA = a[1];
        } else if (typeof a[1] === 'string' && a[1].trim()) {
          // 文字列の場合、様々な形式を試す
          const dateStr = a[1].trim();
          if (dateStr.includes('/')) {
            if (dateStr.includes('2025/')) {
              // "2025/08/01" 形式の場合
              dateA = new Date(dateStr);
            } else {
              // "8/1" 形式の場合
              const [month, day] = dateStr.split('/');
              dateA = new Date(2025, parseInt(month) - 1, parseInt(day));
            }
          } else {
            dateA = new Date(dateStr);
          }
        } else {
          dateA = new Date(0); // 無効な日付の場合
        }
        
        if (b[1] instanceof Date) {
          dateB = b[1];
        } else if (typeof b[1] === 'string' && b[1].trim()) {
          const dateStr = b[1].trim();
          if (dateStr.includes('/')) {
            if (dateStr.includes('2025/')) {
              // "2025/08/01" 形式の場合
              dateB = new Date(dateStr);
            } else {
              // "8/1" 形式の場合
              const [month, day] = dateStr.split('/');
              dateB = new Date(2025, parseInt(month) - 1, parseInt(day));
            }
          } else {
            dateB = new Date(dateStr);
          }
        } else {
          dateB = new Date(0);
        }
        
        return dateB - dateA; // 降順（最新日が上）
  } catch (e) {
        console.log('ソート処理でエラー:', e.message);
        return 0;
      }
    });
    
    const sortEndTime = new Date();
    console.log('ソート処理完了時刻:', sortEndTime);
    console.log('ソート処理にかかった時間:', sortEndTime - sortStartTime, 'ミリ秒');
    
    // 最新の20件のみ返す
    const result = data.slice(0, 20);
    console.log('返却するデータ件数:', result.length);
    
    // 返却するデータの内容も確認
    if (result.length > 0) {
      console.log('返却する最初のデータ:', result[0]);
      console.log('返却する最後のデータ:', result[data.length - 1]);
    }
    
    // 戻り値の型と内容を確認
    console.log('戻り値の型:', typeof result);
    console.log('戻り値が配列か:', Array.isArray(result));
    console.log('戻り値の長さ:', result.length);
    
    console.log('=== getVariableCostRecords 完了 ===');
    
    // 確実に配列を返す
    if (!Array.isArray(result)) {
      console.error('戻り値が配列ではありません。空配列を返します。');
    return [];
  }
    
    // フロントエンドでの処理を簡単にするため、日付を文字列に変換
    const processedResult = result.map(row => {
      const newRow = [...row];
      
      // 記録日時を統一された形式に変換
      if (newRow[0] instanceof Date) {
        // 記録日時を日本時間の統一形式（YYYY/MM/DD HH:MM:SS）に変換
        const japanTime = new Date(newRow[0].getTime() + (9 * 60 * 60 * 1000));
        const year = japanTime.getFullYear();
        const month = String(japanTime.getMonth() + 1).padStart(2, '0');
        const day = String(japanTime.getDate()).padStart(2, '0');
        const hour = String(japanTime.getHours()).padStart(2, '0');
        const minute = String(japanTime.getMinutes()).padStart(2, '0');
        const second = String(japanTime.getSeconds()).padStart(2, '0');
        newRow[0] = `${year}/${month}/${day} ${hour}:${minute}:${second}`;
      } else if (typeof newRow[0] === 'string') {
        // 文字列の場合、統一された形式に変換を試みる
        try {
          const date = new Date(newRow[0]);
          if (!isNaN(date.getTime())) {
            const japanTime = new Date(date.getTime() + (9 * 60 * 60 * 1000));
            const year = japanTime.getFullYear();
            const month = String(japanTime.getMonth() + 1).padStart(2, '0');
            const day = String(japanTime.getDate()).padStart(2, '0');
            const hour = String(japanTime.getHours()).padStart(2, '0');
            const minute = String(japanTime.getMinutes()).padStart(2, '0');
            const second = String(japanTime.getSeconds()).padStart(2, '0');
            newRow[0] = `${year}/${month}/${day} ${hour}:${minute}:${second}`;
          }
        } catch (e) {
          console.log('記録日時の文字列変換でエラー:', e.message);
        }
      }
      
      if (newRow[1] instanceof Date) {
        // 作業日付を日本時間のYYYY-MM-DD形式に変換
        const japanTime = new Date(newRow[1].getTime() + (9 * 60 * 60 * 1000));
        newRow[1] = japanTime.toISOString().split('T')[0];
      }
      return newRow;
    });
    
    console.log('処理後の戻り値の型:', typeof processedResult);
    console.log('処理後の戻り値が配列か:', Array.isArray(processedResult));
    console.log('処理後の戻り値の長さ:', processedResult.length);
    
    return processedResult;
    
  } catch (e) {
    console.error('getVariableCostRecords Error: ' + e.toString());
    console.error('エラーの詳細:', e.stack);
    return [];
  }
}

/**
 * 変動費記録データを最新日順に取得する関数（シンプル版）
 */
function getVariableCostRecordsSimple() {
  try {
    console.log('=== getVariableCostRecordsSimple 開始 ===');
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName('変動費記録シート');
    
    if (!sheet) {
      console.log('変動費記録シートが見つかりません');
      return [];
    }
    
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      console.log('データ行がありません（ヘッダーのみ）');
      return [];
    }
    
    // データを取得（ヘッダー行を除く）
    const data = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn()).getValues();
    console.log('取得したデータ行数:', data.length);
    
    // 作業日付でソート（最新日順）
    data.sort((a, b) => {
      const dateA = a[1] instanceof Date ? a[1] : new Date(a[1]);
      const dateB = b[1] instanceof Date ? b[1] : new Date(b[1]);
      return dateB - dateA;
    });
    
    // 最新の20件のみ返す
    const result = data.slice(0, 20);
    console.log('返却するデータ件数:', result.length);
    
    // 日付を文字列に変換
    const processedResult = result.map(row => {
      const newRow = [...row];
      if (newRow[0] instanceof Date) {
        newRow[0] = newRow[0].toISOString();
      }
      if (newRow[1] instanceof Date) {
        newRow[1] = newRow[1].toISOString().split('T')[0];
      }
      return newRow;
    });
    
    console.log('=== getVariableCostRecordsSimple 完了 ===');
    return processedResult;
    
  } catch (e) {
    console.error('getVariableCostRecordsSimple Error:', e.toString());
    return [];
  }
}

/**
 * フォームから変動費データを受け取り、スプレッドシートに書き込む関数
 */
function saveVariableCost(data) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('変動費記録シート');
    
    if (!sheet) {
      sheet = ss.insertSheet('変動費記録シート');
      const headers = getVariableCostHeaders();
      sheet.appendRow(headers);
    }
    
    // ヘッダーを取得
    const headers = getVariableCostHeaders();
    
    // 金額項目の列インデックスを特定
    const amountColumnIndices = [];
    const amountColumnNames = [];
    
    headers.forEach((header, index) => {
      if (index > 3 && header !== '記録日時' && header !== '作業日付' && header !== '備考' && header !== '合計') {
        amountColumnIndices.push(index);
        amountColumnNames.push(header);
      }
    });
    
    // 合計を計算
    let total = 0;
    amountColumnNames.forEach(columnName => {
      const value = data[columnName] || 0;
      total += Number(value) || 0;
    });
    
    // 新しい行のデータを構築
    const newRow = new Array(headers.length).fill('');
    newRow[0] = new Date(); // 記録日時
    newRow[1] = data.reportDate; // 作業日付
    newRow[2] = data.notes || ''; // 備考
    newRow[3] = total; // 合計
    
    // 金額項目の値を設定
    amountColumnNames.forEach((columnName, index) => {
      const columnIndex = amountColumnIndices[index];
      if (columnIndex < newRow.length) {
        newRow[columnIndex] = data[columnName] || 0;
      }
    });
    
    sheet.appendRow(newRow);
    
    return { status: 'success', message: '変動費を記録しました。' };
    
  } catch (e) {
    console.error('saveVariableCost Error: ' + e.toString() + ' Stack: ' + e.stack);
    return { status: 'error', message: 'エラーが発生しました: ' + e.message };
  }
}

/**
 * デバッグ用: スプレッドシートの情報を詳細に調査する関数
 */
function debugSpreadsheetInfo() {
  try {
    console.log('=== スプレッドシート情報の調査開始 ===');
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    console.log('アクティブなスプレッドシート名:', ss.getName());
    console.log('スプレッドシートURL:', ss.getUrl());
    console.log('スプレッドシートID:', ss.getId());
    
    const sheets = ss.getSheets();
    console.log('シート一覧:');
    sheets.forEach((sheet, index) => {
      console.log(`  ${index + 1}. ${sheet.getName()} (ID: ${sheet.getSheetId()})`);
    });
    
    const targetSheet = ss.getSheetByName('変動費記録シート');
    if (targetSheet) {
      console.log('変動費記録シートが見つかりました');
      console.log('最終行数:', targetSheet.getLastRow());
      console.log('最終列数:', targetSheet.getLastColumn());
      
      // ヘッダー行の詳細
      const headerRow = targetSheet.getRange(1, 1, 1, targetSheet.getLastColumn()).getValues()[0];
      console.log('ヘッダー行:', headerRow);
      
      // データ行の詳細（最初の3行）
      if (targetSheet.getLastRow() > 1) {
        const dataRows = targetSheet.getRange(2, 1, Math.min(3, targetSheet.getLastRow() - 1), targetSheet.getLastColumn()).getValues();
        console.log('データ行（最初の3行）:', dataRows);
      }
    } else {
      console.log('変動費記録シートが見つかりません');
    }
    
    console.log('=== スプレッドシート情報の調査完了 ===');
    return { status: 'success', message: 'デバッグ情報をコンソールに出力しました' };

  } catch (e) {
    console.error('debugSpreadsheetInfo Error:', e.toString());
    console.error('エラーの詳細:', e.stack);
    return { status: 'error', message: 'エラーが発生しました: ' + e.message };
  }
}

/**
 * AI勉強会 事前アンケートの回答をスプレッドシートに保存する関数
 */
function saveSurveyResponse(data) {
  try {
    console.log('=== saveSurveyResponse 開始 ===');
    console.log('受信データ:', data);

    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName('AI勉強会アンケート');

    if (!sheet) {
      sheet = ss.insertSheet('AI勉強会アンケート');
      const headers = [
        '回答日時',
        'お名前',
        '所属部署・役職',
        'AI使用頻度',
        '使用ツール',
        '使用場面',
        '活用用途',
        '自信度',
        '課題・不安',
        '勉強会への期待',
        'その他'
      ];
      sheet.appendRow(headers);

      const headerRange = sheet.getRange(1, 1, 1, headers.length);
      headerRange.setFontWeight('bold');
      headerRange.setBackground('#1A73E8');
      headerRange.setFontColor('#FFFFFF');
      sheet.setFrozenRows(1);

      console.log('アンケートシートを新規作成しました');
    }

    const newRow = [
      new Date(),
      data.name || '',
      data.department || '',
      data.frequency || '',
      data.tools || '',
      data.scene || '',
      data.usage || '',
      data.confidence || '',
      data.concerns || '',
      data.expectations || '',
      data.freetext || ''
    ];

    sheet.appendRow(newRow);

    console.log('アンケート回答を保存しました');
    console.log('=== saveSurveyResponse 完了 ===');

    return { status: 'success', message: 'アンケートの回答を保存しました。' };

  } catch (e) {
    console.error('saveSurveyResponse Error:', e.toString());
    console.error('エラーの詳細:', e.stack);
    return { status: 'error', message: 'エラーが発生しました: ' + e.message };
  }
}

/**
 * 変動費記録を更新する関数
 */
function updateVariableCostRecord(index, updatedRecord) {
  try {
    console.log('=== updateVariableCostRecord 開始 ===');
    console.log('更新するインデックス:', index);
    console.log('更新するデータ:', updatedRecord);
    console.log('更新するデータの型:', typeof updatedRecord);
    console.log('更新するデータの長さ:', updatedRecord ? updatedRecord.length : 'undefined');
    
    if (!updatedRecord || !Array.isArray(updatedRecord)) {
      console.error('更新データが無効です');
      return { status: 'error', message: '更新データが無効です' };
    }
    
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    console.log('スプレッドシート名:', ss.getName());
    console.log('スプレッドシートID:', ss.getId());
    
    let sheet = ss.getSheetByName('変動費記録シート');
    
    if (!sheet) {
      console.log('変動費記録シートが見つかりません');
      return { status: 'error', message: '変動費記録シートが見つかりません' };
    }
    
    console.log('シート名:', sheet.getName());
    console.log('最終行数:', sheet.getLastRow());
    console.log('最終列数:', sheet.getLastColumn());
    
    // 作業日付で該当する行を検索
    let targetRow = -1;
    const lastRow = sheet.getLastRow();
    
    if (lastRow < 2) {
      console.log('データ行がありません');
      return { status: 'error', message: 'データ行がありません' };
    }
    
    // 作業日付で行を特定（B列）
    const dataRange = sheet.getRange(2, 2, lastRow - 1, 1); // 作業日付列（B列）のみ
    const dateValues = dataRange.getValues();
    
    console.log('検索対象の作業日付データ:', dateValues);
    console.log('検索する作業日付:', updatedRecord[1]);
    console.log('検索する作業日付の型:', typeof updatedRecord[1]);
    
    for (let i = 0; i < dateValues.length; i++) {
      const cellDate = dateValues[i][0];
      console.log(`行${i + 2}の作業日付:`, cellDate, '型:', typeof cellDate);
      
      // 日付の正規化処理
      let normalizedCellDate, normalizedUpdatedDate;
      
      try {
        // セルの日付を正規化
        if (cellDate instanceof Date) {
          normalizedCellDate = cellDate;
        } else if (typeof cellDate === 'string' && cellDate.trim()) {
          normalizedCellDate = new Date(cellDate);
        } else {
          normalizedCellDate = null;
        }
        
        // 更新データの日付を正規化
        if (updatedRecord[1] instanceof Date) {
          normalizedUpdatedDate = updatedRecord[1];
        } else if (typeof updatedRecord[1] === 'string' && updatedRecord[1].trim()) {
          normalizedUpdatedDate = new Date(updatedRecord[1]);
        } else {
          normalizedUpdatedDate = null;
        }
        
        console.log(`行${i + 2}の正規化されたセル日付:`, normalizedCellDate);
        console.log(`正規化された更新日付:`, normalizedUpdatedDate);
        
        if (normalizedCellDate && normalizedUpdatedDate && !isNaN(normalizedCellDate.getTime()) && !isNaN(normalizedUpdatedDate.getTime())) {
          // 日付を比較（時刻は無視）
          const match = normalizedCellDate.getFullYear() === normalizedUpdatedDate.getFullYear() &&
                       normalizedCellDate.getMonth() === normalizedUpdatedDate.getMonth() &&
                       normalizedCellDate.getDate() === normalizedUpdatedDate.getDate();
          console.log(`行${i + 2}の作業日付比較結果:`, match);
          if (match) {
            targetRow = i + 2; // ヘッダー行を考慮
            break;
          }
        } else if (typeof cellDate === 'string' && typeof updatedRecord[1] === 'string') {
          // 文字列の場合の直接比較
          const match = cellDate.trim() === updatedRecord[1].trim();
          console.log(`行${i + 2}の作業日付文字列比較結果:`, match);
          if (match) {
            targetRow = i + 2; // ヘッダー行を考慮
            break;
          }
        }
      } catch (e) {
        console.log(`行${i + 2}の日付処理でエラー:`, e.message);
      }
    }
    
    if (targetRow === -1) {
      console.log('該当する記録が見つかりません');
      console.log('検索条件を満たす行がありませんでした');
      return { status: 'error', message: '該当する記録が見つかりません' };
    }
    
    console.log('更新対象行:', targetRow);
    
    // 記録日時 (updatedRecord[0]) が文字列の場合、Dateオブジェクトに変換して形式を統一
    if (typeof updatedRecord[0] === 'string') {
      let parsedDate;
      // "YYYY-MM-DDTHH:MM:SS.msZ" 形式のパースを試みる
      const isoMatch = updatedRecord[0].match(/^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2}):(\d{2})(?:\.(\d{0,3}))?Z?$/);
      // "YYYY/MM/DD HH:MM:SS" 形式のパースを試みる
      const slashMatch = updatedRecord[0].match(/^(\d{4})\/(\d{2})\/(\d{2}) (\d{2}):(\d{2}):(\d{2})$/);

      if (isoMatch) {
        const year = parseInt(isoMatch[1], 10);
        const month = parseInt(isoMatch[2], 10) - 1;
        const day = parseInt(isoMatch[3], 10);
        const hour = parseInt(isoMatch[4], 10);
        const minute = parseInt(isoMatch[5], 10);
        const second = parseInt(isoMatch[6], 10);
        const millisecond = isoMatch[7] ? parseInt(isoMatch[7], 10) : 0;
        parsedDate = new Date(year, month, day, hour, minute, second, millisecond);
        console.log('記録日時をISO文字列からDateオブジェクトに変換しました:', parsedDate);
      } else if (slashMatch) {
        const year = parseInt(slashMatch[1], 10);
        const month = parseInt(slashMatch[2], 10) - 1;
        const day = parseInt(slashMatch[3], 10);
        const hour = parseInt(slashMatch[4], 10);
        const minute = parseInt(slashMatch[5], 10);
        const second = parseInt(slashMatch[6], 10);
        parsedDate = new Date(year, month, day, hour, minute, second);
        console.log('記録日時をスラッシュ形式文字列からDateオブジェクトに変換しました:', parsedDate);
      } else {
        // その他の文字列形式の場合、汎用的なDateコンストラクタでパースを試みる
        try {
          const tempParsedDate = new Date(updatedRecord[0]);
          if (!isNaN(tempParsedDate.getTime())) {
            parsedDate = tempParsedDate;
            console.log('記録日時を汎用文字列からDateオブジェクトに変換しました:', parsedDate);
          } else {
            console.warn('記録日時をDateオブジェクトに変換できませんでした (不明な文字列形式):', updatedRecord[0]);
          }
        } catch (e) {
          console.error('記録日時変換エラー (汎用):', e);
        }
      }

      if (parsedDate && !isNaN(parsedDate.getTime())) {
        updatedRecord[0] = parsedDate;
        console.log('記録日時をDateオブジェクトに変換して統一しました:', updatedRecord[0]);
      } else {
        // パースに失敗した場合、現在時刻を設定
        console.warn('記録日時をDateオブジェクトに変換できなかったため、現在時刻を設定します。');
        updatedRecord[0] = new Date();
      }
    } else if (!(updatedRecord[0] instanceof Date)) {
      // Dateオブジェクトでも文字列でもない場合、現在時刻を設定
      console.warn('記録日時がDateオブジェクトでも文字列でもありません。現在時刻を設定します。', updatedRecord[0]);
      updatedRecord[0] = new Date();
    }
    
    // データを更新
    const range = sheet.getRange(targetRow, 1, 1, updatedRecord.length);
    console.log('更新範囲:', `R${targetRow}C1:R${targetRow}C${updatedRecord.length}`);
    range.setValues([updatedRecord]);
    
    console.log('行', targetRow, 'の更新が完了しました');
    console.log('=== updateVariableCostRecord 完了 ===');
    
    return { status: 'success', message: 'レコードを更新しました' };
    
  } catch (e) {
    console.error('updateVariableCostRecord Error:', e.toString());
    console.error('エラーの詳細:', e.stack);
    return { status: 'error', message: 'エラーが発生しました: ' + e.message };
  }
}