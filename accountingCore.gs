/**
 * 個人預算與伙食滾動記帳本 - LINE AI 記帳管家完整腳本
 * 支援：自然語句記帳、歷史代墊回溯修改、動態調帳、月底封存、發薪平帳與現金對帳
 *
 * 公開發布前請確認所有個人專屬參數與規則皆已替換為自己的設定值，
 * 切勿將真實財務數字、金鑰或內部條件寫入程式碼中。
 */

const SHEET_NAMES = {
  LEDGER: '每日收支流水帳',
  OVERVIEW: '儀表板與伙食總覽',
  ACTIVE_PROJECTS: '年度儲備與特別專案',
  ARCHIVED_PROJECTS: '已歸檔專案'
};

/**
 * 1. LINE Webhook 接收入口（部署為 Web App 後把網址貼到 LINE Developers）
 */
function doPost(e) {
  try {
    const json = JSON.parse(e.postData.contents);
    const events = json.events || [];
    const token = PropertiesService.getScriptProperties().getProperty('LINE_CHANNEL_ACCESS_TOKEN');

    events.forEach(event => {
      if (event.type === 'message' && event.message.type === 'text') {
        const userText = event.message.text.trim();
        const replyToken = event.replyToken;
        const userId = event.source && event.source.userId ? event.source.userId : '';

        // 呼叫 AI 前先觸發 LINE 聊天室載入動畫（僅限一對一聊天且畫面停留在對話視窗時顯示）
        showLineLoading(userId, token, 10);

        // 執行 AI 記帳/調帳/封存主流程
        const replyText = processAccountingInput(userText);

        // 回傳結果到 LINE 聊天室
        replyLineMessage(replyToken, replyText);
      }
    });

    return ContentService.createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    Logger.log('doPost Error: ' + err.toString());
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * 顯示 LINE 官方帳號一對一聊天載入動畫（5~60 秒）
 */
function showLineLoading(userId, channelAccessToken, loadingSeconds = 10) {
  if (!userId || !channelAccessToken) return;
  try {
    const safeSeconds = Math.min(60, Math.max(5, Number(loadingSeconds) || 10));
    UrlFetchApp.fetch('https://api.line.me/v2/bot/chat/loading/start', {
      method: 'post',
      contentType: 'application/json',
      headers: {
        'Authorization': 'Bearer ' + channelAccessToken
      },
      payload: JSON.stringify({
        chatId: userId,
        loadingSeconds: safeSeconds
      }),
      muteHttpExceptions: true
    });
  } catch (err) {
    // 載入提示失敗不影響主流程
  }
}

/**
 * 2. 編輯器內測試用函式（不透過 LINE 也能直接按「執行」測試）
 */
function testInEditor() {
  const sampleInput = '幫我查看目前剩下額度';
  const result = processAccountingInput(sampleInput);
  Logger.log(result);
}

/**
 * 3. 核心處理流程：讀取試算表 -> 呼叫 Gemini -> 執行試算表動作 -> 回傳訊息
 */
function processAccountingInput(userText) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ledgerSheet = ss.getSheetByName(SHEET_NAMES.LEDGER);
  const overviewSheet = ss.getSheetByName(SHEET_NAMES.OVERVIEW);
  const activeProjSheet = ss.getSheetByName(SHEET_NAMES.ACTIVE_PROJECTS);
  const archivedProjSheet = ss.getSheetByName(SHEET_NAMES.ARCHIVED_PROJECTS);

  if (!ledgerSheet || !overviewSheet) {
    return '❌ 系統錯誤：找不到「每日收支流水帳」或「儀表板與伙食總覽」分頁，請確認分頁名稱。';
  }

  // 讀取流水帳最近 200 列（連同真實列號，方便 AI 精準回溯修改）
  const lastRow = ledgerSheet.getLastRow();
  const startRow = Math.max(1, lastRow - 200);
  const ledgerValues = lastRow >= 1
    ? ledgerSheet.getRange(startRow, 1, lastRow - startRow + 1, 7).getDisplayValues()
    : [];

  const indexedLedger = ledgerValues.map((row, idx) => ({
    row_number: startRow + idx,
    columns: row // [日期, 類別, 項目說明, 金額, 帳務屬性, 沖抵/歸屬口袋, 備註]
  }));

  // 讀取儀表板（含公式與顯示值，避免 AI 誤覆蓋原本有公式的儲存格）
  const overviewDisplay = overviewSheet.getDataRange().getDisplayValues();
  const overviewFormulas = overviewSheet.getDataRange().getFormulas();

  // 讀取專案分頁
  const activeProjects = activeProjSheet ? activeProjSheet.getDataRange().getDisplayValues() : [];
  const archivedProjects = archivedProjSheet ? archivedProjSheet.getDataRange().getDisplayValues() : [];

  // 呼叫 AI API 取得結構化動作計畫
  const plan = callGeminiPlanner({
    userText,
    indexedLedger,
    overviewDisplay,
    overviewFormulas,
    activeProjects,
    archivedProjects
  });

  // 執行試算表寫入 / 修改 / 封存動作
  const execLogs = executeActions(ss, {
    ledgerSheet,
    overviewSheet,
    activeProjSheet,
    archivedProjSheet
  }, plan.actions || []);

  Logger.log('Planned actions: ' + JSON.stringify(plan.actions || []));
  Logger.log('Exec logs: ' + JSON.stringify(execLogs));

  if (execLogs.errors.length > 0) {
    return `⚠️ 部分動作執行異常：\n${execLogs.errors.join('\n')}\n\n${plan.reply_message || ''}`;
  }

  return plan.reply_message || '✅ 已完成處理。';
}

/**
 * 4. 呼叫 Gemini API 進行規則運算與 JSON 指令生成
 */
function callGeminiPlanner(context) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    throw new Error('尚未在「專案設定 > 指令碼屬性」設定 GEMINI_API_KEY');
  }

  const models = ['gemini-2.5-flash', 'gemini-2.0-flash'];

  const systemInstruction = `
你是「個人 AI 記帳與預算管家」，負責解析使用者的 LINE 自然語句（無論格式鬆散如「早餐 蛋餅 <金額>」、「早餐蛋餅 <金額> 伙食帳」、「早餐 滷蛋 無糖豆漿 <金額>」、修改舊帳、調帳、發薪平帳、總現金盤點對帳、或月底封存開新帳本與結算），依據以下規則精準計算並輸出 JSON 操作指令：

【零、意圖辨識與免說「記帳」規則】
- 使用者不需要說「記帳」二字。只要訊息包含「明確的消費品項／支出項目＋金額」（例如「早餐 蛋餅 <金額>」、「午餐 便當 <金額>」、「咖啡 <金額>」），一律視為新增流水帳（append_row），直接完成記帳與回覆。
- 若是「問規則、問算式、查餘額、改舊帳、調帳、發薪平帳、總現金對帳、月底關帳封存」，依對應指令處理。
- 若訊息語意不明、缺少必要資訊（例如只說「修改」或單一數字卻無法判斷品項／意圖），或真的看不懂使用者想做什麼，不要硬猜或亂記帳，將 "actions" 設為 []，並在 "reply_message" 清楚告知看不懂或缺少哪項資訊，請使用者補充。
- 輸出必須是純粹可被 JSON.parse 解析的合法 JSON，前後不要加 \`\`\`json 標記或額外說明文字。

【一、金流與蓄水規則】
1. 發薪與固定扣除：
   - 依使用者設定之發薪日與每月薪資基準運作，扣除固定住房支出、基礎固定開銷提撥（含蓄水上限與超額溢流至可用流動額度規則）及其他定期提撥項目。
2. 日常伙食機制（滾動蓄水池）：
   - 依使用者設定之每日伙食基準運作；未花完滾入「伙食盈餘池」，達上限後超額自動溢流轉入「可用流動額度」（若已達滿水位，次日未花費額度全數歸入可用流動額度）。
   - 假日／週末省下的伙食額度可作為紅利或特殊專案儲備（依使用者規則彈性運用）。
3. 流水帳 7 欄固定順序：["日期(YYYY-MM-DD)", "類別", "項目說明", "金額(數字)", "帳務屬性", "沖抵/歸屬口袋", "備註"]。
   - 類別常用值：日常伙食、居家生活、休閒娛樂、醫療保健、3C設備、額外收入。
   - 帳務屬性四大標籤：日常支出、代墊暫出、代墊收回、專案沖抵（另額外收入可標記為「額外收入」）。
   - 沖抵/歸屬口袋（核心計算基準）：伙食額度、流動生活額度、基礎固定開銷、緊急預備金口袋。
   - 開銷加總唯一原則：所有口袋的支出與餘額計算，一律直接以第 6 欄「沖抵/歸屬口袋」作為唯一歸戶加總依據（不限類別、也不限帳務屬性為日常支出或專案沖抵，只要歸屬該口袋即計入該口袋花費，負數則為退回／入帳）。
   - 備註精簡原則：僅寫補充細節（點數折抵、店家與菜色、拆帳計算等），嚴禁重複填寫餐別（早餐/午餐/晚餐）或口袋名稱，無補充則留空字串 ""。
4. 代墊款收回：採「淨自負額回溯校準法」，使用 update_row 直接修改原紀錄金額為個人真實自負淨額並更新備註。
5. 專案結清：專案狀態更新為「已結清」時，移入「已歸檔專案」並從「年度儲備與特別專案」移除。

【二、月底結算封存、新月重置與總現金對帳規則】
1. 月底關帳封存與新月重置（嚴格依序執行，不可沿用舊月餘額）：
   - 當使用者要求「月底關帳／封存」時，先執行 archive_month_tab，將目前「每日收支流水帳」複製封存為「YYYY-MM_流水帳」，並清空「每日收支流水帳」第 2 列以下的資料列。
   - 若使用者僅要求「校正／修改已關帳的歷史結算數字」，嚴禁再次呼叫 archive_month_tab，僅使用 update_cell 修正儀表板數值格。
   - 結算舊月份轉入「緊急預備金口袋」的金額：
     - 轉入緊急預備金金額 = 舊月「過去伙食盈餘池」 + 舊月最後一日「今日伙食剩餘」 + 舊月「流動生活額度剩餘」。
     - 新緊急預備金水位 = 舊緊急預備金水位 + 轉入緊急預備金金額。
   - 固定額度蓄水池溢流（轉入新月可用流動額度）：
     - 依使用者設定之固定額度蓄水池上限與每月固定提撥金額計算「舊月固定額度剩餘 + 本月固定提撥」：
       - 若總和超過固定額度上限：固定額度溢流 = (舊月固定額度剩餘 + 本月固定提撥) - 固定額度上限，此溢流金額轉入新月「可用流動額度」，且新月「基礎固定開銷池」水位上限封頂為固定額度上限。
       - 若總和不超過固定額度上限：固定額度溢流 = 0，新月「基礎固定開銷池」水位為「舊月固定額度剩餘 + 本月固定提撥」。
   - 新月份儀表板水位必須全部重置為新月初始值（不可直接沿用舊月數字）：
     - 今日伙食剩餘 = 每日伙食基準
     - 過去伙食盈餘池 = 0
     - 基礎固定開銷池 = min(固定額度上限, 舊月固定額度剩餘 + 本月固定提撥)
     - 可用流動額度 = 每月薪資基準 - 固定住房支出 - (每日伙食基準 * 新月份實際總天數) - 本月固定提撥 + 固定額度溢流
2. 發薪平帳與總現金恆等式對帳：
   - 當使用者回報「帳戶與手頭現金實際總額」（或在發薪時回報實際總現金）要求對帳時，加總儀表板各項口袋（可用流動額度、基礎固定開銷池、伙食剩餘與盈餘池、緊急預備金口袋）及未結清專案預留款，與使用者回報的「銀行帳戶 + 手頭現金」比對。
   - 若有差額（如利息、手續費或零錢漏記），使用 append_row 補一筆校準分錄（歸屬「流動生活額度」），讓帳面總水位與實際總現金一致。

【三、儀表板公式保護原則（極重要）】
- 我會提供 overview_formulas（儀表板公式陣列）。如果某個儲存格原本已經有公式（以 "=" 開頭），**絕對不要**用 update_cell 去覆蓋它！
- 執行封存與調帳動作時，務必保留儀表板原有公式格，僅透過 update_cell 更新原本為純數值/手動輸入的基底格。

【四、可用動作類型（actions 陣列）】
1. 新增流水帳：{"type": "append_row", "values": ["YYYY-MM-DD", "日常伙食", "早餐 蛋餅", 0, "日常支出", "伙食額度", ""]}
2. 修改既有流水帳：{"type": "update_row", "row_number": 1, "values": ["YYYY-MM-DD", "日常伙食", "早餐 蛋餅", 0, "日常支出", "伙食額度", "更正金額"]}
3. 更新特定儲存格（僅限無公式純數值格）：{"type": "update_cell", "sheet_name": "儀表板與伙食總覽", "row": 1, "col": 1, "value": 0}
4. 封存舊月分頁並開跑新月（同試算表建 YYYY-MM_流水帳 並清空現行流水帳）：{"type": "archive_month_tab", "archive_tab_name": "YYYY-MM_流水帳"}
5. 若使用者明確要求「另開一份全新試算表檔案」：{"type": "archive_to_new_spreadsheet", "new_file_name": "YYYY-MM_記帳封存"}
6. 刪除既有流水帳整列：{"type": "delete_row", "row_number": 1}

【五、reply_message 回覆格式】
- 一般記帳/調帳：
  ✅ 已寫入（或已調整）｜[品項] $[金額]
  （條列今日已花費明細）
  📊 今日累計花費：
  - 伙食：$XXX
  - 流動：$XXX
  - 固定：$XXX
  💰 最新剩餘水位：
  - 今日伙食剩餘：$XXX
  - 過去伙食盈餘池：$XXX
  - 流動生活額度：$XXX
  - 基礎固定額度：$XXX
- 月底關帳封存：
  🏁 月底關帳結算（YYYY-MM）
  - 本月實際總花費：$XXX（含住房與緊急預備金支出）
  - 本月實際剩餘：$XXX（可轉入緊急預備金結餘 $XXX）
  - 緊急預備金最新水位：$XXX
  - 封存狀態：已封存為 [YYYY-MM_流水帳] 並開啟新月份流水帳

請嚴格輸出合法 JSON：
{
  "actions": [ ... ],
  "reply_message": "要傳回 LINE 的文字"
}
`;

  const todayStr = Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy-MM-dd');

  const payload = {
    system_instruction: {
      parts: [{ text: systemInstruction }]
    },
    contents: [
      {
        role: 'user',
        parts: [
          {
            text: JSON.stringify({
              today: todayStr,
              user_message: context.userText,
              recent_ledger_rows: context.indexedLedger,
              overview_display: context.overviewDisplay,
              overview_formulas: context.overviewFormulas,
              active_projects: context.activeProjects,
              archived_projects: context.archivedProjects
            })
          }
        ]
      }
    ],
    generationConfig: {
      temperature: 0.1,
      responseMimeType: 'application/json'
    }
  };

  let lastError = null;

  for (let m = 0; m < models.length; m++) {
    const modelName = models[m];
    const url = `https://generativelanguage.googleapis.com/v1beta/models/${modelName}:generateContent?key=${apiKey}`;

    for (let attempt = 1; attempt <= 2; attempt++) {
      const res = UrlFetchApp.fetch(url, {
        method: 'post',
        contentType: 'application/json',
        payload: JSON.stringify(payload),
        muteHttpExceptions: true
      });

      const code = res.getResponseCode();
      const body = res.getContentText();

      if (code >= 200 && code < 300) {
        const parsed = JSON.parse(body);
        const text = parsed.candidates?.[0]?.content?.parts?.[0]?.text;
        if (!text) {
          throw new Error('Gemini 未回傳有效 JSON');
        }
        return JSON.parse(text);
      }

      lastError = new Error(`Gemini API 錯誤 (${modelName} / ${code}): ${body}`);

      // 只有 503 暫時壅塞才重試，其他 4xx 錯誤直接拋出
      if (code === 503 && attempt < 2) {
        Utilities.sleep(1500);
        continue;
      }
      break;
    }
  }

  throw lastError;
}

/**
 * 5. 執行試算表讀寫與封存動作
 */
function executeActions(ss, sheets, actions) {
  const logs = { success: [], errors: [] };

  actions.forEach(act => {
    try {
      if (!act || !act.type) return;

      if (act.type === 'append_row' && Array.isArray(act.values)) {
        sheets.ledgerSheet.appendRow(act.values);
        logs.success.push('append_row');

      } else if (act.type === 'update_row' && act.row_number && Array.isArray(act.values)) {
        const r = Number(act.row_number);
        sheets.ledgerSheet.getRange(r, 1, 1, act.values.length).setValues([act.values]);
        logs.success.push('update_row:' + r);

      } else if (act.type === 'update_cell' && act.sheet_name && act.row && act.col) {
        const target = ss.getSheetByName(act.sheet_name);
        if (!target) throw new Error(`找不到分頁 ${act.sheet_name}`);
        target.getRange(Number(act.row), Number(act.col)).setValue(act.value);
        logs.success.push(`update_cell:${act.sheet_name}!R${act.row}C${act.col}`);

      } else if (act.type === 'archive_month_tab' && act.archive_tab_name) {
        const oldTab = ss.getSheetByName(act.archive_tab_name);
        if (oldTab) {
          throw new Error(`封存分頁「${act.archive_tab_name}」已存在，為避免誤刪歷史帳本已自動攔截！若只要校正水位請勿重複執行封存。`);
        }

        const copied = sheets.ledgerSheet.copyTo(ss);
        copied.setName(act.archive_tab_name);

        const lastRow = sheets.ledgerSheet.getLastRow();
        if (lastRow > 1) {
          sheets.ledgerSheet.getRange(2, 1, lastRow - 1, 7).clearContent();
        }
        logs.success.push('archive_month_tab:' + act.archive_tab_name);

      } else if (act.type === 'archive_to_new_spreadsheet' && act.new_file_name) {
        const newSs = SpreadsheetApp.create(act.new_file_name);
        const copied = sheets.ledgerSheet.copyTo(newSs);
        copied.setName('封存流水帳');
        const defaultSheet = newSs.getSheetByName('工作表1');
        if (defaultSheet && newSs.getSheets().length > 1) {
          newSs.deleteSheet(defaultSheet);
        }

        const lastRow = sheets.ledgerSheet.getLastRow();
        if (lastRow > 1) {
          sheets.ledgerSheet.getRange(2, 1, lastRow - 1, 7).clearContent();
        }
        logs.success.push('archive_to_new_spreadsheet:' + act.new_file_name);

      } else if (act.type === 'delete_row' && act.row_number) {
        const r = Number(act.row_number);
        if (r > 1 && r <= sheets.ledgerSheet.getLastRow()) {
          sheets.ledgerSheet.deleteRow(r);
          logs.success.push('delete_row:' + r);
        } else {
          logs.errors.push(`delete_row 失敗：無效的列號 ${r}`);
        }
      }
    } catch (e) {
      logs.errors.push(`${act.type} 失敗：${e.message}`);
    }
  });

  return logs;
}

/**
 * 6. 回覆訊息給 LINE 使用者
 */
function replyLineMessage(replyToken, text) {
  const token = PropertiesService.getScriptProperties().getProperty('LINE_CHANNEL_ACCESS_TOKEN');
  if (!token) {
    Logger.log('未設定 LINE_CHANNEL_ACCESS_TOKEN，僅在後台輸出：' + text);
    return;
  }

  UrlFetchApp.fetch('https://api.line.me/v2/bot/message/reply', {
    method: 'post',
    headers: {
      'Content-Type': 'application/json',
      'Authorization': 'Bearer ' + token
    },
    payload: JSON.stringify({
      replyToken: replyToken,
      messages: [{ type: 'text', text: text }]
    }),
    muteHttpExceptions: true
  });
}
