function setupTemplateSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const configs = [
    {
      name: '每日收支流水帳',
      headers: ['日期', '類別', '項目說明', '金額', '帳務屬性', '沖抵/歸屬口袋', '備註']
    },
    {
      name: '儀表板與伙食總覽',
      headers: ['項目', '目前數值', '說明']
    },
    {
      name: '年度儲備與特別專案',
      headers: ['專案名稱', '目標金額', '目前已存', '狀態', '備註']
    },
    {
      name: '已歸檔專案',
      headers: ['專案名稱', '目標金額', '結算金額', '歸檔日期', '備註']
    }
  ];

  configs.forEach(cfg => {
    let sheet = ss.getSheetByName(cfg.name);
    if (!sheet) {
      sheet = ss.insertSheet(cfg.name);
    }
    if (sheet.getLastRow() === 0) {
      sheet.getRange(1, 1, 1, cfg.headers.length).setValues([cfg.headers]);
      sheet.setFrozenRows(1);
    }
  });

  // 刪除預設的「工作表1」（需確保至少還留有其他分頁）
  const defaultSheet = ss.getSheetByName('工作表1');
  if (defaultSheet && ss.getSheets().length > 1) {
    ss.deleteSheet(defaultSheet);
  }

  Logger.log('✅ 分頁與欄位標題初始化完成，並已移除預設「工作表1」！');
}
