const PRODUCT_LIST = [
  // 經典年菜
  { id: 'p01', name: '富美干貝佛跳牆', price: 580 },
  { id: 'p02', name: '富美筍絲蹄膀', price: 620 },
  { id: 'p03', name: '雪梨北杏燉雞湯', price: 780 },
  { id: 'p04', name: '蒲燒鰻魚米糕', price: 420 },
  { id: 'p05', name: '川燒豆瓣魚', price: 420 },
  { id: 'p06', name: '藥膳紹興醉蝦', price: 280 },
  { id: 'p10', name: '冰釀豬腳', price: 280 },
  { id: 'p13', name: '豉汁排骨', price: 280 },
  // 點心炸物
  { id: 'p07', name: '蟹黃咖喱麵包', price: 199 },
  { id: 'p08', name: '鮮蝦腐皮卷', price: 230 },
  { id: 'p16', name: '富美珍珠丸', price: 220 },
  { id: 'p17', name: '富美芝麻球', price: 130 },
  { id: 'p18', name: '香酥芋泥餅', price: 130 },
  // 海鮮肉品
  { id: 'p09', name: '蒜味醃鮑魚', price: 250 },
  { id: 'p19', name: '去刺白帶魚捲', price: 170 },
  { id: 'p20', name: '小白鯧', price: 188 },
  { id: 'p21', name: '風味特級花枝丸', price: 230 },
  { id: 'p22', name: '活凍大白蝦', price: 350 },
  { id: 'p23', name: '台灣手切松阪豬', price: 210 },
  // 湯品小菜
  { id: 'p11', name: '竹筍西魯肉', price: 149 },
  { id: 'p12', name: '海鮮西魯肉', price: 380 },
  // 其他好物
  { id: 'p14', name: '海瑞×富美豆腐乳貢丸', price: 199 },
  { id: 'p15', name: '干貝小魚乾辣椒', price: 200 },
  { id: 'p24', name: '黑糖木耳茶', price: 150 },
  { id: 'p25', name: '桂花烏梅汁', price: 120 },
];

function getOrCreateSheet() {
  const props = PropertiesService.getScriptProperties();
  let ssId = props.getProperty('SPREADSHEET_ID');
  if (ssId) {
    try { return SpreadsheetApp.openById(ssId); } catch(e) {}
  }
  const ss = SpreadsheetApp.create('幾隻貓×富美年菜補貨團 訂單');
  props.setProperty('SPREADSHEET_ID', ss.getId());
  setupHeaders(ss.getActiveSheet());
  return ss;
}

function setupHeaders(sheet) {
  const headers = ['時間戳記', '姓名'];
  PRODUCT_LIST.forEach(p => headers.push(p.name + '\n$' + p.price));
  headers.push('訂購摘要', '總金額（元）', '備註及回覆');

  sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
  const headerRange = sheet.getRange(1, 1, 1, headers.length);
  headerRange.setBackground('#8b0000')
    .setFontColor('#ffffff')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setVerticalAlignment('middle')
    .setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  sheet.setRowHeight(1, 48);

  // Column widths
  sheet.setColumnWidth(1, 155); // 時間
  sheet.setColumnWidth(2, 75);  // 姓名
  for (let i = 0; i < PRODUCT_LIST.length; i++) {
    sheet.setColumnWidth(3 + i, 78);
  }
  const baseCol = 3 + PRODUCT_LIST.length;
  sheet.setColumnWidth(baseCol, 220);     // 訂購摘要
  sheet.setColumnWidth(baseCol + 1, 90);  // 總金額
  sheet.setColumnWidth(baseCol + 2, 160); // 備註及回覆

  sheet.setFrozenRows(1);
  sheet.setFrozenColumns(2);
}

function doPost(e) {
  const params = e.parameter;
  const name = params.name || '';
  const summary = params.summary || '';
  const total = parseInt(params.total || '0', 10);
  const note = params.note || '';

  const ss = getOrCreateSheet();
  const sheet = ss.getActiveSheet();

  // Check if headers exist, rebuild if needed
  if (!sheet.getRange(1, 3).getValue()) {
    setupHeaders(sheet);
  }

  const row = [];
  row.push(Utilities.formatDate(new Date(), 'Asia/Taipei', 'yyyy/MM/dd HH:mm:ss'));
  row.push(name);

  const itemLines = [];
  PRODUCT_LIST.forEach(p => {
    const q = parseInt(params[p.id] || '0', 10);
    row.push(q > 0 ? q : '');
    if (q > 0) itemLines.push(p.name + ' ' + q + '份 單價' + p.price + '元');
  });

  row.push(summary);
  row.push(total);

  // 備註及回覆欄（自動產生）
  const replyMsg = name + '你好，你所訂購的產品如下：' + itemLines.join('、') + '、總金額：' + total + '元' + (note ? '\n備註：' + note : '');
  row.push(replyMsg);

  const newRow = sheet.getLastRow() + 1;
  sheet.getRange(newRow, 1, 1, row.length).setValues([row]);

  // Format: center qty columns
  const qtyRange = sheet.getRange(newRow, 3, 1, PRODUCT_LIST.length);
  qtyRange.setHorizontalAlignment('center');

  // Alternating row color
  const bgColor = (newRow % 2 === 0) ? '#fdf0f0' : '#ffffff';
  sheet.getRange(newRow, 1, 1, row.length).setBackground(bgColor);

  // Wrap summary and reply columns
  const baseCol = 3 + PRODUCT_LIST.length;
  sheet.getRange(newRow, baseCol, 1, 1).setWrap(true);
  sheet.getRange(newRow, baseCol + 2, 1, 1).setWrap(true);

  return ContentService.createTextOutput(JSON.stringify({ status: 'ok' }))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSpreadsheetUrl() {
  const props = PropertiesService.getScriptProperties();
  const ssId = props.getProperty('SPREADSHEET_ID');
  if (ssId) {
    Logger.log('試算表網址: https://docs.google.com/spreadsheets/d/' + ssId);
    return 'https://docs.google.com/spreadsheets/d/' + ssId;
  }
  Logger.log('尚未建立試算表，請先送出一筆訂單');
  return null;
}
