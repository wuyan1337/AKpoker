function importTxt() {
  const FILE_ID = '1M4yK66yP9JI4SFzLr5e91n13eOAbMqHH'; // 这里写txt share ID
  const SHEET_NAME = '未经处理ak'; // 想写入的表名

  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) sh = ss.insertSheet(SHEET_NAME);         

  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 7).setValues([['ID','手机号','2FA','登录邮箱','对应模拟器','出场链接','备注']]);
  }

  const START_ROW = sh.getLastRow() + 1;

  const blob = DriveApp.getFileById(FILE_ID).getBlob();
  const txt = blob.getDataAsString('UTF-8');

  const lines = txt.split(/\r?\n/).map(s => s.trim()).filter(Boolean);

  const rows = lines.map(line => {
    let phone = '';
    let url = '';
    if (line.includes('----')) {
      const parts = line.split('----');
      phone = (parts[0] || '').replace(/[^\d]/g, '');                
      url   = (parts[1] || '').match(/https?:\/\/\S+/)?.[0] || '';
    } else {
      phone = (line.match(/\+?\d+/)?.[0] || '').replace(/[^\d]/g, '');
      url   = (line.match(/https?:\/\/\S+/)?.[0] || '');
    }
    return [
      '',        // A: ID（留空）
      phone,     // B: 手机号
      '',        // C: 2FA
      '',        // D: 登录邮箱
      '',        // E: 对应模拟器
      url,       // F: 出场链接
      ''         // G: 备注
    ];
  });

  if (rows.length) {
    sh.getRange(START_ROW, 1, rows.length, 7).setValues(rows);
  }
}
