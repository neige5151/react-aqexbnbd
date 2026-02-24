function doPost(e) {
  try {
    var data = JSON.parse(e.postData.contents);
    var sheetId = '1gK5WDFZjfITsS662VxutLqlGVEH4r4CPD8wEXJX7_6c'; 
    var sheet = SpreadsheetApp.openById(sheetId).getSheetByName('取引データ');
    
    if (!sheet) throw new Error("取引データタブが見つかりません。");

    function sendResponse(obj) {
      return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
    }

    // === 読み込み ===
    if (data.action === 'read') {
      var lastRow = sheet.getLastRow();
      var responseData = [];
      if (lastRow > 1) {
        var values = sheet.getRange(2, 1, lastRow - 1, 21).getValues(); 
        for (var i = 0; i < values.length; i++) {
          var row = values[i];
          if (!row[1]) continue; 
          var pDate = (row[3] instanceof Date) ? Utilities.formatDate(row[3], "JST", "yyyy-MM-dd") : row[3];
          var sDate = (row[16] instanceof Date) ? Utilities.formatDate(row[16], "JST", "yyyy-MM-dd") : row[16];
          responseData.unshift({ 
            id: row[1] + '_' + i,
            link: row[0],
            controlId: row[1],
            status: row[2],
            purchaseDate: pDate,
            title: row[4],
            costPrice: row[5],
            supplier: row[6],
            listDate: row[7],
            channel: row[8],
            expectedPrice: row[9],
            opStatus: row[10],
            condition: row[11],
            actionStatus: row[12],
            notes: row[13],
            location: row[15],
            sellDate: sDate,
            sellPrice: row[17],
            grossProfit: row[19] 
          });
        }
      }
      return sendResponse({ status: 'success', data: responseData });
    }
    
    // === 削除 ===
    if (data.action === 'delete') {
      var lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        var values = sheet.getRange(2, 2, lastRow - 1, 1).getValues(); 
        for (var i = 0; i < values.length; i++) {
          if (values[i][0] === data.controlId) {
            sheet.deleteRow(i + 2); 
            return sendResponse({ status: 'success', message: 'データを削除しました' });
          }
        }
      }
      return sendResponse({ status: 'error', message: '削除対象が見つかりませんでした' });
    }
    
    // === 更新 ===
    if (data.action === 'update') {
      var lastRow = sheet.getLastRow();
      if (lastRow > 1) {
        var values = sheet.getRange(2, 2, lastRow - 1, 1).getValues(); 
        for (var i = 0; i < values.length; i++) {
          if (values[i][0] === data.controlId) {
            var r = i + 2;
            var updatePart1 = [[
              String(data.status || '').trim(),
              data.purchaseDate || '',
              data.title || '',
              data.costPrice || '',
              data.supplier || '',
              data.listDate || '',
              data.channel || '',
              data.expectedPrice || '',
              String(data.opStatus || '').trim(),
              String(data.condition || '').trim(),
              String(data.actionStatus || '').trim(),
              data.notes || ''
            ]];
            
            try {
              sheet.getRange(r, 3, 1, 12).setValues(updatePart1);
            } catch(e) {
              for (var c = 0; c < 12; c++) {
                try { sheet.getRange(r, c + 3).setValue(updatePart1[0][c]); } catch(e2) {}
              }
            }
            
            var updatePart2 = [[
              data.location || '',
              data.sellDate || '',
              data.sellPrice || ''
            ]];
            try { sheet.getRange(r, 16, 1, 3).setValues(updatePart2); } catch(e) {}
            
            var notesText = data.notes || '';
            if (notesText !== "") {
              try {
                var urlMatch = notesText.match(/https?:\/\/[^\s]+/);
                if (urlMatch) {
                  var url = urlMatch[0];
                  var urlIndex = notesText.indexOf(url);
                  var richText = SpreadsheetApp.newRichTextValue()
                    .setText(notesText)
                    .setLinkUrl(urlIndex, urlIndex + url.length, url)
                    .build();
                  sheet.getRange(r, 14).setRichTextValue(richText);
                }
              } catch(e) {}
            }
            return sendResponse({ status: 'success', message: 'データを更新しました' });
          }
        }
      }
      return sendResponse({ status: 'error', message: '更新対象が見つかりませんでした' });
    } 
    
    // === 新規作成 ===
    if (data.action === 'create') {
      var folderUrl = "";
      var folderId = "";
      
      if (data.imageCount && data.imageCount > 0) {
        var parentFolderId = '1IFs-A_mfxR8_0p3qrY__D2HomaJ-frn9'; 
        var parentFolder = DriveApp.getFolderById(parentFolderId);
        
        var pDateStr = data.purchaseDate ? data.purchaseDate.replace(/-/g, '_') : Utilities.formatDate(new Date(), "JST", "yyyy_MM_dd");
        var safeTitle = data.title ? data.title.substring(0, 15).replace(/[\\\/:\*\?"<>\|]/g, '_') : "無題";
        var safeSupplier = data.supplier ? data.supplier.replace(/[\\\/:\*\?"<>\|]/g, '_') : "仕入先不明";
        
        var folderName = pDateStr + "_" + safeTitle + "_" + safeSupplier;
        var subFolder = parentFolder.createFolder(folderName);
        folderUrl = subFolder.getUrl();
        folderId = subFolder.getId(); 
      }

      var notes = data.notes || '';
      if (folderUrl !== "") {
        notes += (notes ? "\n\n" : "") + "【画像フォルダ】\n" + folderUrl;
      }

      var bValues = sheet.getRange("B:B").getValues();
      var insertRow = 2; 
      for (var k = bValues.length - 1; k >= 0; k--) {
        if (bValues[k][0] !== "") {
          insertRow = k + 2;
          break;
        }
      }
      
      var part1 = [[
        data.link || '', 
        data.controlId || '', 
        String(data.status || '未出品').trim(), 
        data.purchaseDate || '',
        data.title || '', 
        data.costPrice || '', 
        data.supplier || '', 
        data.listDate || '',
        data.channel || '', 
        data.expectedPrice || '', 
        String(data.opStatus || '').trim(), 
        String(data.condition || '').trim(),
        String(data.actionStatus || '').trim(), 
        notes 
      ]];
      
      // ★ 究極の安全策: スプレッドシートの入力規則違反でGASがクラッシュするのを防ぐ
      try {
        sheet.getRange(insertRow, 1, 1, 14).setValues(part1);
      } catch (err) {
        // 一括書き込みが失敗した場合は、1セルずつ強行書き込みし、エラーのセルだけを無視する
        for (var c = 0; c < 14; c++) {
          try {
            sheet.getRange(insertRow, c + 1).setValue(part1[0][c]);
          } catch (e2) {} 
        }
      }
      
      var part2 = [[
        data.location || '', 
        data.sellDate || '', 
        data.sellPrice || ''
      ]];
      try {
        sheet.getRange(insertRow, 16, 1, 3).setValues(part2);
      } catch (e3) {}
      
      // リッチテキスト化もエラー保護
      if (notes !== "") {
        try {
          var urlMatch = notes.match(/https?:\/\/[^\s]+/);
          if (urlMatch) {
            var url = urlMatch[0];
            var urlIndex = notes.indexOf(url);
            var richText = SpreadsheetApp.newRichTextValue()
              .setText(notes)
              .setLinkUrl(urlIndex, urlIndex + url.length, url)
              .build();
            sheet.getRange(insertRow, 14).setRichTextValue(richText);
          }
        } catch (e4) {}
      }

      return sendResponse({ status: 'success', message: '文字情報の登録が完了しました', folderId: folderId });
    }

    // === 画像のアップロード処理 ===
    if (data.action === 'uploadImage') {
      try {
        var targetFolder = DriveApp.getFolderById(data.folderId);
        var base64 = data.imageBase64.split(',')[1];
        var blob = Utilities.newBlob(Utilities.base64Decode(base64), "image/jpeg", data.fileName);
        targetFolder.createFile(blob);
        return sendResponse({ status: 'success' });
      } catch (imgErr) {
        return sendResponse({ status: 'error', message: imgErr.toString() });
      }
    }
      
  } catch(error) {
    return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: error.toString() })).setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService.createTextOutput("スマート古物管理API 究極安定版稼働中");
}