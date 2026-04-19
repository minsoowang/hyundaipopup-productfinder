/**
 * 팝업 재고관리 시스템 v2 - Google Apps Script
 * ─────────────────────────────────────────────
 * 이 파일을 Apps Script의 Code.gs에 붙여넣으세요.
 * 별도로 "index"라는 HTML 파일을 만들어서 index.html 내용을 붙여넣으세요.
 *
 * 구글 시트 구조:
 *   시트명: "상품"  → 바코드, 상품명, 가격, 브랜드, 존코드, 세부위치, 재고, 사은품
 *   시트명: "로그"  → 일시, 바코드, 상품명, 변동수량, 차감후재고, 비고
 */

const SHEET_NAME_PRODUCT = '상품';
const SHEET_NAME_LOG     = '로그';

// ═══════════════════════════════════════════════
//  웹 앱 진입점 — HTML 페이지 서빙
// ═══════════════════════════════════════════════
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('팝업 재고관리')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no');
}

// ═══════════════════════════════════════════════
//  상품 조회
//  칼럼: 바코드(0), 상품명(1), 가격(2), 브랜드(3), 존코드(4), 세부위치(5), 재고(6), 사은품(7)
// ═══════════════════════════════════════════════
function getProduct(query) {
  if (!query) return { success: false, message: '검색어를 입력해주세요' };

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME_PRODUCT);
  if (!sheet) return { success: false, message: '"상품" 시트를 찾을 수 없습니다' };

  const data = sheet.getDataRange().getValues();
  let headerRow = 0;
  for (let i = 0; i < Math.min(data.length, 5); i++) {
    const first = String(data[i][0]).trim();
    if (first === '바코드' || first.toUpperCase() === 'BARCODE') {
      headerRow = i;
      break;
    }
  }

  const q = String(query).trim().toLowerCase();
  for (let i = headerRow + 1; i < data.length; i++) {
    const row     = data[i];
    const barcode = String(row[0]).trim();
    if (barcode.toLowerCase() === q) {
      return {
        success: true,
        product: {
          barcode:  barcode,
          name:     String(row[1]).trim(),
          price:    Number(row[2]) || 0,
          brand:    String(row[3]).trim(),
          zone:     String(row[4]).trim(),
          location: String(row[5]).trim(),
          stock:    Number(row[6]) || 0,
          gift:     row[7] ? String(row[7]).trim() : '',
        }
      };
    }
  }
  return { success: false, message: '"' + query + '"에 해당하는 상품이 없습니다' };
}

// ═══════════════════════════════════════════════
//  상품명 검색 (부분 일치, 최대 20개)
// ═══════════════════════════════════════════════
function searchProducts(query) {
  if (!query || String(query).trim().length < 1)
    return { success: false, message: '검색어를 입력해주세요' };

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_NAME_PRODUCT);
  if (!sheet) return { success: false, message: '"상품" 시트를 찾을 수 없습니다' };

  const data = sheet.getDataRange().getValues();
  let headerRow = 0;
  for (let i = 0; i < Math.min(data.length, 5); i++) {
    const first = String(data[i][0]).trim();
    if (first === '바코드' || first.toUpperCase() === 'BARCODE') {
      headerRow = i;
      break;
    }
  }

  const q = String(query).trim().toLowerCase();
  const results = [];

  for (let i = headerRow + 1; i < data.length; i++) {
    const row  = data[i];
    const name = String(row[1]).trim();
    if (name.toLowerCase().indexOf(q) !== -1) {
      results.push({
        barcode:  String(row[0]).trim(),
        name:     name,
        price:    Number(row[2]) || 0,
        brand:    String(row[3]).trim(),
        zone:     String(row[4]).trim(),
        location: String(row[5]).trim(),
        stock:    Number(row[6]) || 0,
        gift:     row[7] ? String(row[7]).trim() : '',
      });
      if (results.length >= 20) break;
    }
  }

  if (results.length === 0)
    return { success: false, message: '"' + query + '"에 해당하는 상품이 없습니다' };

  return { success: true, products: results };
}

// ═══════════════════════════════════════════════
//  재고 차감 (바코드 기준)
// ═══════════════════════════════════════════════
function deductStock(barcode, qty) {
  if (!barcode) return { success: false, message: '바코드가 필요합니다' };
  if (qty < 1)  return { success: false, message: '차감 수량은 1 이상이어야 합니다' };

  const ss           = SpreadsheetApp.getActiveSpreadsheet();
  const productSheet = ss.getSheetByName(SHEET_NAME_PRODUCT);
  const logSheet     = ss.getSheetByName(SHEET_NAME_LOG);

  if (!productSheet) return { success: false, message: '"상품" 시트를 찾을 수 없습니다' };

  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (e) {
    return { success: false, message: '다른 처리 중입니다. 잠시 후 다시 시도하세요' };
  }

  try {
    const data = productSheet.getDataRange().getValues();
    let headerRow = 0;
    for (let i = 0; i < Math.min(data.length, 5); i++) {
      const first = String(data[i][0]).trim();
      if (first === '바코드' || first.toUpperCase() === 'BARCODE') {
        headerRow = i;
        break;
      }
    }

    for (let i = headerRow + 1; i < data.length; i++) {
      if (String(data[i][0]).trim().toLowerCase() === barcode.trim().toLowerCase()) {
        const currentStock = Number(data[i][6]) || 0;
        if (currentStock < qty) {
          return { success: false, message: '재고(' + currentStock + '개)가 부족합니다' };
        }
        const newStock = currentStock - qty;
        productSheet.getRange(i + 1, 7).setValue(newStock);

        if (logSheet) {
          logSheet.appendRow([
            new Date(),
            barcode,
            String(data[i][1]).trim(),
            -qty,
            newStock,
            '앱 차감'
          ]);
        }
        return { success: true, newStock: newStock };
      }
    }
    return { success: false, message: '상품을 찾을 수 없습니다' };
  } finally {
    lock.releaseLock();
  }
}

// ═══════════════════════════════════════════════
//  초기 시트 구조 세팅 (최초 1회)
// ═══════════════════════════════════════════════
function setupSheets() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let productSheet = ss.getSheetByName(SHEET_NAME_PRODUCT);
  if (!productSheet) productSheet = ss.insertSheet(SHEET_NAME_PRODUCT);
  productSheet.clearContents();
  productSheet.getRange(1, 1, 1, 8).setValues([[
    '바코드', '상품명', '가격', '브랜드', '존코드', '세부위치', '재고', '사은품'
  ]]);
  const headerRange = productSheet.getRange(1, 1, 1, 8);
  headerRange.setBackground('#0f172a').setFontColor('#ffffff').setFontWeight('bold');
  productSheet.setFrozenRows(1);

  let logSheet = ss.getSheetByName(SHEET_NAME_LOG);
  if (!logSheet) logSheet = ss.insertSheet(SHEET_NAME_LOG);
  logSheet.clearContents();
  logSheet.getRange(1, 1, 1, 6).setValues([[
    '일시', '바코드', '상품명', '변동수량', '차감후재고', '비고'
  ]]);
  const logHeader = logSheet.getRange(1, 1, 1, 6);
  logHeader.setBackground('#1e293b').setFontColor('#ffffff').setFontWeight('bold');
  logSheet.setFrozenRows(1);

  SpreadsheetApp.getUi().alert('시트 구조 설정 완료!');
}
