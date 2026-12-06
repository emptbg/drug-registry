const SHEET_ID = "YOUR_SHEET_ID";

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('보건실 약품 자동 등록')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function processImages(base64Images) {
  try {
    const apiKey = "YOUR_GEMINI_API_KEY"; // 본인의 실제 API 키 입력
    const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.8-flash:generateContent?key=${apiKey}`;

    const prompt = `
    제공된 이미지는 보건실 약품의 상자 앞면(약품명) 및 측면(유효기간) 사진입니다.
    여러 장의 이미지를 종합하여 개별 약품들의 정보를 추출하세요.

    [추출 규칙]
    1. 약품명 (drugName): 정확한 약품 제품명 (예: 미야리산U정 180정, 알마겔에프 현탁액 등)
    2. 유효기간 (expiryDate): YYYY-MM-DD 형식 (예: 2026-06-25, 일자가 안 적혀있으면 해당 월의 마지막 날로 계산)
    3. 분류 (category): 정제, 현탁액, 시럽, 연고, 파스, 기타 등
    4. 수량 (quantity): 사진에서 확인되는 개수 및 단위 (예: 1개, 5포, 1박스 등)

    JSON 배열 형식으로만 응답하세요:
    [
      {
        "drugName": "약품명",
        "expiryDate": "YYYY-MM-DD",
        "category": "분류",
        "quantity": "수량"
      }
    ]
    `;

    const contents = [
      {
        parts: [
          { text: prompt },
          ...base64Images.map(img => ({
            inline_data: {
              mime_type: "image/jpeg",
              data: img.replace(/^data:image\/\w+;base64,/, "")
            }
          }))
        ]
      }
    ];

    const options = {
      method: "post",
      contentType: "application/json",
      payload: JSON.stringify({ contents: contents }),
      muteHttpExceptions: true
    };

    const response = UrlFetchApp.fetch(url, options);
    const resText = response.getContentText();
    const resJson = JSON.parse(resText);

    if (resJson.error) {
       throw new Error(resJson.error.message);
    }

    if (!resJson.candidates || !resJson.candidates[0].content) {
      throw new Error("AI 응답 생성 실패: " + resText);
    }

    let text = resJson.candidates[0].content.parts[0].text;
    text = text.replace(/```json/g, "").replace(/```/g, "").trim();
    
    const parsedData = JSON.parse(text);
    saveToSheet(parsedData);

    return { success: true, data: parsedData };

  } catch (e) {
    return { success: false, error: e.toString() };
  }
}

function saveToSheet(itemList) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName("약품목록") || ss.getSheets()[0];

  if (sheet.getLastRow() === 0) {
    sheet.appendRow(["등록일시", "약품명", "유효기간", "분류", "수량"]);
    sheet.getRange(1, 1, 1, 5).setFontWeight("bold").setBackground("#e8f0fe");
  }

  const now = Utilities.formatDate(new Date(), "GMT+9", "yyyy-MM-dd HH:mm:ss");
  
  itemList.forEach(data => {
    sheet.appendRow([
      now,
      data.drugName || "",
      data.expiryDate || "",
      data.category || "",
      data.quantity || ""
    ]);
  });

  const lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.getRange(2, 1, lastRow - 1, 5).sort([
      { column: 2, ascending: true },
      { column: 3, ascending: true }
    ]);
  }
}

// 목록 불러오기 (실제 시트 행 번호인 rowIndex를 함께 전달)
function getDrugList() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sheet = ss.getSheetByName("약품목록") || ss.getSheets()[0];
  
  const data = sheet.getDataRange().getDisplayValues();
  if (data.length <= 1) return [];
  
  const rows = data.slice(1);
  return rows.map((r, index) => ({
    rowIndex: index + 2, // 시트의 실제 행 번호 (헤더 다음 행인 2부터 시작)
    date: r[0] || "",
    name: r[1] || "",
    expiry: r[2] || "",
    category: r[3] || "",
    quantity: r[4] || ""
  }));
}

// 행 번호 기반으로 정확하고 확실하게 삭제
function deleteDrugRow(rowIndex) {
  try {
    const ss = SpreadsheetApp.openById(SHEET_ID);
    let sheet = ss.getSheetByName("약품목록") || ss.getSheets()[0];
    sheet.deleteRow(rowIndex);
    return { success: true };
  } catch (e) {
    return { success: false, error: e.toString() };
  }
}
