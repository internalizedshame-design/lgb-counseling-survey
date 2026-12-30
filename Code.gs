var QUOTA_LIMIT = 25;

function getScenarioCounts_(sheet) {
  var counts = { A: 0, B: 0, C: 0 };
  var lastRow = sheet.getLastRow();
  if (lastRow <= 1) return counts;

  // B열(2번째 열): 할당시나리오
  var values = sheet.getRange(2, 2, lastRow - 1, 1).getValues();
  for (var i = 0; i < values.length; i++) {
    var val = String(values[i][0]).trim();
    if (val === "A" || val === "B" || val === "C") {
      counts[val]++;
    }
  }
  return counts;
}

function doGet(e) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var counts = getScenarioCounts_(sheet);
    var available = ["A", "B", "C"].filter(function(k) {
      return counts[k] < QUOTA_LIMIT;
    });
    return ContentService
      .createTextOutput(JSON.stringify({
        status: "ok",
        limit: QUOTA_LIMIT,
        counts: counts,
        available: available,
        closed: available.length === 0
      }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
    var data = JSON.parse(e.postData.contents);

    var keys = [
      "timestamp", "assigned_scenario", "gender", "age", "region", "orientation", "counseling_exp",
      "check_content", "manip_check",
      "out_1", "out_2", "out_3", "out_4", "out_5", "out_6", "out_7", "out_8", "out_9", "out_10", "out_11", "out_12",
      "disc_1", "disc_2", "disc_3", "disc_4", "disc_5", "disc_6", "disc_7", "disc_8",
      "rej_1", "rej_2", "rej_3", "rej_4", "rej_5", "rej_6", "rej_7", "rej_8", "rej_9", "rej_10", "rej_11", "rej_12", "rej_13", "rej_14", "rej_15",
      "eval_1", "eval_2", "eval_3", "eval_4", "eval_feedback",
      "phone"
    ];

    var headers = [
      "제출시각", "할당시나리오", "성별", "나이", "거주지역", "성적지향", "상담경험",
      "내용확인", "조작점검",
      "드러내기_1", "드러내기_2", "드러내기_3", "드러내기_4", "드러내기_5", "드러내기_6", "드러내기_7", "드러내기_8", "드러내기_9", "드러내기_10", "드러내기_11", "드러내기_12",
      "자기개방결과기대_1", "자기개방결과기대_2", "자기개방결과기대_3", "자기개방결과기대_4", "자기개방결과기대_5", "자기개방결과기대_6", "자기개방결과기대_7", "자기개방결과기대_8",
      "거부민감성_1", "거부민감성_2", "거부민감성_3", "거부민감성_4", "거부민감성_5", "거부민감성_6", "거부민감성_7", "거부민감성_8", "거부민감성_9", "거부민감성_10", "거부민감성_11", "거부민감성_12", "거부민감성_13", "거부민감성_14", "거부민감성_15",
      "시나리오평가_1", "시나리오평가_2", "시나리오평가_3", "시나리오평가_4", "개선의견_자유응답",
      "연락처"
    ];

    if (sheet.getLastRow() === 0) {
      sheet.appendRow(headers);
    }

    var scenario = String(data.assigned_scenario || "").trim();
    if (scenario === "A" || scenario === "B" || scenario === "C") {
      var counts = getScenarioCounts_(sheet);
      if (counts[scenario] >= QUOTA_LIMIT) {
        return ContentService
          .createTextOutput(JSON.stringify({ status: "full", scenario: scenario, counts: counts }))
          .setMimeType(ContentService.MimeType.JSON);
      }
    }

    var rawPhone = data.phone !== undefined ? String(data.phone).trim() : "";
    var phoneDigits = rawPhone.replace(/\D/g, "");
    if (phoneDigits.length === 11) {
      data.phone = phoneDigits.slice(0, 3) + "-" + phoneDigits.slice(3, 7) + "-" + phoneDigits.slice(7);
    } else if (phoneDigits.length === 10) {
      data.phone = phoneDigits.slice(0, 3) + "-" + phoneDigits.slice(3, 6) + "-" + phoneDigits.slice(6);
    } else if (phoneDigits.length > 0 && phoneDigits.charAt(0) === "0" && rawPhone.indexOf("-") === -1) {
      data.phone = "'" + rawPhone;
    }

    var row = keys.map(function(k) {
      return data[k] !== undefined ? data[k] : "";
    });
    sheet.appendRow(row);

    return ContentService
      .createTextOutput(JSON.stringify({ status: "success" }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: "error", message: err.toString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } finally {
    lock.releaseLock();
  }
}
