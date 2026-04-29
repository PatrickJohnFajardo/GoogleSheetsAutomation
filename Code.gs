function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu("⚙️ Automation Panel")
    .addItem("🚀 Install / Reset All Triggers", "setupTriggerSystem")
    .addItem("🔄 Run Task Review Now", "runTaskReviewUpdate")
    .addItem("📊 Run Task Report", "onOpenTaskReport")
    .addToUi();
}

function setupTriggerSystem() {

  const ss = SpreadsheetApp.getActive();

  // Remove existing triggers first (clean reset)
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => ScriptApp.deleteTrigger(t));

  // =========================
  // EDIT TRIGGERS
  // =========================

  ScriptApp.newTrigger("onEditCheckDescriptionWarning")
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  ScriptApp.newTrigger("onEditAutoChangeStatus")
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  ScriptApp.newTrigger("handleEdit")
    .forSpreadsheet(ss)
    .onEdit()
    .create();

  // =========================
  // OPEN TRIGGER
  // =========================

  ScriptApp.newTrigger("onOpenTaskReport")
    .forSpreadsheet(ss)
    .onOpen()
    .create();

  // =========================
  // TIME BASED TRIGGER
  // =========================

  ScriptApp.newTrigger("runTaskReviewUpdate")
    .timeBased()
    .everyDays(1)
    .atHour(8) // adjust if needed
    .create();

  SpreadsheetApp.getUi().alert(
    "✅ Automation Installed",
    "All triggers have been successfully set up.",
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}


/*

*/

function runTaskReviewUpdate() {

  const sheet = SpreadsheetApp.getActiveSheet();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const data = sheet.getRange(2, 1, lastRow - 1, 12).getValues(); // A → L

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  // ONLY 2 DAYS AGO
  const targetDate = new Date(today);
  targetDate.setDate(today.getDate() - 2);
  const targetTime = targetDate.getTime();

  const props = PropertiesService.getScriptProperties();

  for (let i = 0; i < data.length; i++) {

    const rowNum = i + 2;

    const rowDate = data[i][0];              // Column A
    const taskLink = data[i][10];           // Column K
    const status = (data[i][11] || "").toString().trim().toLowerCase(); // Column L

    if (!rowDate) continue;

    const rowDateObj = new Date(rowDate);
    rowDateObj.setHours(0, 0, 0, 0);

    // ONLY exact 2 days ago
    if (rowDateObj.getTime() !== targetTime) continue;

    // ❌ Skip if Task Link is empty
    if (!taskLink || taskLink.toString().trim() === "") continue;

    // ❌ Skip if already in review
    if (status === "in review") continue;

    // Prevent duplicates (no sheet mutation)
    const uniqueKey = `review_sent_${taskLink}_${targetTime}`;

    if (props.getProperty(uniqueKey)) {
      Logger.log(`Row ${rowNum} skipped — already sent`);
      continue;
    }

    const payload = {
      task_link: taskLink,
      old_status: status,
      new_status: "in review",
      what_to_update: "status"
    };

    const options = {
      method: "POST",
      contentType: "application/json",
      payload: JSON.stringify(payload),
      muteHttpExceptions: true
    };

    try {
      const response = UrlFetchApp.fetch(
        "https://n8n.heysnaply.com/webhook/update-clickup",
        options
      );

      Logger.log(`Row ${rowNum} → In Review sent`);
      Logger.log(response.getContentText());

      // mark as sent (prevents duplicates permanently)
      props.setProperty(uniqueKey, "true");

    } catch (err) {
      Logger.log(`Row ${rowNum} error: ${err.message}`);
    }
  }
}

/*

*/

function onEditCheckDescriptionWarning(e) {

  const sheet = e.source.getActiveSheet();
  const range = e.range;
  const editedCol = range.getColumn();
  const currentRow = range.getRow();

  // Only run if edited column is I (9) or J (10)
  if (editedCol !== 9 && editedCol !== 10) return;
  if (currentRow === 1) return;

  // Get current row's date from Column A
  const currentDate = sheet.getRange(currentRow, 1).getValue();
  if (!currentDate) return;

  const currentDateStr = new Date(currentDate).toDateString();

  // Get all data from the sheet
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;

  const data = sheet.getRange(2, 1, lastRow - 1, 10).getValues(); // Columns A to J

  for (let i = 0; i < data.length; i++) {
    const rowNum = i + 2;

    // Skip the currently edited row
    if (rowNum === currentRow) continue;

    const rowDate = data[i][0];        // Column A
    const rowTask = data[i][8];        // Column I
    const rowDescription = data[i][9]; // Column J

    if (!rowDate) continue;

    const isSameDate = new Date(rowDate).toDateString() === currentDateStr;
    if (!isSameDate) continue;

    const hasTask = rowTask && rowTask.toString().trim() !== "";
    const hasDescription = rowDescription && rowDescription.toString().trim() !== "";

    // Case 1: Has Task but missing Description
    if (hasTask && !hasDescription) {
      SpreadsheetApp.getUi().alert(
        "⚠️ Missing Description",
        `Row ${rowNum} — Task: "${rowTask}"\n\nThis task has no Task Deliverable Description (Column J).\nPlease add a description.`,
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    }

    // Case 2: Has Description but missing Task
    if (!hasTask && hasDescription) {
      SpreadsheetApp.getUi().alert(
        "⚠️ Missing Task",
        `Row ${rowNum} — Description: "${rowDescription}"\n\nThis row has a description but no Task (Column I).\nPlease add a task.`,
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    }
  }
}

/*

*/

function onOpenTaskReport() {
  Logger.log("onOpenTaskReport: started");

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const lastRow = sheet.getLastRow();

  Logger.log(`onOpenTaskReport: sheet = "${sheet.getName()}", lastRow = ${lastRow}`);

  if (lastRow < 2) {
    Logger.log("onOpenTaskReport: no data rows found, exiting");
    return;
  }

  const today = new Date();
  today.setHours(0, 0, 0, 0);

  const threeDaysAgo = new Date(today);
  threeDaysAgo.setDate(today.getDate() - 3);

  Logger.log(`onOpenTaskReport: checking range from ${threeDaysAgo.toDateString()} to ${today.toDateString()}`);

  const data = sheet.getRange(2, 1, lastRow - 1, 10).getValues();

  let scannedRows = 0;
  let skippedNoDate = 0;
  let skippedOutOfRange = 0;
  let missingDescriptionCount = 0;
  let missingTaskCount = 0;

  for (let i = 0; i < data.length; i++) {
    const rowNum = i + 2;

    const rowDate = data[i][0];        // Column A
    const rowTask = data[i][8];        // Column I
    const rowDescription = data[i][9]; // Column J

    if (!rowDate) {
      skippedNoDate++;
      Logger.log(`Row ${rowNum}: skipped — no date in Column A`);
      continue;
    }

    const rowDateNormalized = new Date(rowDate);
    rowDateNormalized.setHours(0, 0, 0, 0);

    const isWithin3Days =
      rowDateNormalized >= threeDaysAgo && rowDateNormalized <= today;

    if (!isWithin3Days) {
      skippedOutOfRange++;
      Logger.log(`Row ${rowNum}: skipped — date ${rowDateNormalized.toDateString()} is out of 3-day range`);
      continue;
    }

    scannedRows++;

    const hasTask = rowTask && rowTask.toString().trim() !== "";
    const hasDescription = rowDescription && rowDescription.toString().trim() !== "";

    Logger.log(`Row ${rowNum}: date=${rowDateNormalized.toDateString()} | task="${rowTask}" | description="${rowDescription}" | hasTask=${hasTask} | hasDescription=${hasDescription}`);

    // Case 1: Has Task but missing Description
    if (hasTask && !hasDescription) {
      missingDescriptionCount++;
      Logger.log(`Row ${rowNum}: ⚠️ WARNING — has task but missing description`);
      SpreadsheetApp.getUi().alert(
        "⚠️ Missing Description",
        `Row ${rowNum} — Task: "${rowTask}"\nDate: ${rowDateNormalized.toDateString()}\n\nThis task has no Task Deliverable Description (Column J).\nPlease add a description.`,
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    }

    // Case 2: Has Description but missing Task
    if (!hasTask && hasDescription) {
      missingTaskCount++;
      Logger.log(`Row ${rowNum}: ⚠️ WARNING — has description but missing task`);
      SpreadsheetApp.getUi().alert(
        "⚠️ Missing Task",
        `Row ${rowNum} — Description: "${rowDescription}"\nDate: ${rowDateNormalized.toDateString()}\n\nThis row has a description but no Task (Column I).\nPlease add a task.`,
        SpreadsheetApp.getUi().ButtonSet.OK
      );
    }
  }

  Logger.log("─────────────────────────────────────────────");
  Logger.log(`onOpenTaskReport: SUMMARY`);
  Logger.log(`  Total data rows        : ${data.length}`);
  Logger.log(`  Skipped (no date)      : ${skippedNoDate}`);
  Logger.log(`  Skipped (out of range) : ${skippedOutOfRange}`);
  Logger.log(`  Scanned (in range)     : ${scannedRows}`);
  Logger.log(`  ⚠️ Missing description  : ${missingDescriptionCount}`);
  Logger.log(`  ⚠️ Missing task         : ${missingTaskCount}`);
  Logger.log("─────────────────────────────────────────────");
  Logger.log("onOpenTaskReport: finished");
}


/*

*/

function onEditAutoChangeStatus(e) {
  const sheet = e.source.getActiveSheet();
  const range = e.range;

  // Only trigger on Column 9 (Task) and skip header
  if (range.getColumn() !== 9) return;
  if (range.getRow() === 1) return;

  const taskValue = range.getValue();
  if (!taskValue || taskValue.toString().trim() === "") return;

  const row = range.getRow();

  // 🔹 Get current status (Column 12)
  const currentStatus = sheet
    .getRange(row, 12)
    .getValue()
    .toString()
    .trim()
    .toLowerCase();

  // ❌ Skip if empty, recurring, or already in progress
  const blockedStatuses = ["", "daily", "weekly", "monthly", "in progress"];
  if (blockedStatuses.includes(currentStatus)) return;

  const taskLink = sheet.getRange(row, 11).getValue();

  const options = {
    method: "POST",
    contentType: "application/json",
    muteHttpExceptions: true
  };

  try {
    // 🔹 1. Update status to "in progress"
    const statusPayload = {
      task_link: taskLink,
      old_status: currentStatus,
      new_status: "in progress",
      what_to_update: "status"
    };

    UrlFetchApp.fetch(
      "https://n8n.heysnaply.com/webhook/update-clickup",
      {
        ...options,
        payload: JSON.stringify(statusPayload)
      }
    );

    // 🔹 2. Add assignee (based on file name)
    const fileName = e.source.getName();
    const assignee = fileName.split(" - ")[0].trim();

    const assigneePayload = {
      task_link: taskLink,
      assignee: assignee,
      what_to_update: "add_assignee"
    };

    UrlFetchApp.fetch(
      "https://n8n.heysnaply.com/webhook/update-clickup",
      {
        ...options,
        payload: JSON.stringify(assigneePayload)
      }
    );

  } catch (err) {
    Logger.log("Error sending to webhook: " + err.message);
  }
}

/*
  
*/

function onEditAutoChangeStatus(e) {
  Logger.log(JSON.stringify(e));

  const sheet = e.source.getActiveSheet();
  const range = e.range;

  if (range.getColumn() !== 9) return;
  if (range.getRow() === 1) return;

  const taskValue = range.getValue();
  if (!taskValue || taskValue.toString().trim() === "") return;

  const row = range.getRow();

  // 🔹 STATUS CHECK (Column 12)
  const currentStatus = sheet
    .getRange(row, 12)
    .getValue()
    .toString()
    .trim()
    .toLowerCase();

  // ❌ Skip if empty, recurring, or already in progress
  const blockedStatuses = ["", "daily", "weekly", "monthly", "in progress"];
  if (blockedStatuses.includes(currentStatus)) return;

  const taskLink = sheet.getRange(row, 11).getValue();

  const options = {
    method: "POST",
    contentType: "application/json",
    muteHttpExceptions: true
  };

  try {
    // 🔹 1. Update status to "in progress"
    const statusPayload = {
      task_link: taskLink,
      old_status: currentStatus,
      new_status: "in progress",
      what_to_update: "status"
    };

    UrlFetchApp.fetch(
      "https://n8n.heysnaply.com/webhook/update-clickup",
      {
        ...options,
        payload: JSON.stringify(statusPayload)
      }
    );

    // 🔹 Extract assignee from file name
    const fileName = e.source.getName();
    const assignee = fileName.split(" - ")[0].trim();

    // 🔹 2. Add assignee
    const assigneePayload = {
      task_link: taskLink,
      assignee: assignee,
      what_to_update: "add_assignee"
    };

    UrlFetchApp.fetch(
      "https://n8n.heysnaply.com/webhook/update-clickup",
      {
        ...options,
        payload: JSON.stringify(assigneePayload)
      }
    );

  } catch (err) {
    Logger.log("Error sending to webhook: " + err.message);
  }
}
/*
  
*/

function handleEdit(e) {
  if (!e) return;

  const range = e.range;
  const sheet = range.getSheet();
  const column = range.getColumn();
  const row = range.getRow();

  // ---------------------------------------------------------
  // SECTION A: LOGIC
  // ---------------------------------------------------------
  
  const exclusions = [
    "VIP Scale", "Snaply", "Xfnite", "Harmony", 
    "Stellar", "Admin | Jenesia Red", "Cedrick Sabrine | Personal"
  ];

  if (column === 9 && row > 1) {
    const currentTaskValue = range.getValue(); 
    const currentClient = sheet.getRange(row, 7).getValue(); // Col G

    if (currentTaskValue !== "" && exclusions.indexOf(currentClient) === -1) {
      SpreadsheetApp.getUi().alert('Submit Report the Previous Task to Paul Now for Triple Checking if Done');
      sendSlackNotification(sheet, row);
    } 
  }

  // ---------------------------------------------------------
  // SECTION B: TIMESTAMP
  // ---------------------------------------------------------
  if ((column === 2 || column === 3) && range.getValue() === " ") {
    var now = new Date();
    var time = Utilities.formatDate(now, Session.getScriptTimeZone(), "h:mm a");
    range.setValue(time);
  }
}

function sendSlackNotification(sheet, row) {
  var webhookUrl = ""; 

  // 1. GET DATA
  var clientName = sheet.getRange(row, 7).getValue();    
  var taskName = sheet.getRange(row, 9).getValue();      
  var deliverables = sheet.getRange(row, 10).getValue(); 
  var taskLink = sheet.getRange(row, 11).getValue();     

  var filename = SpreadsheetApp.getActiveSpreadsheet().getName();
  var employeeName = filename.split(/[-]? MA Daily Schedule/)[0].trim();

  // 2. URGENCY CHECK
  var combinedText = (String(taskName) + " " + String(deliverables)).toLowerCase();
  var isImportant = combinedText.includes("email") || combinedText.includes("automation");

  // 3. BUTTON SETUP
  var finalButtonUrl = taskLink;
  var finalButtonText = "Open Task Link";
  var spreadsheetUrl = SpreadsheetApp.getActiveSpreadsheet().getUrl();
  var linkString = String(taskLink);

  if (taskLink === "" || !linkString.includes("http")) {
    finalButtonUrl = spreadsheetUrl;
    finalButtonText = "Open Spreadsheet"; 
  }

  var buttonBlock = {
    "type": "actions",
    "elements": [
      {
        "type": "button",
        "text": { "type": "plain_text", "text": finalButtonText }, 
        "url": finalButtonUrl,                                      
        "style": "primary"
      }
    ]
  };

  // 4. CONTENT BLOCKS (Shared Details)
  var detailsBlocks = [
    {
      "type": "section",
      "fields": [
        { "type": "mrkdwn", "text": "*Client:*\n" + clientName },
        { "type": "mrkdwn", "text": "*Task:*\n" + taskName }
      ]
    },
    {
      "type": "section",
      "text": { "type": "mrkdwn", "text": "*Task Deliverables:*\n" + deliverables }
    }
  ];

  // 5. PAYLOAD CONSTRUCTION
  var payload = {};

  if (isImportant) {
    // === IMPORTANT MODE ===
    // Header is OUTSIDE the Red Bar (Fixes Double Text)
    // Content is INSIDE the Red Bar (Fixes Priority Look)
    // No Dividers inside Red Bar (Fixes Height/See More issue)
    
    payload = {
      "username": "Daily Schedule Bot",
      "icon_emoji": ":clipboard:",
      "text": "🚨 IMPORTANT - " + employeeName, // Notification Text
      "blocks": [
        {
          "type": "header",
          "text": { 
            "type": "plain_text", 
            "text": "🚨 IMPORTANT - " + employeeName, 
            "emoji": true 
          }
        }
      ],
      "attachments": [
        {
          "color": "#FF0000", // Red Bar
          "blocks": detailsBlocks.concat([buttonBlock]) // Add Content + Button
        }
      ]
    };

  } else {
    // === NORMAL MODE ===
    // Everything in Main Blocks (Green Checkmark Style)
    var normalHeader = {
      "type": "header",
      "text": { 
        "type": "plain_text", 
        "text": "✅ Task Finished: " + employeeName, 
        "emoji": true 
      }
    };
    
    var divider = { "type": "divider" };

    // Combine: Header + Divider + Details + Divider + Button
    var finalBlocks = [normalHeader, divider]
                      .concat(detailsBlocks)
                      .concat([divider, buttonBlock]);

    payload = {
      "username": "Daily Schedule Bot",
      "icon_emoji": ":clipboard:",
      "text": "✅ Task Finished: " + employeeName,
      "blocks": finalBlocks
    };
  }

  // 6. SEND
  var options = {
    "method": "post",
    "contentType": "application/json",
    "payload": JSON.stringify(payload)
  };

  try {
    UrlFetchApp.fetch(webhookUrl, options);
  } catch (err) {
    console.log("Slack Error: " + err.toString());
  }
}
