/**
 * 3SVK Week 2: outreach, webhook and SLA engine.
 * Shares withRetry() and logPipelineRun() from Week 1's workflow.gs in the same Apps Script project.
 */

// Creates the Week 2 columns and tabs, and turns practice mode on
function setupWeek2() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  ss.getSheetByName("Clean_Leads").getRange(1, 15, 1, 4).setValues([[
    "Outreach_Status", "Queued_At", "Dispatched_At", "Replied_At"
  ]]);

  const queue = ss.getSheetByName("Outreach_Queue") ||
    ss.insertSheet("Outreach_Queue");
  queue.getRange(1, 1, 1, 7).setValues([[
    "Lead_ID", "Email", "Tier", "Subject", "Body", "Mode", "Created_At"
  ]]);

  const escalations = ss.getSheetByName("Escalations") ||
    ss.insertSheet("Escalations");
  escalations.getRange(1, 1, 1, 5).setValues([[
    "Lead_ID", "Company_Name", "Dispatched_At", "Hours_Waiting", "Flagged_At"
  ]]);

  PropertiesService.getScriptProperties().setProperty("DRY_RUN", "true");

  Logger.log("Week 2 setup done. DRY_RUN is true.");
}

// Fills the email template that matches the lead's tier
function buildEmail(lead) {
  const templates = {
    Workflow_Audit: {
      subject: "Workflow audit idea for " + lead.company,
      offer: "a short audit to find repetitive steps your team of " +
        lead.teamSize + " could automate"
    },
    Workshop_Sponsor: {
      subject: "Workshop sponsorship idea for " + lead.company,
      offer: "co-sponsoring a hands-on automation workshop"
    },
    Partner_Referral: {
      subject: "Partnership idea for " + lead.company,
      offer: "a learning partnership on practical automation"
    }
  };

  const template = templates[lead.tier];
  if (!template) return null;

  return {
    subject: template.subject,
    body: "Hello " + lead.contact + ",\n\nWe would like to discuss " +
      template.offer + ".\n\nRegards,\n3SVK Team"
  };
}

// NEW -> QUEUED for leads scoring 70 or more
function queueOutreach() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log("Another run is in progress.");
    return 0;
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const leadSheet = ss.getSheetByName("Clean_Leads");
    const queue = ss.getSheetByName("Outreach_Queue");
    const dryRun = PropertiesService.getScriptProperties()
      .getProperty("DRY_RUN") !== "false";

    const rows = leadSheet.getDataRange().getValues();
    const queuedIds = queue.getDataRange().getValues().map(r => r[0]);
    let count = 0;

    for (let i = 1; i < rows.length; i++) {
      const row = rows[i];
      const status = row[14] || "NEW";
      if (status !== "NEW" || Number(row[11]) < 70) continue;

      const lead = {
        id: row[0], company: row[1], contact: row[2],
        email: row[3], teamSize: row[5], tier: row[12]
      };
      const email = buildEmail(lead);
      if (!email) continue;

      // Never queue the same lead twice
      if (!queuedIds.includes(lead.id)) {
        queue.appendRow([
          lead.id, lead.email, lead.tier, email.subject, email.body,
          dryRun ? "DRY_RUN" : "LIVE", new Date()
        ]);
        count++;
      }

      leadSheet.getRange(i + 1, 15, 1, 2)
        .setValues([["QUEUED", new Date()]]);
    }

    Logger.log("Queued: " + count);
    return count;
  } finally {
    lock.releaseLock();
  }
}

// QUEUED -> DISPATCHED. Dry run sends nothing.
function dispatchOutreach() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log("Another run is in progress.");
    return 0;
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const leadSheet = ss.getSheetByName("Clean_Leads");
    const messages = ss.getSheetByName("Outreach_Queue")
      .getDataRange().getValues();
    const props = PropertiesService.getScriptProperties();
    const dryRun = props.getProperty("DRY_RUN") !== "false";
    const testEmail = props.getProperty("TEST_EMAIL");

    // Live mode only ever emails your own test address
    if (!dryRun && !testEmail) {
      Logger.log("Set TEST_EMAIL before live mode.");
      return 0;
    }

    let quota = MailApp.getRemainingDailyQuota();
    Logger.log("Email quota left: " + quota);

    const rows = leadSheet.getDataRange().getValues();
    let sent = 0;
    let errors = 0;

    for (let i = 1; i < rows.length; i++) {
      if (rows[i][14] !== "QUEUED") continue;
      if (!dryRun && quota < 1) break;

      try {
        if (!dryRun) {
          const message = messages.find(m => m[0] === rows[i][0]);
          if (!message) throw new Error("No queued message");
                    // Claim the row first so a crash can't cause a resend
          leadSheet.getRange(i + 1, 15).setValue("SENDING");
          SpreadsheetApp.flush();
          withRetry(() =>
            MailApp.sendEmail(testEmail, message[3], message[4]));
          quota--;
        }

        leadSheet.getRange(i + 1, 15).setValue("DISPATCHED");
        leadSheet.getRange(i + 1, 17).setValue(new Date());
        SpreadsheetApp.flush();
        sent++;
      } catch (error) {
        errors++;
        Logger.log(rows[i][0] + " failed: " + error.message);
      }
    }

    logPipelineRun(Utilities.getUuid(), sent + errors, sent, 0, errors,
      dryRun ? "Week 2 dispatch (dry run)" : "Week 2 dispatch (live test)");

    Logger.log("Dispatched: " + sent + ", errors: " + errors);
    return sent;
  } finally {
    lock.releaseLock();
  }
}

// Run once: creates the secret token without printing it
function setupWebhookToken() {
  PropertiesService.getScriptProperties()
    .setProperty("WEBHOOK_TOKEN", Utilities.getUuid());
  Logger.log("Token saved.");
}

// Logs a safe summary only: no token, names or emails
function logWebhook(leadId, event, result) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName("Webhook_Log");
  if (!sheet) {
    sheet = ss.insertSheet("Webhook_Log");
    sheet.appendRow(["Time", "Lead_ID", "Event", "Result"]);
  }
  sheet.appendRow([new Date(), leadId, event, result]);
}

function reply(result) {
  return ContentService.createTextOutput(JSON.stringify({ result: result }))
    .setMimeType(ContentService.MimeType.JSON);
}

// Accepts {"token": "...", "lead_id": "L-101", "event": "reply"}
function doPost(e) {
  let data;
  try {
    data = JSON.parse(e.postData.contents);
  }    catch (error) {
    logWebhook("", "", "invalid_json");
    return reply("invalid_json");
  }

  const token = PropertiesService.getScriptProperties()
    .getProperty("WEBHOOK_TOKEN");
  if (!token || !data || data.token !== token) {
    logWebhook("", "", "unauthorized");
    return reply("unauthorized");
  }

  const events = ["reply", "meeting_booked", "bounce"];
  if (!/^L-\d+$/.test(data.lead_id) || !events.includes(data.event)) {
    logWebhook("", "", "invalid_payload");
    return reply("invalid_payload");
  }

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return reply("busy_try_again");

  try {
    const sheet = SpreadsheetApp.getActiveSpreadsheet()
      .getSheetByName("Clean_Leads");
    const rows = sheet.getDataRange().getValues();
    const i = rows.findIndex(row => row[0] === data.lead_id);
    let result = "lead_not_found";

    if (i > 0) {
      const status = rows[i][14];
      const bounced = data.event === "bounce";
      const allowed = status === "DISPATCHED" ||
        (status === "ESCALATED" && !bounced);
      result = "ignored";

      if (allowed) {
        sheet.getRange(i + 1, 15)
          .setValue(bounced ? "ESCALATED" : "REPLIED");

        if (bounced) {
          SpreadsheetApp.getActiveSpreadsheet()
            .getSheetByName("Escalations")
            .appendRow([rows[i][0], rows[i][1], rows[i][16], "Bounce",
              new Date()]);
        } else {
          sheet.getRange(i + 1, 18).setValue(new Date());
        }
        result = "updated";
      }
    }

    logWebhook(data.lead_id, data.event, result);
    return reply(result);
  } catch (error) {
    logWebhook(data.lead_id, data.event, "error");
    return reply("error");
  } finally {
    lock.releaseLock();
  }
}

// Pretends to be an outside system calling doPost
function testWebhook() {
  const token = PropertiesService.getScriptProperties()
    .getProperty("WEBHOOK_TOKEN");

  const tests = [
    { token: "wrong", lead_id: "L-101", event: "reply" },
    { token: token, lead_id: "L-101", event: "reply" },
    { token: token, lead_id: "L-101", event: "reply" },
    { token: token, lead_id: "L-102", event: "bounce" }
  ];

  tests.forEach(test => {
    const response = doPost({
      postData: { contents: JSON.stringify(test) }
    });
    Logger.log(test.lead_id + " " + test.event + ": " +
      response.getContent());
  });
}


// DISPATCHED for more than 48 hours -> ESCALATED, with one digest
function checkSlaBreaches() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    Logger.log("Another run is in progress.");
    return 0;
  }

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const leadSheet = ss.getSheetByName("Clean_Leads");
    const escalations = ss.getSheetByName("Escalations");
    const rows = leadSheet.getDataRange().getValues();
    const now = new Date();
    const breached = [];

    for (let i = 1; i < rows.length; i++) {
      if (rows[i][14] !== "DISPATCHED" || !rows[i][16]) continue;

      const hours = (now - new Date(rows[i][16])) / 3600000;
      if (!(hours > 48)) continue;

      escalations.appendRow([
        rows[i][0], rows[i][1], rows[i][16], Math.floor(hours), now
      ]);
      leadSheet.getRange(i + 1, 15).setValue("ESCALATED");
      breached.push(rows[i][0]);
    }

    let errors = 0;
    if (breached.length) {
      const digest = breached.length + " lead(s) overdue: " +
        breached.join(", ");
      const props = PropertiesService.getScriptProperties();
      const dryRun = props.getProperty("DRY_RUN") !== "false";
      const testEmail = props.getProperty("TEST_EMAIL");

      if (dryRun) {
        Logger.log("DRY RUN digest: " + digest);
      } else if (testEmail && MailApp.getRemainingDailyQuota() > 0) {
        try {
          withRetry(() =>
            MailApp.sendEmail(testEmail, "SLA digest", digest));
        } catch (error) {
          errors = 1;
          Logger.log("Digest failed: " + error.message);
        }
      } else {
        Logger.log("Digest not sent: " + digest);
      }
    }

    logPipelineRun(Utilities.getUuid(), breached.length, 0,
      breached.length, errors, "Week 2 SLA check");

    Logger.log("Escalated: " + breached.length);
    return breached.length;
  } finally {
    lock.releaseLock();
  }
}

// Test only: makes L-104 look 49 hours old
function testSlaBreach() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet()
    .getSheetByName("Clean_Leads");
  const rows = sheet.getDataRange().getValues();
  const i = rows.findIndex(row => row[0] === "L-104");

  if (i < 1 || rows[i][14] !== "DISPATCHED") {
    Logger.log("L-104 is not DISPATCHED.");
  } else {
    sheet.getRange(i + 1, 17)
      .setValue(new Date(Date.now() - 49 * 3600000));
    SpreadsheetApp.flush();
  }
  checkSlaBreaches();
}

// Run once: checks for breaches every hour
function installSlaTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === "checkSlaBreaches")
    .forEach(t => ScriptApp.deleteTrigger(t));

  ScriptApp.newTrigger("checkSlaBreaches").timeBased().everyHours(1)
    .create();
  Logger.log("Hourly SLA trigger installed.");
}

// Sample runner: queue -> dispatch -> SLA check
function runWeek2Pipeline() {
  try {
    const queued = queueOutreach();
    const sent = dispatchOutreach();
    const escalated = checkSlaBreaches();

    logPipelineRun(Utilities.getUuid(), queued, sent, escalated, 0,
      "Week 2 pipeline (queued/sent/escalated)");
    Logger.log("Week 2 pipeline completed.");
  } catch (error) {
    Logger.log("Week 2 pipeline failed: " + error.message);
    logPipelineRun(Utilities.getUuid(), 0, 0, 0, 1,
      "Week 2 failed: " + error.message);
  }
}

// Tests bad JSON and the meeting_booked event
function testMoreWebhooks() {
  const token = PropertiesService.getScriptProperties()
    .getProperty("WEBHOOK_TOKEN");
  const booked = { token: token, lead_id: "L-105", event: "meeting_booked" };

  Logger.log(doPost({ postData: { contents: "not json" } }).getContent());
  Logger.log(doPost({ postData: { contents: JSON.stringify(booked) } })
    .getContent());
}
