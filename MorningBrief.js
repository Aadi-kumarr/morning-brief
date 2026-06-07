const props = PropertiesService.getScriptProperties();
const ANTHROPIC_API_KEY = props.getProperty("ANTHROPIC_API_KEY");
const OPENAI_API_KEY = props.getProperty("OPENAI_API_KEY");
const TWILIO_ACCOUNT_SID = props.getProperty("TWILIO_ACCOUNT_SID");
const TWILIO_AUTH_TOKEN = props.getProperty("TWILIO_AUTH_TOKEN");
const SHEET_ID = props.getProperty("SHEET_ID");
const CLIENT_EMAIL = props.getProperty("CLIENT_EMAIL");

function setupSecureKeys() {
  const scriptProperties = PropertiesService.getScriptProperties();
  
  scriptProperties.setProperties({
    "ANTHROPIC_API_KEY": "your_api_key_here",
    "OPENAI_API_KEY": "your_api_key_here",
    "TWILIO_ACCOUNT_SID": "your_account_number",
    "TWILIO_AUTH_TOKEN": "your_auth_token",
    "SHEET_ID": "your_sheet_id",
    "CLIENT_EMAIL": "client_email_id"
  });
  
  Logger.log("Keys stored securely!");
}

function addMoreSecureKeys() {
  const scriptProperties = PropertiesService.getScriptProperties();
  
  scriptProperties.setProperties({
    "CLIENT_PHONE": "+919910333799",  // client's phone number
    "TWILIO_NUMBER": "+19127335846"   // your Twilio number
  });
  
  Logger.log("Additional keys stored!");
}

function callClaude(prompt) {
  const url = "https://api.anthropic.com/v1/messages";
  
  const payload = {
    model: "claude-sonnet-4-5",
    max_tokens: 1000,
    messages: [
      {
        role: "user",
        content: prompt
      }
    ]
  };

  const options = {
    method: "post",
    contentType: "application/json",
    headers: {
      "x-api-key": ANTHROPIC_API_KEY,
      "anthropic-version": "2023-06-01"
    },
    payload: JSON.stringify(payload)
  };

  const response = UrlFetchApp.fetch(url, options);
  const data = JSON.parse(response.getContentText());
  return data.content[0].text;
}

function testClaude() {
  const response = callClaude("Say 'API connection successful' and nothing else.");
  Logger.log(response);
}


function extractLeadFromEmail(emailBody, emailFrom, emailSubject) {
  const prompt = `
You are an AI assistant for a General Contracting business. 
Analyze this email and extract lead information as JSON.

Email From: ${emailFrom}
Email Subject: ${emailSubject}
Email Body: ${emailBody}

Return ONLY a valid JSON object with exactly these fields, nothing else, no explanation:
{
  "prospect_name": "string or null",
  "email": "string or null",
  "phone": "string or null",
  "project_location": "string or null",
  "project_type": "Kitchen Remodel / Bathroom / Addition / Deck / Handyman / Commercial / Other / Unknown",
  "urgency": "Immediate / Standard / Discovery / Unknown",
  "budget_scope": "string or null",
  "score": 1-5,
  "score_reason": "string",
  "is_spam": true or false,
  "summary": "2-3 sentence summary of the lead"
}

Scoring rules:
- Score 5: Clear scope + high value project (Kitchen, Addition, Commercial) + location mentioned
- Score 4: Good project type + some details but missing location or budget
- Score 3: Decent inquiry but vague on scope
- Score 2: Small jobs or very little info
- Score 1: Spam, robocall, telemarketing, out of scope

Never guess or hallucinate. If something is not mentioned set it to null.
`;

  const response = callClaude(prompt);
  const cleaned = response.replace(/```json|```/g, "").trim();
  return JSON.parse(cleaned);
}

function testExtraction() {
  const testEmail = {
    from: "john.doe@gmail.com",
    subject: "Kitchen Remodel Inquiry",
    body: "Hi, my name is John Doe. I'm looking to completely gut and remodel my 1980s kitchen at 123 Main St, Austin TX. Budget is around $75,000 and I'm hoping to start next month. Please call me at 555-123-4567."
  };

  const result = extractLeadFromEmail(
    testEmail.body,
    testEmail.from,
    testEmail.subject
  );
  
  Logger.log(JSON.stringify(result, null, 2));
}


function writeLeadToSheet(leadData, source, dateAdded) {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getActiveSheet();
  
  // Check for existing lead first
  const existingRow = findExistingLead(leadData.email, leadData.phone);
  
  if (existingRow) {
    // Lead already exists — update timeline and source
    Logger.log(`Duplicate found at row ${existingRow} — updating timeline`);
    
    const currentTimeline = sheet.getRange(existingRow, 11).getValue();
    const currentSource = sheet.getRange(existingRow, 10).getValue();
    const currentScore = sheet.getRange(existingRow, 8).getValue();
    
    // Append new interaction to timeline
    const updatedTimeline = currentTimeline + 
      ` | ${source} (${dateAdded}): ${leadData.summary}`;
    
    // Append new source if different
    const updatedSource = currentSource.includes(source) ? 
      currentSource : currentSource + " + " + source;
    
    // Keep highest score
    const updatedScore = Math.max(currentScore, leadData.score);
    
    // Update the row
    sheet.getRange(existingRow, 8).setValue(updatedScore);
    sheet.getRange(existingRow, 10).setValue(updatedSource);
    sheet.getRange(existingRow, 11).setValue(updatedTimeline);
    
    Logger.log(`Lead updated: ${leadData.prospect_name}`);
    
  } else {
    // New lead — append fresh row
    sheet.appendRow([
      leadData.prospect_name,
      leadData.email,
      leadData.phone,
      leadData.project_location,
      leadData.project_type,
      leadData.urgency,
      leadData.budget_scope,
      leadData.score,
      "New",
      source,
      leadData.summary,
      dateAdded
    ]);
    
    Logger.log(`New lead added: ${leadData.prospect_name}`);
  }
}

function testSheetWrite() {
  const testLead = {
    prospect_name: "John Doe",
    email: "john.doe@gmail.com",
    phone: "555-123-4567",
    project_location: "123 Main St, Austin TX",
    project_type: "Kitchen Remodel",
    urgency: "Immediate",
    budget_scope: "$75,000",
    score: 5,
    summary: "John Doe is seeking a complete gut remodel of his 1980s kitchen. Budget $75k, starting next month."
  };

  writeLeadToSheet(testLead, "Email", new Date().toLocaleDateString());
  Logger.log("Lead written to sheet successfully");
}


function fetchYesterdaysEmails() {
  const yesterday = new Date();
  yesterday.setDate(yesterday.getDate() - 1);
  
  const query = `after:${Math.floor(yesterday.getTime()/1000)} -from:me -label:sent`;
  
  const threads = GmailApp.search(query, 0, 50);
  const emails = [];

  // Known noise domains to skip
  const skipDomains = [
    "google.com", "accounts.google.com", "instagram.com",
    "pinterest.com", "leetcode.com", "codeforces.com",
    "anthropic.com", "link.com", "recruiting.uhg.com",
    "stitch-noreply@google.com", "mail.instagram.com",
    "discover.pinterest.com", "no-reply@leetcode.com"
  ];

  threads.forEach(thread => {
    const messages = thread.getMessages();
    messages.forEach(message => {
      const from = message.getFrom();
      
      // Skip known noise
      const isNoise = skipDomains.some(domain => from.includes(domain));
      if (isNoise) return;

      emails.push({
        from: from,
        subject: message.getSubject(),
        body: message.getPlainBody().substring(0, 1500),
        date: message.getDate().toLocaleDateString()
      });
    });
  });

  Logger.log("Total emails after filtering: " + emails.length);
  return emails;
}

function testGmailFetch() {
  const emails = fetchYesterdaysEmails();
  Logger.log("Emails fetched: " + emails.length);
  emails.forEach((email, index) => {
    Logger.log(`Email ${index + 1}: From: ${email.from} | Subject: ${email.subject}`);
  });
}



function runNightlyBatch() {
  const emails = fetchYesterdaysEmails();

  if (emails.length === 0) {
    Logger.log("No new emails found. Exiting.");
    return;
  }

  Logger.log(`Processing ${emails.length} emails...`);

  emails.forEach((email, index) => {
    let rawRow = null;
    try {
      Logger.log(`Processing email ${index + 1}: ${email.subject}`);

      // FAIL-SAFE: Save raw email first
      rawRow = saveRawMessage(
        "Email",
        email.from,
        `Subject: ${email.subject}\n\n${email.body}`,
        email.date
      );

      const leadData = extractLeadFromEmail(
        email.body,
        email.from,
        email.subject
      );

      if (leadData.is_spam) {
        Logger.log(`Skipping spam: ${email.subject}`);
        markRawMessageProcessed(rawRow, true, "Spam - skipped");
        return;
      }

      writeLeadToSheet(leadData, "Email", email.date);
      markRawMessageProcessed(rawRow, true, "");
      Logger.log(`Lead written: ${leadData.prospect_name} | Score: ${leadData.score}`);

      Utilities.sleep(1000);

    } catch (error) {
      Logger.log(`Error processing email ${index + 1}: ${error.message}`);
      // Mark as failed in raw sheet so it can be reprocessed
      if (rawRow) {
        markRawMessageProcessed(rawRow, false, error.message);
      }
    }
  });

  Logger.log("Nightly batch complete.");
}

function generateMorningBrief() {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getActiveSheet();
  const data = sheet.getDataRange().getValues();
  
  // Skip header row
  const leads = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === "") continue;
    leads.push({
      prospect_name: data[i][0],
      email: data[i][1],
      phone: data[i][2],
      project_location: data[i][3],
      project_type: data[i][4],
      urgency: data[i][5],
      budget_scope: data[i][6],
      score: data[i][7],
      status: data[i][8],
      source: data[i][9],
      summary: data[i][10],
      date_added: data[i][11]
    });
  }

  // Sort by score descending
  leads.sort((a, b) => b.score - a.score);

  // Split into tiers
  const hotLeads = leads.filter(l => l.score >= 4);
  const monitorLeads = leads.filter(l => l.score === 2 || l.score === 3);
  const filteredLeads = leads.filter(l => l.score === 1);

  const today = new Date().toLocaleDateString('en-US', { 
    weekday: 'long', 
    year: 'numeric', 
    month: 'long', 
    day: 'numeric' 
  });

  let html = `
<!DOCTYPE html>
<html>
<head>
  <style>
    body { font-family: Arial, sans-serif; max-width: 700px; margin: 0 auto; padding: 20px; background: #f5f5f5; }
    .header { background: #1a1a2e; color: white; padding: 20px; border-radius: 8px; text-align: center; margin-bottom: 20px; }
    .header h1 { margin: 0; font-size: 24px; }
    .header p { margin: 5px 0 0 0; color: #aaa; }
    .section { background: white; border-radius: 8px; padding: 20px; margin-bottom: 20px; }
    .section-title { font-size: 18px; font-weight: bold; margin-bottom: 15px; padding-bottom: 10px; border-bottom: 2px solid #eee; }
    .hot { border-left: 4px solid #e74c3c; }
    .monitor { border-left: 4px solid #f39c12; }
    .filtered { border-left: 4px solid #95a5a6; }
    .lead-card { background: #f9f9f9; border-radius: 6px; padding: 15px; margin-bottom: 12px; }
    .lead-name { font-size: 16px; font-weight: bold; color: #1a1a2e; }
    .lead-meta { color: #666; font-size: 13px; margin: 5px 0; }
    .lead-summary { font-size: 14px; margin-top: 8px; color: #333; }
    .score-badge { display: inline-block; background: #e74c3c; color: white; padding: 2px 8px; border-radius: 12px; font-size: 12px; font-weight: bold; margin-left: 8px; }
    .score-badge-yellow { background: #f39c12; }
    .tag { display: inline-block; background: #eee; color: #555; padding: 2px 8px; border-radius: 12px; font-size: 12px; margin-right: 5px; }
    .empty { color: #999; font-style: italic; font-size: 14px; }
  </style>
</head>
<body>
  <div class="header">
    <h1>The Morning Brief</h1>
    <p>${today}</p>
  </div>
`;

  // HOT LEADS
  html += `
  <div class="section hot">
    <div class="section-title">[HOT] ACTION REQUIRED — High Value Leads (${hotLeads.length})</div>
`;
  if (hotLeads.length === 0) {
    html += `<p class="empty">No high value leads today.</p>`;
  } else {
    hotLeads.forEach((lead, i) => {
      html += `
    <div class="lead-card">
      <div class="lead-name">${i+1}. ${lead.prospect_name || "Unknown"} 
        <span class="score-badge">Score ${lead.score}</span>
      </div>
      <div class="lead-meta">
        <span class="tag">${lead.project_type}</span>
        <span class="tag">${lead.project_location || "Location not mentioned"}</span>
        <span class="tag">${lead.urgency}</span>
      </div>
      <div class="lead-meta">
        Phone: ${lead.phone || "No phone"} &nbsp;|&nbsp; 
        Email: ${lead.email || "No email"} &nbsp;|&nbsp;
        Budget: ${lead.budget_scope || "Not mentioned"}
      </div>
      <div class="lead-summary">${lead.summary}</div>
      <div class="lead-meta" style="margin-top:8px; color:#999; font-size:12px;">
        Source: ${lead.source} | Date: ${lead.date_added}
      </div>
    </div>
`;
    });
  }
  html += `</div>`;

  // MONITOR LEADS
  html += `
  <div class="section monitor">
    <div class="section-title">[MONITOR] LOW PRIORITY (${monitorLeads.length})</div>
`;
  if (monitorLeads.length === 0) {
    html += `<p class="empty">No leads to monitor.</p>`;
  } else {
    monitorLeads.forEach((lead, i) => {
      html += `
    <div class="lead-card">
      <div class="lead-name">${i+1}. ${lead.prospect_name || "Unknown"}
        <span class="score-badge score-badge-yellow">Score ${lead.score}</span>
      </div>
      <div class="lead-meta">
        <span class="tag">${lead.project_type}</span>
        <span class="tag">${lead.urgency}</span>
      </div>
      <div class="lead-summary">${lead.summary}</div>
    </div>
`;
    });
  }
  html += `</div>`;

  // FILTERED
  html += `
  <div class="section filtered">
    <div class="section-title">[FILTERED] OUT (${filteredLeads.length})</div>
`;
  if (filteredLeads.length === 0) {
    html += `<p class="empty">Nothing filtered out today.</p>`;
  } else {
    filteredLeads.forEach(lead => {
      html += `<div class="lead-meta">- ${lead.prospect_name || "Unknown"} — ${lead.project_type}</div>`;
    });
  }
  html += `</div>`;

  html += `</body></html>`;

  return html;
}


function testMorningBrief() {
  // Send HTML email
  const html = generateMorningBrief();
  GmailApp.sendEmail(
    CLIENT_EMAIL,
    "The Morning Brief - " + new Date().toLocaleDateString(),
    "Please view this email in HTML mode.",
    { htmlBody: html }
  );
  Logger.log("Morning Brief email sent!");

  // Send SMS summary
  sendMorningBriefSMS();
  Logger.log("Morning Brief SMS sent!");
}

function setupTriggers() {
  
  // Delete any existing triggers first to avoid duplicates
  ScriptApp.getProjectTriggers().forEach(trigger => {
    ScriptApp.deleteTrigger(trigger);
  });

  // Trigger 1: 2 AM - Nightly Batch
  ScriptApp.newTrigger("runNightlyBatch")
    .timeBased()
    .everyDays(1)
    .atHour(2)
    .create();

  // Trigger 2: 6 AM - Morning Brief
  ScriptApp.newTrigger("testMorningBrief")
    .timeBased()
    .everyDays(1)
    .atHour(6)
    .create();

  Logger.log("Triggers set up successfully!");
}


function findExistingLead(email, phone) {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getActiveSheet();
  const data = sheet.getDataRange().getValues();
  
  // Skip header row
  for (let i = 1; i < data.length; i++) {
    const existingEmail = data[i][1];
    const existingPhone = data[i][2];
    
    // Match by email
    if (email && existingEmail && 
        email.toLowerCase() === existingEmail.toLowerCase()) {
      return i + 1; // return row number (1-indexed)
    }
    
    // Match by phone
    if (phone && existingPhone) {
      const cleanNew = phone.toString().replace(/\D/g, "");
      const cleanExisting = existingPhone.toString().replace(/\D/g, "");
      if (cleanNew === cleanExisting) {
        return i + 1;
      }
    }
    
  }
  
  return null; // no match found
}

// ============================================================
// TWILIO SMS HANDLER
// This function receives incoming SMS from Twilio webhook
// ============================================================

function doPost(e) {
  try {
    const params = e.parameter;
    const date = new Date().toLocaleDateString();

    // Voicemail
    if (params.RecordingUrl) {
      Logger.log("Incoming voicemail detected");

      // FAIL-SAFE: Save raw voicemail URL first
      const rawRow = saveRawMessage(
        "Voicemail",
        params.From,
        `Recording URL: ${params.RecordingUrl}`,
        date
      );

      handleVoicemail(params);
      markRawMessageProcessed(rawRow, true, "");
      return ContentService.createTextOutput("OK");
    }

    // SMS
    if (params.Body) {
      Logger.log("Incoming SMS detected");

      // FAIL-SAFE: Save raw SMS first
      const rawRow = saveRawMessage(
        "SMS",
        params.From,
        params.Body,
        date
      );

      const leadData = extractLeadFromEmail(
        params.Body,
        params.From,
        "SMS Inquiry"
      );

      if (leadData.is_spam) {
        Logger.log(`Skipping spam SMS from: ${params.From}`);
        markRawMessageProcessed(rawRow, true, "Spam - skipped");
        return ContentService.createTextOutput("OK");
      }

      writeLeadToSheet(leadData, "SMS", date);
      markRawMessageProcessed(rawRow, true, "");
      Logger.log(`SMS lead saved: ${params.From}`);
    }

  } catch (error) {
    Logger.log(`Error in doPost: ${error.message}`);
  }

  return ContentService.createTextOutput("OK");
}

function testSMSSimulation() {
  // Simulate what Twilio would send us
  const simulatedSMS = {
    parameter: {
      From: "+15551112222",
      Body: "Hi, my name is Raj Patel. I want to remodel my kitchen at 22 MG Road, Austin TX. Budget is $60,000. Ready to start next month."
    }
  };
  
  const result = doPost(simulatedSMS);
  Logger.log("SMS simulation result: " + result.getContent());
}



// ============================================================
// WHISPER TRANSCRIPTION
// Downloads voicemail audio from Twilio and transcribes it
// ============================================================

function transcribeVoicemail(audioUrl) {
  // Download audio file from Twilio
  const audioResponse = UrlFetchApp.fetch(audioUrl, {
    headers: {
      "Authorization": "Basic " + Utilities.base64Encode(
        TWILIO_ACCOUNT_SID + ":" + TWILIO_AUTH_TOKEN
      )
    }
  });
  
  const audioBlob = audioResponse.getBlob().setName("voicemail.mp3");
  
  // Send to OpenAI Whisper for transcription
  const formData = {
    "file": audioBlob,
    "model": "whisper-1",
    "language": "en"
  };

  const whisperResponse = UrlFetchApp.fetch(
    "https://api.openai.com/v1/audio/transcriptions", {
    method: "post",
    headers: {
      "Authorization": "Bearer " + OPENAI_API_KEY
    },
    payload: formData
  });

  const result = JSON.parse(whisperResponse.getContentText());
  return result.text;
}


// ============================================================
// VOICEMAIL HANDLER
// Receives voicemail recording URL from Twilio webhook
// Transcribes and extracts lead info
// ============================================================

function handleVoicemail(params) {
  try {
    const recordingUrl = params.RecordingUrl;
    const from = params.From;
    const date = new Date().toLocaleDateString();

    Logger.log(`Voicemail received from: ${from}`);
    Logger.log(`Recording URL: ${recordingUrl}`);

    // Step 1: Transcribe audio using Whisper
    const transcript = transcribeVoicemail(recordingUrl + ".mp3");
    Logger.log(`Transcript: ${transcript}`);

    // Step 2: Extract lead info using Claude
    const leadData = extractLeadFromEmail(
      transcript,
      from,
      "Voicemail Inquiry"
    );

    // Skip spam
    if (leadData.is_spam) {
      Logger.log(`Skipping spam voicemail from: ${from}`);
      return;
    }

    // Step 3: Write to sheet with Voicemail as source
    writeLeadToSheet(leadData, "Voicemail", date);
    Logger.log(`Voicemail lead saved: ${from}`);

  } catch (error) {
    Logger.log(`Error processing voicemail: ${error.message}`);
  }
}


function doGet(e) {
  const twiml = `<?xml version="1.0" encoding="UTF-8"?>
<Response>
  <Say>Hi, you've reached our contracting business. 
  Please leave your name, number, project details 
  and we'll call you back shortly.</Say>
  <Record 
    maxLength="120"
    playBeep="true"
    recordingStatusCallback="${e && e.parameter ? 
      ScriptApp.getService().getUrl() : 'YOUR_WEBHOOK_URL'}"
    recordingStatusCallbackMethod="POST"
  />
</Response>`;

  return ContentService
    .createTextOutput(twiml)
    .setMimeType(ContentService.MimeType.XML);
}

function testVoicemailSimulation() {
  // Simulate what Twilio sends when a voicemail is recorded
  const simulatedVoicemail = {
    parameter: {
      From: "+15559876543",
      RecordingUrl: "https://api.twilio.com/2010-04-01/Accounts/YOUR_ACCOUNT_SID/Recordings/YOUR_RECORDING_SID",
      RecordingSid: "TEST_RECORDING",
      CallSid: "TEST_CALL",
      RecordingDuration: "30"
    }
  };

  const result = doPost(simulatedVoicemail);
  Logger.log("Voicemail simulation result: " + result.getContent());
}


function testWhisperOnly() {
  // Test transcript — simulates what Whisper would return
  const fakeTranscript = "Hi this is Mike Johnson calling about a bathroom remodel at 789 Pine Street Dallas Texas. Budget is around 45000 dollars. Please call me back at 555 999 8888. Thank you.";

  const leadData = extractLeadFromEmail(
    fakeTranscript,
    "+15559998888",
    "Voicemail Inquiry"
  );

  Logger.log(JSON.stringify(leadData, null, 2));
  
  writeLeadToSheet(leadData, "Voicemail", new Date().toLocaleDateString());
  Logger.log("Voicemail lead written to sheet");
}


// ============================================================
// FAIL-SAFE RAW STORAGE
// Saves raw message before AI processing
// If Claude fails, raw data is still accessible
// ============================================================

function saveRawMessage(source, from, content, date) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  
  // Get or create Raw Messages sheet
  let rawSheet = ss.getSheetByName("Raw Messages");
  if (!rawSheet) {
    rawSheet = ss.insertSheet("Raw Messages");
    // Add headers
    rawSheet.appendRow([
      "Date",
      "Source",
      "From",
      "Raw Content",
      "Processed",
      "Error"
    ]);
    // Bold headers
    rawSheet.getRange(1, 1, 1, 6).setFontWeight("bold");
    rawSheet.setFrozenRows(1);
  }
  
  // Save raw message
  rawSheet.appendRow([
    date,
    source,
    from,
    content,
    "No",  // not yet processed
    ""     // no error yet
  ]);
  
  // Return row number for updating later
  return rawSheet.getLastRow();
}


function markRawMessageProcessed(rowNumber, success, errorMsg) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const rawSheet = ss.getSheetByName("Raw Messages");
  
  if (!rawSheet) return;
  
  rawSheet.getRange(rowNumber, 5).setValue(success ? "Yes" : "Failed");
  rawSheet.getRange(rowNumber, 6).setValue(errorMsg || "");
}



// ============================================================
// SMS MORNING BRIEF
// Sends a short SMS summary to client at 6 AM
// ============================================================

function sendMorningBriefSMS() {
  const sheet = SpreadsheetApp.openById(SHEET_ID).getActiveSheet();
  const data = sheet.getDataRange().getValues();

  // Count leads by tier
  let hotCount = 0;
  let monitorCount = 0;
  let filteredCount = 0;
  let topLead = null;

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === "") continue;
    const score = data[i][7];
    if (score >= 4) {
      hotCount++;
      if (!topLead) {
        topLead = {
          name: data[i][0],
          type: data[i][4],
          phone: data[i][2]
        };
      }
    } else if (score >= 2) {
      monitorCount++;
    } else {
      filteredCount++;
    }
  }

  // Build SMS message
  let smsBody = `MORNING BRIEF ${new Date().toLocaleDateString()}\n`;
  smsBody += `HOT LEADS: ${hotCount}\n`;
  smsBody += `MONITOR: ${monitorCount}\n`;
  smsBody += `FILTERED: ${filteredCount}\n`;

  if (topLead) {
    smsBody += `\nTOP LEAD:\n`;
    smsBody += `${topLead.name} - ${topLead.type}\n`;
    smsBody += `Call: ${topLead.phone}`;
  }

  // Send via Twilio
  const twilioUrl = `https://api.twilio.com/2010-04-01/Accounts/${TWILIO_ACCOUNT_SID}/Messages.json`;

  const payload = {
    To: CLIENT_EMAIL.includes("@") ? 
      props.getProperty("CLIENT_PHONE") : CLIENT_EMAIL,
    From: props.getProperty("TWILIO_NUMBER"),
    Body: smsBody
  };

  const options = {
    method: "post",
    headers: {
      "Authorization": "Basic " + Utilities.base64Encode(
        TWILIO_ACCOUNT_SID + ":" + TWILIO_AUTH_TOKEN
      )
    },
    payload: payload
  };

  UrlFetchApp.fetch(twilioUrl, options);
  Logger.log("Morning Brief SMS sent successfully!");
}

