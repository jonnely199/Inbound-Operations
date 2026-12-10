const BRIDGE_SHEET_ID = '1FiVvN1-p5cUZjUc9qkZSavPsDWIEtKYrG-3eB2ow04g';

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return ContentService.createTextOutput(JSON.stringify({ code: 0 }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const body = JSON.parse(e.postData.contents);

    if (body.event_type === 'event_verification' && body.event && body.event.seatalk_challenge) {
      return ContentService.createTextOutput(
        JSON.stringify({ seatalk_challenge: body.event.seatalk_challenge })
      ).setMimeType(ContentService.MimeType.JSON);
    }

    if (body.event_type === 'new_mentioned_message_received_from_group_chat' && body.event) {
      const groupId = body.event.group_id || '';
      const msg = body.event.message || {};
      
      // Kunin ang buong text (pati plain_text kung meron) at tanggalin ang XML/mention tags
      let rawText = (msg.text && (msg.text.plain_text || msg.text.content)) || '';
      rawText = rawText.replace(/<[^>]*>/g, ' ').replace(/\s+/g, ' ').trim();

      if (groupId) {
        const ss = SpreadsheetApp.openById(BRIDGE_SHEET_ID);
        const sheet = ss.getSheets()[0];
        sheet.appendRow([new Date(), groupId, rawText, 'PENDING']);
      }
    }

    return ContentService.createTextOutput(JSON.stringify({ code: 0 }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    Logger.log('Bridge Error: ' + err.message);
    return ContentService.createTextOutput(JSON.stringify({ code: 0 }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  return ContentService.createTextOutput('Bridge is LIVE!');
}
