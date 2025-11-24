const fs = require('fs');
const path = require('path');
const { google } = require('googleapis');
const XLSX = require('xlsx');
const axios = require('axios');
require('dotenv').config();

const SCOPES = ['https://www.googleapis.com/auth/gmail.readonly'];
const TOKEN_PATH = path.join(__dirname, 'token.json');

const { INFOBIP_BASE_URL, INFOBIP_API_KEY } = process.env;

// GMail auth, still not fully sure

function loadCredentials() {
  const credPath = path.join(__dirname, 'credentials.json');
  const content = fs.readFileSync(credPath, 'utf8');
  return JSON.parse(content);
}

function saveToken(token) {
  fs.writeFileSync(TOKEN_PATH, JSON.stringify(token));
  console.log('Token stored to', TOKEN_PATH);
}

async function authorize() {
  const credentials = loadCredentials();
  const { client_secret, client_id, redirect_uris } = credentials.installed;
  const oAuth2Client = new google.auth.OAuth2(
    client_id,
    client_secret,
    redirect_uris[0]
  );

  //alternative if the token doesnt work
  if (fs.existsSync(TOKEN_PATH)) {
    const token = JSON.parse(fs.readFileSync(TOKEN_PATH, 'utf8'));
    oAuth2Client.setCredentials(token);
    return oAuth2Client;
  }

  const authUrl = oAuth2Client.generateAuthUrl({
    access_type: 'offline',
    scope: SCOPES,
  });
  console.log('Authorize this app by visiting this URL:\n', authUrl);

  const readline = require('readline');
  const rl = readline.createInterface({
    input: process.stdin,
    output: process.stdout,
  });

  const code = await new Promise((resolve) => {
    rl.question('Enter the code from that page here: ', (code) => {
      rl.close();
      resolve(code);
    });
  });

  const { tokens } = await oAuth2Client.getToken(code);
  oAuth2Client.setCredentials(tokens);
  saveToken(tokens);
  return oAuth2Client;
}

//Infobip People integr

function normalizePhone(phone) {
  if (!phone) return null;
  const cleaned = phone.toString().replace(/\D/g, '');
  if (cleaned.startsWith('00')) {
    return '+' + cleaned.slice(2);
  }
  if (!cleaned.startsWith('+') && !cleaned.startsWith('0')) {
    //DemoData.xlsx;

    return '+' + cleaned;
  }
  return '+' + cleaned.replace(/^0+/, '');
}

async function upsertPersonToInfobip(row) {
  // Major mod required { Name, Surname, Company, 'Phone number', email }
  //DemoData.xlsx;

  const phoneRaw = row['Phone number'];
  const phone = normalizePhone(phoneRaw);
  const email = row.email;

  if (!phone && !email) {
    console.log('Skipping row (no phone & no email):', row);
    return;
  }

  const externalId = email || phone;

  const payload = {
    externalId,
    firstName: row.Name || '',
    lastName: row.Surname || '',
    customAttributes: {
      Company: row.Company || '',
    },
    contactInformation: {},
  };

  if (email) {
    payload.contactInformation.email = [{ address: email }];
  }

  if (phone) {
    payload.contactInformation.phone = [{ number: phone }];
  }

  try {
    const resp = await axios({
      method: 'POST',
      url: `${INFOBIP_BASE_URL}/people/2/persons`,
      headers: {
        Authorization: INFOBIP_API_KEY,
        'Content-Type': 'application/json',
        Accept: 'application/json',
      },
      data: payload,
    });
    console.log(`Upserted person ${externalId} -> status ${resp.status}`);
  } catch (err) {
    console.error('Error sending to Infobip for', externalId);
    if (err.response) {
      console.error('Status:', err.response.status);
      console.error('Response:', JSON.stringify(err.response.data, null, 2));
    } else {
      console.error(err.message);
    }
  }
}

async function processExcelBuffer(buffer) {
  const workbook = XLSX.read(buffer, { type: 'buffer' });
  const sheetName = workbook.SheetNames[0];
  const sheet = workbook.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(sheet);

  console.log('Parsed rows:', rows.length);

  for (const row of rows) {
    await upsertPersonToInfobip(row);
  }
}

async function listUnreadWithAttachments(gmail) {
  const res = await gmail.users.messages.list({
    userId: 'me',
    q: 'is:unread has:attachment',
    maxResults: 20,
  });

  return res.data.messages || [];
}

async function getMessage(gmail, messageId) {
  const res = await gmail.users.messages.get({
    userId: 'me',
    id: messageId,
    format: 'full',
  });
  return res.data;
}

function findAttachments(payload, found = []) {
  if (!payload || !payload.parts) return found;

  for (const part of payload.parts) {
    if (
      part.filename &&
      part.filename.length > 0 &&
      part.body &&
      part.body.attachmentId
    ) {
      found.push({
        filename: part.filename,
        mimeType: part.mimeType,
        attachmentId: part.body.attachmentId,
      });
    }
    if (part.parts && part.parts.length > 0) {
      findAttachments(part, found);
    }
  }
  return found;
}

async function downloadAttachment(gmail, messageId, attachmentId) {
  const res = await gmail.users.messages.attachments.get({
    userId: 'me',
    messageId,
    id: attachmentId,
  });

  const data = res.data.data;
  const buffer = Buffer.from(data, 'base64');
  return buffer;
}

async function markMessageAsRead(gmail, messageId) {
  await gmail.users.messages.modify({
    userId: 'me',
    id: messageId,
    requestBody: {
      removeLabelIds: ['UNREAD'],
    },
  });
}

async function processUnreadEmails() {
  const auth = await authorize();
  const gmail = google.gmail({ version: 'v1', auth });

  const messages = await listUnreadWithAttachments(gmail);
  if (messages.length === 0) {
    console.log('No unread messages with attachments found.');
    return;
  }

  console.log(`Found ${messages.length} message(s) with attachments.`);

  for (const msg of messages) {
    try {
      const message = await getMessage(gmail, msg.id);
      const subjectHeader =
        (message.payload.headers || []).find((h) => h.name === 'Subject') || {};
      console.log(
        `Processing message: ${msg.id}, subject: ${subjectHeader.value}`
      );

      const attachments = findAttachments(message.payload);
      if (!attachments.length) {
        console.log('No attachments found on this message, skipping.');
        await markMessageAsRead(gmail, msg.id);
        continue;
      }

      let processedAny = false;

      for (const att of attachments) {
        const lowerName = att.filename.toLowerCase();
        if (lowerName.endsWith('.xlsx')) {
          console.log(`Downloading Excel attachment: ${att.filename}`);
          const buffer = await downloadAttachment(
            gmail,
            msg.id,
            att.attachmentId
          );
          await processExcelBuffer(buffer);
          processedAny = true;
        } else {
          console.log(`Skipping non-Excel attachment: ${att.filename}`);
        }
      }

      await markMessageAsRead(gmail, msg.id);
      console.log(
        `Message ${msg.id} processed${processedAny ? '' : ' (no Excel found)'}.`
      );
    } catch (err) {
      console.error('Error processing message', msg.id, err.message);
    }
  }
}

processUnreadEmails().catch((err) => {
  console.error('Fatal error:', err);
});
