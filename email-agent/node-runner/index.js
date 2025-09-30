/*
  Demo runner: authenticate with MSAL (client credentials), list inbox messages,
  detect job application emails and attachments, fetch the application form from a configured OneDrive folder
  (falls back to local file), and send a reply attaching the local form.

  NOTE: To run this you'll need to register an app in Azure AD and grant Application permissions:
    - Mail.ReadWrite
    - Files.Read.All
    - Mail.Send

  Set environment variables as shown in .env.example or export them directly.
*/

const fs = require('fs');
const path = require('path');
const msal = require('@azure/msal-node');
const { Client } = require('@microsoft/microsoft-graph-client');
require('cross-fetch/polyfill');

require('dotenv').config();
const TENANT_ID = process.env.AZURE_TENANT_ID;
const CLIENT_ID = process.env.AZURE_CLIENT_ID;
const CLIENT_SECRET = process.env.AZURE_CLIENT_SECRET;
const FORMS_FOLDER_ID = process.env.FORMS_FOLDER_ID; // optional
const DRY_RUN = process.env.DRY_RUN === '1' || process.env.DRY_RUN === 'true';

if (!DRY_RUN && (!TENANT_ID || !CLIENT_ID || !CLIENT_SECRET)) {
  console.error('Set AZURE_TENANT_ID, AZURE_CLIENT_ID and AZURE_CLIENT_SECRET environment variables, or set DRY_RUN=true for local testing.');
  process.exit(1);
}

let cca = null;
if (!DRY_RUN) {
  const msalConfig = {
    auth: {
      clientId: CLIENT_ID,
      authority: `https://login.microsoftonline.com/${TENANT_ID}`,
      clientSecret: CLIENT_SECRET,
    }
  };
  cca = new msal.ConfidentialClientApplication(msalConfig);
}

async function getToken() {
  if (DRY_RUN) return 'dry-token';
  const result = await cca.acquireTokenByClientCredential({ scopes: ['https://graph.microsoft.com/.default'] });
  return result.accessToken;
}

async function getGraphClient() {
  const token = await getToken();
  const client = Client.init({
    authProvider: (done) => { done(null, token); }
  });
  return client;
}

async function listInboxMessages(client, top = 10) {
  if (DRY_RUN) {
    return [
      { id: 'demo-1', subject: 'Application: Software Engineer', from: { emailAddress: { address: 'applicant@example.com', name: 'Jane Applicant' } }, bodyPreview: 'Please find my CV attached.', hasAttachments: true },
      { id: 'demo-2', subject: 'Hello', from: { emailAddress: { address: 'someone@example.com', name: 'Bob' } }, bodyPreview: 'Just checking in.', hasAttachments: false }
    ];
  }
  const res = await client.api('/me/mailFolders/inbox/messages').top(top).select('id,subject,from,bodyPreview,hasAttachments').get();
  return res.value;
}

function isJobApplicationMessage(msg) {
  const text = `${msg.subject || ''} ${msg.bodyPreview || ''}`.toLowerCase();
  return /apply|application|resume|cv|job/i.test(text) || msg.hasAttachments;
}

function detectAttachmentTypesFromNames(names) {
  const types = new Set();
  for (const n of names) {
    const name = n.toLowerCase();
    if (name.includes('cv') || name.includes('resume')) types.add('resume');
    if (name.includes('eid') || /\b(id|identity)\b/.test(name)) types.add('eid');
    if (name.includes('visa')) types.add('visa');
    if (name.includes('passport')) types.add('passport');
  }
  return Array.from(types);
}

async function listAttachments(client, messageId) {
  if (DRY_RUN) {
    return [{ name: 'JaneApplicant-CV.pdf' }];
  }
  const res = await client.api(`/me/messages/${messageId}/attachments`).get();
  return res.value || [];
}

async function listFormsInFolder(client, folderId) {
  if (!folderId) return [];
  const res = await client.api(`/me/drive/items/${folderId}/children`).get();
  return res.value || [];
}

async function sendReplyWithAttachment(client, originalMessage, subject, body, attachmentPath) {
  if (DRY_RUN) {
    console.log('DRY_RUN: would send reply to', originalMessage.from.emailAddress.address, 'with', attachmentPath);
    return;
  }
  // Read local attachment and encode as base64 for message attachment
  const data = fs.readFileSync(attachmentPath);
  const base64 = data.toString('base64');
  const attachment = {
    '@odata.type': '#microsoft.graph.fileAttachment',
    name: path.basename(attachmentPath),
    contentBytes: base64
  };

  const message = {
    subject,
    body: { contentType: 'Text', content: body },
    toRecipients: [ { emailAddress: { address: originalMessage.from.emailAddress.address } } ],
    attachments: [attachment]
  };

  // Send using /me/sendMail
  await client.api('/me/sendMail').post({ message, saveToSentItems: true });
}

async function pickForm(client) {
  if (FORMS_FOLDER_ID) {
    const files = await listFormsInFolder(client, FORMS_FOLDER_ID);
    if (files && files.length) {
      const pref = files.find(f => /application|job|candidate/i.test(f.name)) || files[0];
      // Download pref to temporary local path
      const download = await client.api(`/me/drive/items/${pref.id}/content`).getStream();
      const tmpPath = path.join(__dirname, '..', 'forms', pref.name);
      await streamToFile(download, tmpPath);
      return tmpPath;
    }
  }
  // Fallback to bundled form
  return path.join(__dirname, '..', 'forms', 'Job_Application_Form.txt');
}

function streamToFile(stream, filePath) {
  return new Promise((resolve, reject) => {
    const write = fs.createWriteStream(filePath);
    stream.pipe(write);
    write.on('finish', resolve);
    write.on('error', reject);
  });
}

async function main() {
  const client = await getGraphClient();
  console.log('Authenticated to Microsoft Graph.');
  const messages = await listInboxMessages(client, 20);
  const formPath = await pickForm(client);
  console.log('Using form:', formPath);

  for (const msg of messages) {
    if (!isJobApplicationMessage(msg)) continue;
    console.log('Processing message:', msg.subject);
    let attachmentNames = [];
    if (msg.hasAttachments) {
      const atts = await listAttachments(client, msg.id);
      attachmentNames = atts.map(a => a.name || '');
    }
    const types = detectAttachmentTypesFromNames(attachmentNames);
    console.log('Attachment types:', types);

    // Compose reply
    const firstName = (msg.from && msg.from.emailAddress && msg.from.emailAddress.name) ? msg.from.emailAddress.name.split(' ')[0] : '';
    const subject = `Re: ${msg.subject || ''}`;
    const body = `Hi ${firstName},\n\nThank you for your interest. Please complete the attached application form and return it to this email.\n\nBest regards,\nRecruiting Team`;

    // Send reply attaching the form
    await sendReplyWithAttachment(client, msg, subject, body, formPath);
    console.log('Replied to:', msg.subject);
  }
}

main().catch(err => { console.error(err); process.exit(1); });
