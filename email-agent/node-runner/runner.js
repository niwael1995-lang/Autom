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

let cca = null;
if (!DRY_RUN) {
  const msalConfig = { auth: { clientId: CLIENT_ID, authority: `https://login.microsoftonline.com/${TENANT_ID}`, clientSecret: CLIENT_SECRET } };
  cca = new msal.ConfidentialClientApplication(msalConfig);
}

async function getToken() {
  if (DRY_RUN) return 'dry-token';
  const result = await cca.acquireTokenByClientCredential({ scopes: ['https://graph.microsoft.com/.default'] });
  return result.accessToken;
}

async function getGraphClient() {
  const token = await getToken();
  const client = Client.init({ authProvider: (done) => { done(null, token); } });
  return client;
}

function isJobApplicationMessage(msg) {
  const text = `${msg.subject || ''} ${msg.bodyPreview || ''}`.toLowerCase();
  return /apply|application|resume|cv|job/i.test(text) || msg.hasAttachments;
}

async function listInboxMessages(client, top = 20) {
  if (DRY_RUN) {
    return [
      { id: 'demo-1', subject: 'Application: Software Engineer', from: { emailAddress: { address: 'applicant@example.com', name: 'Jane Applicant' } }, bodyPreview: 'Please find my CV attached.', hasAttachments: true, received: '2025-09-29' },
      { id: 'demo-2', subject: 'Hello', from: { emailAddress: { address: 'someone@example.com', name: 'Bob' } }, bodyPreview: 'Just checking in.', hasAttachments: false, received: '2025-09-28' }
    ];
  }
  const res = await client.api('/me/mailFolders/inbox/messages').top(top).select('id,subject,from,bodyPreview,hasAttachments,receivedDateTime').get();
  return res.value.map(m => ({ id: m.id, subject: m.subject, from: m.from, bodyPreview: m.bodyPreview, hasAttachments: m.hasAttachments, received: m.receivedDateTime }));
}

async function listAttachments(client, messageId) {
  if (DRY_RUN) return [{ name: 'Demo-CV.pdf' }];
  const res = await client.api(`/me/messages/${messageId}/attachments`).get();
  return res.value || [];
}

async function listFormsInFolder(client, folderId) {
  if (!folderId) return [];
  const res = await client.api(`/me/drive/items/${folderId}/children`).get();
  return res.value || [];
}

async function pickForm(client) {
  if (FORMS_FOLDER_ID) {
    const files = await listFormsInFolder(client, FORMS_FOLDER_ID);
    if (files && files.length) {
      const pref = files.find(f => /application|job|candidate/i.test(f.name)) || files[0];
      const download = await client.api(`/me/drive/items/${pref.id}/content`).getStream();
      const tmpPath = path.join(__dirname, '..', 'forms', pref.name);
      await streamToFile(download, tmpPath);
      return tmpPath;
    }
  }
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

async function sendReplyWithAttachment(client, originalMessage, subject, body, attachmentPath) {
  if (DRY_RUN) {
    console.log('DRY_RUN: would send reply to', originalMessage.from.emailAddress.address, 'with', attachmentPath);
    return;
  }
  const data = fs.readFileSync(attachmentPath);
  const base64 = data.toString('base64');
  const attachment = { '@odata.type': '#microsoft.graph.fileAttachment', name: path.basename(attachmentPath), contentBytes: base64 };
  const message = { subject, body: { contentType: 'Text', content: body }, toRecipients: [ { emailAddress: { address: originalMessage.from.emailAddress.address } } ], attachments: [attachment] };
  await client.api('/me/sendMail').post({ message, saveToSentItems: true });
}

async function listRecentMessages() {
  const client = await getGraphClient();
  const messages = await listInboxMessages(client);
  return messages.filter(isJobApplicationMessage);
}

async function sendFormToMessage(messageId) {
  const client = await getGraphClient();
  // fetch message metadata
  let message;
  if (DRY_RUN) {
    message = { id: 'demo-1', subject: 'Application: Software Engineer', from: { emailAddress: { address: 'applicant@example.com', name: 'Jane Applicant' } }, bodyPreview: 'Please find my CV attached.', hasAttachments: true };
  } else {
    const res = await client.api(`/me/messages/${messageId}`).select('id,subject,from,bodyPreview,hasAttachments').get();
    message = res;
  }
  const formPath = await pickForm(client);
  const subject = `Re: ${message.subject || ''}`;
  const body = `Hi ${message.from.emailAddress.name.split(' ')[0] || ''},\n\nPlease complete the attached application form and return it to this email.\n\nBest regards,\nRecruiting Team`;
  await sendReplyWithAttachment(client, message, subject, body, formPath);
}

module.exports = { listRecentMessages, sendFormToMessage };
