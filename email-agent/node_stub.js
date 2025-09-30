/**
 * Node.js sample stub for an email agent that responds to job applications.
 * Note: This is a demonstration. Replace the Graph client and auth with your real implementation.
 */
const fs = require('fs');

// ...existing code...

// Suggested function hooks
async function get_inbox_emails(graphClient, filter) {
  // graphClient should be an authenticated Microsoft Graph client
  // Return a simplified shape: [{id, subject, from, bodyPreview, receivedDateTime}]
  const res = await graphClient.api('/me/mailFolders/inbox/messages')
    .top(10)
    .select('id,subject,from,bodyPreview,receivedDateTime')
    .get();
  return res.value.map(m => ({
    id: m.id,
    subject: m.subject,
    from: { name: m.from.emailAddress.name, email: m.from.emailAddress.address },
    bodyPreview: m.bodyPreview,
    receivedAt: m.receivedDateTime
  }));
}

function classify_intent(email) {
  // Very small heuristic classifier for demo purposes
  const text = (email.subject + ' ' + (email.bodyPreview || '')).toLowerCase();
  if (text.includes('apply') || text.includes('application') || text.includes('cv') || text.includes('resume')) {
    return { intent: 'job_application', confidence: 0.9, entities: {} };
  }
  return { intent: 'other', confidence: 0.5, entities: {} };
}

/**
 * Inspect message attachments to detect credential/document types
 */
function detect_attachment_types(message) {
  const attachmentNames = (message.attachments || []).map(a => a.name.toLowerCase());
  const types = new Set();
  for (const name of attachmentNames) {
    if (name.includes('cv') || name.includes('resume')) types.add('resume');
    if (name.includes('eid') || name.includes('id') || name.includes('identity')) types.add('eid');
    if (name.includes('visa')) types.add('visa');
    if (name.includes('passport')) types.add('passport');
  }
  return Array.from(types);
}

async function list_forms_in_folder(graphClient, folderId) {
  // List files in a OneDrive folder by driveItem id
  const res = await graphClient.api(`/me/drive/items/${folderId}/children`).get();
  return (res.value || []).map(f => ({ id: f.id, name: f.name, webUrl: f.webUrl }));
}

async function fetch_internal_data(graphClient, intent, entities, config = {}) {
  // If a forms folder is configured, list and pick the canonical job application form
  if (intent !== 'job_application') return { success: false, data: null };
  const folderId = config.forms_folder_id || process.env.FORMS_FOLDER_ID;
  if (!folderId) {
    // Fallback to local bundled form
    return { success: true, data: { formPath: './forms/Job_Application_Form.txt' } };
  }
  try {
    const files = await list_forms_in_folder(graphClient, folderId);
    // Prefer a file with 'application' or 'job' in name
    const preferred = files.find(f => /application|job|candidate/i.test(f.name)) || files[0];
    return { success: true, data: { formDriveItem: preferred } };
  } catch (err) {
    return { success: false, error: err.message };
  }
}

function compose_reply(email, intent, data) {
  const subject = `Re: ${email.subject}`;
  const firstName = email.from.name ? email.from.name.split(' ')[0] : '';
  const body = `Hi ${firstName},\n\nThank you for your interest. Please complete the attached application form and return it to this email.\n\nBest regards,\nRecruiting Team`;
  const attachments = [];
  if (data) {
    if (data.formPath) attachments.push({ name: 'Job_Application_Form.txt', path: data.formPath });
    if (data.formDriveItem) attachments.push({ name: data.formDriveItem.name, driveItemId: data.formDriveItem.id, webUrl: data.formDriveItem.webUrl });
  }
  return { subject, body, attachments };
}

async function send_reply(graphClient, originalEmail, reply) {
  // For demo: upload attachment to drive and send a reply with attachment id, or use message replies API
  // Placeholder: write the attachment locally and return a fake status
  for (const a of reply.attachments || []) {
    // ensure file exists
    if (!fs.existsSync(a.path)) continue;
  }
  return { status: 'sent', messageId: 'demo-123' };
}

module.exports = { get_inbox_emails, classify_intent, fetch_internal_data, compose_reply, send_reply };
