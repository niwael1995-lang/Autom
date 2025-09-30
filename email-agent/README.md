# Email Agent - Job Application Responder

This small package provides:
- A JSON system prompt for an AI email agent that detects job applications and replies with application forms.
- Sample Node.js and Python stubs showing how to integrate Microsoft Graph mailbox reading and sending with the suggested function hooks.
- A simple job application form template you can attach to replies.

Files:
- `system_prompt.json` - the system prompt for orchestration.
- `node_stub.js` - Node.js example wiring Graph calls to hooks.
- `python_stub.py` - Python example wiring Graph calls to hooks.
- `forms/Job_Application_Form.txt` - a plain-text example form template (for demo).

This is a minimal example to bootstrap an integration. Update Graph auth, permissions, and attachment storage to fit your infra.

Configuration for forms storage
- The orchestration config (`orchestration_config.json`) supports a `forms_source` entry. Set `forms_source.type` to `onedrive_folder` and provide either `folder_id` (recommended) or `path`.
- You can also set an environment variable `FORMS_FOLDER_ID` with the OneDrive folder id of your recruiting forms.

Attachment detection
- The agent detects attachments with names matching common document types (cv, resume, eid, visa, passport). If such attachments are present the agent will still reply with the official application form pulled from the configured forms folder (or the local fallback template).

Security and permissions
- The stubs assume the Graph client has permission to read Drive items and send mail on behalf of the account. Ensure least-privilege scopes are used and that attachments are handled per company policy.

Runnable Node example
1. Change directory:

```bash
cd email-agent/node-runner
```

2. Install dependencies:

```bash
npm install
```

3. Set environment variables (use `node-runner/.env.example` as a template). The app requires an Azure AD app with application permissions: `Mail.ReadWrite`, `Mail.Send`, `Files.Read.All`.

4. Run the runner:

```bash
npm start
```

The runner will authenticate using client credentials, list recent inbox messages, detect job-application messages (and attachment types), pick a form from the configured OneDrive folder (or fallback to the local template), and reply with the form attached.


