"""
Python sample stub for an email agent that responds to job applications.
Replace Graph auth and client with your real implementation (MSAL + microsoftgraph-python SDK or direct requests).
"""
import os
from typing import Dict, Any


def get_inbox_emails(graph_client, filter: Dict[str, Any] = None):
    # Example: call /me/mailFolders/inbox/messages?$select=id,subject,from,bodyPreview,receivedDateTime
    res = graph_client.get('/me/mailFolders/inbox/messages', params={'$top': 10, '$select': 'id,subject,from,bodyPreview,receivedDateTime'})
    items = res.json().get('value', [])
    return [
        {
            'id': it['id'],
            'subject': it.get('subject'),
            'from': {'name': it['from']['emailAddress']['name'], 'email': it['from']['emailAddress']['address']},
            'bodyPreview': it.get('bodyPreview'),
            'receivedAt': it.get('receivedDateTime')
        }
        for it in items
    ]


def classify_intent(email: Dict[str, Any]):
    text = (email.get('subject', '') + ' ' + (email.get('bodyPreview') or '')).lower()
    if any(k in text for k in ('apply', 'application', 'resume', 'cv')):
        return {'intent': 'job_application', 'confidence': 0.9, 'entities': {}}
    return {'intent': 'other', 'confidence': 0.5, 'entities': {}}


def detect_attachment_types(message: Dict[str, Any]):
    attachments = message.get('attachments') or []
    types = set()
    for a in attachments:
        name = a.get('name', '').lower()
        if 'cv' in name or 'resume' in name:
            types.add('resume')
        if 'eid' in name or 'id' in name or 'identity' in name:
            types.add('eid')
        if 'visa' in name:
            types.add('visa')
        if 'passport' in name:
            types.add('passport')
    return list(types)


def list_forms_in_folder(graph_client, folder_id: str):
    # Call Graph: /me/drive/items/{folder_id}/children
    res = graph_client.get(f'/me/drive/items/{folder_id}/children')
    items = res.json().get('value', [])
    return [{'id': it['id'], 'name': it['name'], 'webUrl': it.get('webUrl')} for it in items]


def fetch_internal_data(graph_client, intent: str, entities: Dict[str, Any], config: Dict[str, Any] = None):
    # For job_application, try to find a form in the configured forms folder; otherwise fall back to the local template
    if intent != 'job_application':
        return {'success': False, 'data': None}
    config = config or {}
    folder_id = config.get('forms_folder_id') or os.environ.get('FORMS_FOLDER_ID')
    if not folder_id:
        return {'success': True, 'data': {'form_path': os.path.join(os.path.dirname(__file__), 'forms', 'Job_Application_Form.txt')}}
    try:
        files = list_forms_in_folder(graph_client, folder_id)
        preferred = next((f for f in files if 'application' in f['name'].lower() or 'job' in f['name'].lower()), files[0] if files else None)
        return {'success': True, 'data': {'form_drive_item': preferred} }
    except Exception as e:
        return {'success': False, 'error': str(e)}


def compose_reply(email: Dict[str, Any], intent: str, data: Dict[str, Any]):
    subject = f"Re: {email.get('subject')}"
    first_name = email.get('from', {}).get('name', '').split(' ')[0]
    body = f"Hi {first_name},\n\nThank you for your interest. Please complete the attached application form and return it to this email.\n\nBest regards,\nRecruiting Team"
    attachments = []
    if data and data.get('form_path'):
        attachments.append({'name': 'Job_Application_Form.txt', 'path': data['form_path']})
    return {'subject': subject, 'body': body, 'attachments': attachments}


def send_reply(graph_client, original_email_id: str, reply: Dict[str, Any]):
    # Placeholder: implement Microsoft Graph message reply and attachment upload
    return {'status': 'sent', 'message_id': 'demo-123'}


if __name__ == '__main__':
    print('This is a stub. Integrate with Microsoft Graph and run inside your environment.')
