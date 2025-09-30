let messages = [];
const messageList = document.getElementById('messageList');
const messageTpl = document.getElementById('messageItemTpl');
const previewHeader = document.getElementById('previewHeader');
const previewBody = document.getElementById('previewBody');
const details = document.getElementById('details');
const detected = document.getElementById('detected');
const unreadCount = document.getElementById('unreadCount');

function renderList() {
  messageList.innerHTML = '';
  messages.forEach(m => {
    const node = messageTpl.content.cloneNode(true);
    const li = node.querySelector('li');
    li.dataset.id = m.id;
    node.querySelector('.mi-from').textContent = (m.from && m.from.emailAddress && m.from.emailAddress.name) ? m.from.emailAddress.name : (m.from && m.from.name) || 'Unknown';
    node.querySelector('.mi-subject').textContent = m.subject || 'No subject';
    node.querySelector('.mi-time').textContent = m.received || '';
    li.addEventListener('click', () => selectMessage(m.id));
    messageList.appendChild(node);
  });
  unreadCount.textContent = messages.length;
}

function selectMessage(id) {
  const m = messages.find(x => x.id === id);
  if (!m) return;
  previewHeader.textContent = `${m.subject} — ${m.from.name}`;
  previewBody.textContent = m.preview;
  details.innerHTML = `<strong>From:</strong> ${m.from.name} <br><strong>Email:</strong> ${m.from.email}`;
  detected.innerHTML = '';
  (m.attachments || []).forEach(a => {
    const li = document.createElement('li'); li.textContent = a; detected.appendChild(li);
  });
  window.currentMessage = m;
}


document.getElementById('sendFormBtn').addEventListener('click', async () => {
  const m = window.currentMessage;
  if (!m) return showToast('Select a message first');
  showToast('Sending form...');
  try {
    const res = await fetch('/api/send-form', { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ messageId: m.id }) });
    const j = await res.json();
    if (j.ok) showToast('Form sent'); else showToast('Failed: ' + (j.error || 'unknown'));
  } catch (err) { showToast('Error: ' + err.message); }
});

document.getElementById('replyBtn').addEventListener('click', () => {
  const m = window.currentMessage;
  if (!m) return showToast('Select a message first');
  showToast(`Reply opened to ${m.from.emailAddress ? m.from.emailAddress.address : (m.from && m.from.email)}`);
});

async function loadMessages() {
  try {
    const res = await fetch('/api/messages');
    const j = await res.json();
    if (j.ok) { messages = j.messages; renderList(); } else showToast('Failed to load messages');
  } catch (err) { showToast('Error fetching messages: ' + err.message); }
}

loadMessages();

function showToast(msg){
  const t = document.getElementById('toast');
  t.textContent = msg; t.style.display = 'block';
  setTimeout(()=> t.style.display='none', 2500);
}

// initial render (empty until API responds)
renderList();

