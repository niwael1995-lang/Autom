const express = require('express');
const path = require('path');
const cors = require('cors');
require('dotenv').config();

const { listRecentMessages, sendFormToMessage } = require('./runner');

const app = express();
app.use(cors());
app.use(express.json());

// Serve UI static files
app.use('/', require('serve-static')(path.join(__dirname, '..', 'ui')));

// Serve repository root troj.png at the root path so UI can load the background image
app.get('/troj.png', (req, res) => {
  res.sendFile(path.join(__dirname, '..', '..', 'troj.png'));
});

// API: list messages
app.get('/api/messages', async (req, res) => {
  try {
    const messages = await listRecentMessages();
    res.json({ ok: true, messages });
  } catch (err) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

// API: send form
app.post('/api/send-form', async (req, res) => {
  const { messageId } = req.body;
  if (!messageId) return res.status(400).json({ ok: false, error: 'messageId required' });
  try {
    await sendFormToMessage(messageId);
    res.json({ ok: true });
  } catch (err) {
    res.status(500).json({ ok: false, error: err.message });
  }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => console.log(`Server listening on http://localhost:${PORT}`));
