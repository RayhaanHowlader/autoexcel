const { Client, LocalAuth } = require('whatsapp-web.js');
const qrcode = require('qrcode-terminal');
const ExcelJS = require('exceljs');
const fs = require('fs');
const path = require('path');

// Where the Excel file will be stored
const EXCEL_FILE = path.join(__dirname, 'whatsapp-messages.xlsx');

const client = new Client({
  authStrategy: new LocalAuth(),
  puppeteer: {
    headless: true,
    args: ['--no-sandbox', '--disable-setuid-sandbox'],
  },
});

// Show QR code in terminal
client.on('qr', (qr) => {
  console.log('\n📱 Scan this QR code with WhatsApp:');
  console.log('   1. Open WhatsApp on your phone');
  console.log('   2. Go to Settings > Linked Devices');
  console.log('   3. Tap "Link a Device"');
  console.log('   4. Scan the QR code below:\n');
  qrcode.generate(qr, { small: true });
});

client.on('authenticated', () => {
  console.log('✓ Authenticated successfully!');
});

client.on('auth_failure', (msg) => {
  console.error('✗ Authentication failed:', msg);
});

client.on('ready', () => {
  console.log('✓ Client is ready!');
  console.log(`✓ Excel file will be saved to: ${EXCEL_FILE}`);
  console.log('✓ Listening for messages...');
});

// Helper: append one row to Excel
async function logMessageToExcel({ timestamp, from, fromName, chatName, body, messageType, hasMedia }) {
  const workbook = new ExcelJS.Workbook();

  // If file exists, load it; otherwise create new workbook
  if (fs.existsSync(EXCEL_FILE)) {
    await workbook.xlsx.readFile(EXCEL_FILE);
  }

  let sheet = workbook.getWorksheet('Messages');
  if (!sheet) {
    sheet = workbook.addWorksheet('Messages');
    // Header row
    const headerRow = sheet.addRow(['Timestamp', 'From (number)', 'Sender name', 'Chat name', 'Message Type', 'Has Media', 'Message']);
    
    // Style the header row
    headerRow.font = { bold: true, color: { argb: 'FFFFFFFF' } };
    headerRow.fill = {
      type: 'pattern',
      pattern: 'solid',
      fgColor: { argb: 'FF4472C4' }
    };
    headerRow.alignment = { vertical: 'middle', horizontal: 'center' };
    
    // Set column widths
    sheet.getColumn(1).width = 25; // Timestamp
    sheet.getColumn(2).width = 20; // From
    sheet.getColumn(3).width = 20; // Sender name
    sheet.getColumn(4).width = 25; // Chat name
    sheet.getColumn(5).width = 15; // Message Type
    sheet.getColumn(6).width = 12; // Has Media
    sheet.getColumn(7).width = 50; // Message
  }

  sheet.addRow([timestamp, from, fromName, chatName, messageType, hasMedia ? 'Yes' : 'No', body || '(No text content)']);

  await workbook.xlsx.writeFile(EXCEL_FILE);
  console.log('✓ Logged message to Excel');
}

// Auto-read + log each incoming message
client.on('message', async (message) => {
  try {
    // Skip if message is from status (broadcast)
    if (message.from === 'status@broadcast') {
      return;
    }

    // Get chat info (more reliable)
    let chat;
    try {
      chat = await message.getChat();
    } catch (chatErr) {
      console.error('✗ Error getting chat:', chatErr.message);
      return;
    }

    // 1) Auto-read (mark as seen)
    try {
      await chat.sendSeen();
    } catch (seenErr) {
      // Continue even if sendSeen fails
      console.warn('⚠ Could not mark as seen:', seenErr.message);
    }

    // 2) Build data for Excel
    const timestamp = new Date().toISOString();
    const from = message.from; // e.g. "911234567890@c.us"
    
    // Try to get contact info with fallback
    let fromName = 'Unknown';
    try {
      const contact = await message.getContact();
      fromName = contact.pushname || contact.name || contact.number || from.split('@')[0] || 'Unknown';
    } catch (contactErr) {
      // Fallback: extract number from message.from
      const numberMatch = from.match(/(\d+)@/);
      fromName = numberMatch ? numberMatch[1] : from.split('@')[0] || 'Unknown';
    }
    
    const chatName = chat.name || from;

    // Determine message type
    const hasMedia = message.hasMedia;
    let messageType = 'Text';
    let body = message.body || '';

    if (hasMedia) {
      if (message.type === 'image') messageType = 'Image';
      else if (message.type === 'video') messageType = 'Video';
      else if (message.type === 'audio') messageType = 'Audio';
      else if (message.type === 'document') messageType = 'Document';
      else if (message.type === 'sticker') messageType = 'Sticker';
      else messageType = 'Media';
      
      // Add media caption if available
      if (message.caption) {
        body = `[${messageType}] ${message.caption}`;
      } else {
        body = `[${messageType}] (No caption)`;
      }
    }

    // 3) Save to Excel
    await logMessageToExcel({
      timestamp,
      from,
      fromName,
      chatName,
      body,
      messageType,
      hasMedia,
    });

    console.log(
      `✓ Auto-read + logged: [${fromName}] in [${chatName}] -> ${body.substring(0, 50)}${body.length > 50 ? '...' : ''}`
    );
  } catch (err) {
    console.error('✗ Error handling message:', err.message);
  }
});

client.initialize();
