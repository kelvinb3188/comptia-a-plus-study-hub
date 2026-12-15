const SPREADSHEET_ID = PropertiesService.getScriptProperties().getProperty('USERS_SHEET_ID') || '';
const USERS_SHEET_NAME = 'Users';

function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('CompTIA A+ Study Hub')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

function getUsersSheet_() {
  const ss = SPREADSHEET_ID
    ? SpreadsheetApp.openById(SPREADSHEET_ID)
    : SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    throw new Error('No Google Sheet found. Bind this script to a Sheet or set USERS_SHEET_ID in Script Properties.');
  }

  let sheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(USERS_SHEET_NAME);
    sheet.appendRow([
      'FirstName',
      'LastName',
      'UsernameOrEmail',
      'PasswordHash',
      'LastScore',
      'LastTotal',
      'LastPercentage',
      'UpdatedAt'
    ]);
  }
  return sheet;
}

function hashPassword_(password, salt) {
  const raw = `${salt}:${password}`;
  const digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, raw, Utilities.Charset.UTF_8);
  const hex = digest
    .map(b => {
      const v = b < 0 ? b + 256 : b;
      return ('0' + v.toString(16)).slice(-2);
    })
    .join('');
  return `${salt}$${hex}`;
}

function isStrongPassword_(password) {
  return typeof password === 'string' &&
    password.length >= 12 &&
    /[A-Z]/.test(password) &&
    /[a-z]/.test(password) &&
    /[0-9]/.test(password) &&
    /[^A-Za-z0-9]/.test(password);
}

function registerUser(firstName, lastName, usernameOrEmail, password) {
  try {
    const cleanFirst = String(firstName || '').trim();
    const cleanLast = String(lastName || '').trim();
    const cleanUser = String(usernameOrEmail || '').trim();
    const rawPass = String(password || '');

    if (!cleanFirst || !cleanLast || cleanUser.length < 3) {
      return { success: false, message: 'First name, last name, and username/email (3+ chars) are required.' };
    }
    if (!isStrongPassword_(rawPass)) {
      return {
        success: false,
        message: 'Password must be at least 12 characters and include uppercase, lowercase, a number, and a special character.'
      };
    }

    const sheet = getUsersSheet_();
    const values = sheet.getDataRange().getValues();
    const targetLower = cleanUser.toLowerCase();

    for (let i = 1; i < values.length; i++) {
      const existingUser = String(values[i][2] || '').trim().toLowerCase();
      if (existingUser === targetLower) {
        return { success: false, message: 'That Username/Email Address is already registered.' };
      }
    }

    const salt = Utilities.getUuid().replace(/-/g, '');
    const passwordHash = hashPassword_(rawPass, salt);
    const now = new Date().toISOString();

    sheet.appendRow([cleanFirst, cleanLast, cleanUser, passwordHash, 0, 60, '0%', now]);

    return {
      success: true,
      username: cleanUser,
      firstName: cleanFirst,
      lastName: cleanLast
    };
  } catch (err) {
    return { success: false, message: err && err.message ? err.message : String(err) };
  }
}

function authenticateUser(usernameOrEmail, password) {
  try {
    const cleanUser = String(usernameOrEmail || '').trim().toLowerCase();
    const rawPass = String(password || '');

    if (!cleanUser || !rawPass) {
      return { success: false, message: 'Please enter both Username/Email Address and Password.' };
    }

    const sheet = getUsersSheet_();
    const values = sheet.getDataRange().getValues();

    for (let i = 1; i < values.length; i++) {
      const rowUser = String(values[i][2] || '').trim();
      if (rowUser.toLowerCase() === cleanUser) {
        const stored = String(values[i][3] || '');
        const parts = stored.split('$');
        if (parts.length === 2) {
          const computed = hashPassword_(rawPass, parts[0]);
          if (computed === stored) {
            return {
              success: true,
              username: rowUser,
              firstName: String(values[i][0] || '').trim(),
              lastName: String(values[i][1] || '').trim()
            };
          }
        }
        return { success: false, message: 'Invalid Username/Email Address or Password.' };
      }
    }

    return { success: false, message: 'Account not found. Please create an account first.' };
  } catch (err) {
    return { success: false, message: err && err.message ? err.message : String(err) };
  }
}

function updateUserScore(username, score, total) {
  try {
    const cleanUser = String(username || '').trim().toLowerCase();
    if (!cleanUser) return { success: false };

    const sheet = getUsersSheet_();
    const values = sheet.getDataRange().getValues();
    const numScore = Number(score) || 0;
    const numTotal = Number(total) || 60;
    const pct = numTotal > 0 ? `${Math.round((numScore / numTotal) * 100)}%` : '0%';
    const now = new Date().toISOString();

    for (let i = 1; i < values.length; i++) {
      if (String(values[i][2] || '').trim().toLowerCase() === cleanUser) {
        sheet.getRange(i + 1, 5, 1, 4).setValues([[numScore, numTotal, pct, now]]);
        return { success: true };
      }
    }
    return { success: false };
  } catch (err) {
    return { success: false, message: err && err.message ? err.message : String(err) };
  }
}

function getExamQuestions(examType) {
  const isCore2 = examType === 'core2';
  const examLabel = isCore2 ? 'Core 2 (220-1202)' : 'Core 1 (220-1201)';
  const domains = isCore2
    ? [
        'Operating Systems',
        'Security',
        'Software Troubleshooting',
        'Operational Procedures'
      ]
    : [
        'Mobile Devices',
        'Networking',
        'Hardware',
        'Virtualization and Cloud Computing',
        'Hardware and Network Troubleshooting'
      ];

  const baseBank = isCore2
    ? [
        {
          domain: 'Security',
          question: 'Which disk encryption feature can be used on removable USB flash drives in supported Windows editions?',
          options: ['BitLocker To Go', 'EFSI', 'EAP-TLS', 'SMB Signing'],
          answerIndex: 0,
          explanation: 'BitLocker To Go extends BitLocker drive encryption to removable storage drives such as USB flash drives.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 2 Security & Windows Storage'
        },
        {
          domain: 'Operating Systems',
          question: 'Which command-line utility in Windows copies files and directory trees with retry and mirror options?',
          options: ['robocopy', 'chkdsk', 'nslookup', 'traceroute'],
          answerIndex: 0,
          explanation: 'robocopy (Robust File Copy) is built into Windows for reliable file and folder copying and synchronization.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 2 Windows Command Line'
        },
        {
          domain: 'Operational Procedures',
          question: 'Which change-management body evaluates proposed changes for technical impact, scheduling, and rollback plans?',
          options: ['Change Advisory Board (CAB)', 'Certificate Authority (CA)', 'Demilitarized Zone (DMZ)', 'Access Control List (ACL)'],
          answerIndex: 0,
          explanation: 'A Change Advisory Board (CAB) reviews change requests to assess risk, dependencies, and business impact before implementation.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 2 Change Management'
        },
        {
          domain: 'Software Troubleshooting',
          question: 'After a suspected rootkit infection is discovered on a workstation, what is the most reliable remediation step?',
          options: [
            'Back up user data and reinstall the operating system from trusted media',
            'Clear browser cookies and restart Explorer.exe',
            'Disable Windows Defender real-time protection',
            'Flush the local DNS resolver cache'
          ],
          answerIndex: 0,
          explanation: 'Rootkits embed deeply into system and kernel components, so wiping and reinstalling from known-clean media is the standard recovery path.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 2 Malware & Incident Response'
        }
      ]
    : [
        {
          domain: 'Networking',
          question: 'Which TCP/IP port is traditionally used by unencrypted SMTP email transfer between mail servers?',
          options: ['Port 25', 'Port 53', 'Port 67', 'Port 443'],
          answerIndex: 0,
          explanation: 'Simple Mail Transfer Protocol (SMTP) uses TCP port 25 by default.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 1 TCP/IP & Ports'
        },
        {
          domain: 'Hardware',
          question: 'What is the maximum power delivery per port provided by IEEE 802.3at (PoE+)?',
          options: ['30 W', '15.4 W', '60 W', '90 W'],
          answerIndex: 0,
          explanation: 'IEEE 802.3at (PoE+) supplies up to 30 W of DC power at the PSE (with ~25.5 W available at a powered device).',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 1 Power over Ethernet'
        },
        {
          domain: 'Hardware and Network Troubleshooting',
          question: 'A Windows host receives a 169.254.x.x IP address after booting. What most likely occurred?',
          options: [
            'The client could not reach or obtain a lease from a DHCP server (APIPA)',
            'A static IPv6 address conflicted with the default gateway',
            'The NIC was bound to the loopback interface',
            'Port 80 was blocked on the local switch'
          ],
          answerIndex: 0,
          explanation: '169.254.0.0/16 is APIPA (Automatic Private IP Addressing), assigned when DHCP lease acquisition fails.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 1 IP Addressing & Troubleshooting'
        },
        {
          domain: 'Mobile Devices',
          question: 'A smartphone screen displays the image clearly, but taps are not registered anywhere on the glass. Which component most likely needs replacement?',
          options: ['Digitizer', 'Backlight inverter', 'SIM tray', 'NFC antenna'],
          answerIndex: 0,
          explanation: 'The digitizer senses touch input; when display output works but touch does not, the touch layer/digitizer is suspect.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 1 Mobile Device Hardware'
        }
      ];

  const result = [];
  for (let i = 0; i < 60; i++) {
    const template = baseBank[i % baseBank.length];
    const domain = domains[i % domains.length];
    result.push({
      number: i + 1,
      domain: `${examLabel} • ${domain}`,
      question: `${template.question} (Set ${i + 1})`,
      options: template.options.slice(),
      answerIndex: template.answerIndex,
      explanation: template.explanation,
      bookRef: template.bookRef
    });
  }
  return result;
}
