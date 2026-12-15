const SPREADSHEET_ID = '113mVrCiweHM4UxYAiIxO0H4GUf74gAD-Nr36DOo2LwY';
const USERS_SHEET_NAME = 'Users';
const SCORES_SHEET_NAME = 'Exam_Scores';
const MAX_SCORES_PER_PROFILE = 5;
const AUTH_SEARCH_TIMEOUT_MS = 2500;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('CompTIA A+ Study Hub')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function getSpreadsheet_() {
  return SpreadsheetApp.openById(SPREADSHEET_ID);
}

function getUsersSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(USERS_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(USERS_SHEET_NAME);
    sheet.appendRow([
      'First Name',
      'Last Name',
      'Username/Email Address',
      'Password',
      'Score',
      'Score Date'
    ]);
    sheet.getRange(1, 1, 1, 6).setFontWeight('bold');
  } else {
    const headerA1 = String(sheet.getRange('A1').getValue() || '').trim();
    if (!headerA1) {
      sheet.getRange('A1').setValue('First Name').setFontWeight('bold');
    }
  }
  return sheet;
}

function getScoresSheet_() {
  const ss = getSpreadsheet_();
  let sheet = ss.getSheetByName(SCORES_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SCORES_SHEET_NAME);
    sheet.appendRow([
      'Timestamp',
      'Username',
      'Exam_Type',
      'Score',
      'Percentage',
      'Missed_Count'
    ]);
    sheet.getRange(1, 1, 1, 6).setFontWeight('bold');
  }
  return sheet;
}

function hashPassword_(password, salt) {
  const raw = `${salt}:${password}`;
  const digest = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    raw,
    Utilities.Charset.UTF_8
  );
  const hex = digest
    .map(function (b) {
      const v = b < 0 ? b + 256 : b;
      return ('0' + v.toString(16)).slice(-2);
    })
    .join('');
  return `${salt}:${hex}`;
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
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    const cleanFirst = String(firstName || '').trim();
    const cleanLast = String(lastName || '').trim();
    const cleanUser = String(usernameOrEmail || '').trim();
    const rawPass = String(password || '');

    if (!cleanFirst || !cleanLast || cleanUser.length < 3) {
      return {
        success: false,
        message: 'First Name, Last Name, and Username/Email Address (3+ characters) are required.'
      };
    }

    if (!isStrongPassword_(rawPass)) {
      return {
        success: false,
        message: 'Password must be at least 12 characters and include uppercase, lowercase, a number, and a special character.'
      };
    }

    const sheet = getUsersSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow >= 2) {
      const existingRows = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
      const targetLower = cleanUser.toLowerCase();
      for (let i = 0; i < existingRows.length; i++) {
        const existingUser = String(existingRows[i][2] || '').trim().toLowerCase();
        if (existingUser === targetLower) {
          return {
            success: false,
            message: 'That Username/Email Address is already registered. Switch to Log In to access your account.'
          };
        }
      }
    }

    const salt = 'salt_' + Utilities.getUuid().replace(/-/g, '').slice(0, 12);
    const storedPassword = hashPassword_(rawPass, salt);

    sheet.appendRow([
      cleanFirst,
      cleanLast,
      cleanUser,
      storedPassword,
      '',
      ''
    ]);
    SpreadsheetApp.flush();

    return {
      success: true,
      username: cleanUser,
      firstName: cleanFirst,
      lastName: cleanLast
    };
  } catch (err) {
    return {
      success: false,
      message: err && err.message ? err.message : String(err)
    };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Stops immediately and returns "account not found" if username/password is missing,
 * no matching account/credential is found, or the lookup exceeds the search timeout.
 */
function authenticateUser(usernameOrEmail, password) {
  const startedAt = Date.now();
  const notFoundResponse = {
    success: false,
    message: 'account not found'
  };

  try {
    const cleanUser = String(usernameOrEmail || '').trim().toLowerCase();
    const rawPass = String(password || '');

    if (!cleanUser || !rawPass) {
      return notFoundResponse;
    }

    if (Date.now() - startedAt > AUTH_SEARCH_TIMEOUT_MS) {
      return notFoundResponse;
    }

    const sheet = getUsersSheet_();
    const lastRow = sheet.getLastRow();
    if (lastRow < 2) {
      return notFoundResponse;
    }

    const rows = sheet.getRange(2, 1, lastRow - 1, 6).getValues();
    for (let i = 0; i < rows.length; i++) {
      if (Date.now() - startedAt > AUTH_SEARCH_TIMEOUT_MS) {
        return notFoundResponse;
      }

      const rowUser = String(rows[i][2] || '').trim();
      if (rowUser.toLowerCase() === cleanUser) {
        const stored = String(rows[i][3] || '').trim();
        const sep = stored.indexOf(':') !== -1 ? ':' : '$';
        const parts = stored.split(sep);

        if (parts.length !== 2) {
          return notFoundResponse;
        }

        const digest = Utilities.computeDigest(
          Utilities.DigestAlgorithm.SHA_256,
          `${parts[0]}:${rawPass}`,
          Utilities.Charset.UTF_8
        );
        const hex = digest
          .map(function (b) {
            const v = b < 0 ? b + 256 : b;
            return ('0' + v.toString(16)).slice(-2);
          })
          .join('');

        if (`${parts[0]}${sep}${hex}` === stored) {
          return {
            success: true,
            username: rowUser,
            firstName: String(rows[i][0] || '').trim(),
            lastName: String(rows[i][1] || '').trim(),
            lastScore: rows[i][4] || ''
          };
        }

        return notFoundResponse;
      }
    }

    return notFoundResponse;
  } catch (err) {
    return notFoundResponse;
  }
}

function parsePctNumber_(pctStr) {
  const cleaned = String(pctStr || '').replace('%', '').trim();
  const num = parseFloat(cleaned);
  return isNaN(num) ? -1 : num;
}

/**
 * Records a completed exam attempt, keeps ONLY the top 5 best scores per profile
 * in "Exam_Scores", and updates the "Users" profile with the top 5 scores summary.
 */
function updateUserScore(username, examType, score, total, missedCount) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);

    const cleanUser = String(username || '').trim();
    if (!cleanUser) return { success: false };

    const targetLower = cleanUser.toLowerCase();
    const numScore = Number(score) || 0;
    const numTotal = Number(total) || 60;
    const numMissed = Number(missedCount) || 0;
    const pctNum = numTotal > 0 ? Number(((numScore / numTotal) * 100).toFixed(1)) : 0;
    const pctValue = pctNum.toFixed(1) + '%';
    const dateOnly = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const fullTimestamp = new Date().toISOString();
    const examLabel = examType === 'core2' ? 'Core 2 (220-1202)' : 'Core 1 (220-1201)';

    const scoresSheet = getScoresSheet_();
    scoresSheet.appendRow([
      fullTimestamp,
      cleanUser,
      examLabel,
      `${numScore}/${numTotal}`,
      pctValue,
      numMissed
    ]);

    const scoreLastRow = scoresSheet.getLastRow();
    let userTopScores = [];

    if (scoreLastRow >= 2) {
      const allScoreRows = scoresSheet.getRange(2, 1, scoreLastRow - 1, 6).getValues();
      const otherUsersRows = [];
      const currentUserRows = [];

      for (let i = 0; i < allScoreRows.length; i++) {
        const rowUser = String(allScoreRows[i][1] || '').trim().toLowerCase();
        if (rowUser === targetLower) {
          currentUserRows.push(allScoreRows[i]);
        } else {
          otherUsersRows.push(allScoreRows[i]);
        }
      }

      currentUserRows.sort(function (a, b) {
        const pctDiff = parsePctNumber_(b[4]) - parsePctNumber_(a[4]);
        if (pctDiff !== 0) return pctDiff;
        return String(b[0] || '').localeCompare(String(a[0] || ''));
      });

      userTopScores = currentUserRows.slice(0, MAX_SCORES_PER_PROFILE);
      const mergedRows = otherUsersRows.concat(userTopScores);

      if (scoreLastRow - 1 > 0) {
        scoresSheet.getRange(2, 1, scoreLastRow - 1, 6).clearContent();
      }
      if (mergedRows.length > 0) {
        scoresSheet.getRange(2, 1, mergedRows.length, 6).setValues(mergedRows);
      }
    }

    const usersSheet = getUsersSheet_();
    const userLastRow = usersSheet.getLastRow();
    if (userLastRow >= 2) {
      const userRows = usersSheet.getRange(2, 1, userLastRow - 1, 6).getValues();
      for (let i = 0; i < userRows.length; i++) {
        if (String(userRows[i][2] || '').trim().toLowerCase() === targetLower) {
          const topSummary = userTopScores
            .map(function (r) {
              return `${r[4]} (${r[3]})`;
            })
            .join(' | ');
          usersSheet.getRange(i + 2, 5, 1, 2).setValues([[topSummary || pctValue, dateOnly]]);
          break;
        }
      }
    }

    SpreadsheetApp.flush();
    return {
      success: true,
      topScores: userTopScores.map(function (r) {
        return {
          timestamp: String(r[0] || ''),
          examType: String(r[2] || ''),
          score: String(r[3] || ''),
          percentage: String(r[4] || ''),
          missedCount: Number(r[5] || 0)
        };
      })
    };
  } catch (err) {
    return {
      success: false,
      message: err && err.message ? err.message : String(err)
    };
  } finally {
    lock.releaseLock();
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
          question: 'Which Windows encryption feature protects removable USB flash drives?',
          options: ['BitLocker To Go', 'EFS', 'EAP-TLS', 'SMB Signing'],
          answerIndex: 0,
          explanation: 'BitLocker To Go extends BitLocker drive encryption to removable storage drives such as USB flash drives.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 2 Security & Storage'
        },
        {
          domain: 'Operating Systems',
          question: 'Which Windows command-line utility copies files and directory trees with retry and mirror options?',
          options: ['robocopy', 'chkdsk', 'nslookup', 'tracert'],
          answerIndex: 0,
          explanation: 'robocopy (Robust File Copy) copies directories and files with resilient retry and mirroring flags.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 2 Windows Command Line'
        },
        {
          domain: 'Operational Procedures',
          question: 'Which body evaluates proposed IT changes for technical risk, scheduling, and rollback plans?',
          options: ['Change Advisory Board (CAB)', 'Certificate Authority (CA)', 'Demilitarized Zone (DMZ)', 'Access Control List (ACL)'],
          answerIndex: 0,
          explanation: 'A Change Advisory Board (CAB) reviews change requests for impact, dependencies, and rollback readiness.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 2 Operational Procedures'
        },
        {
          domain: 'Software Troubleshooting',
          question: 'After confirming a rootkit infection on a workstation, what is the most reliable remediation step?',
          options: [
            'Back up user data and reinstall the OS from trusted installation media',
            'Clear browser cookies and restart Explorer.exe',
            'Disable Windows Defender real-time scanning',
            'Flush the local DNS resolver cache'
          ],
          answerIndex: 0,
          explanation: 'Rootkits embed deeply in kernel and system files, so wiping and reinstalling from clean media is required.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 2 Malware Remediation'
        },
        {
          domain: 'Security',
          question: 'Which wireless security protocol pairs AES encryption with CCMP for strong Wi-Fi protection?',
          options: ['WPA2-AES', 'WEP-64', 'TKIP-RC4', 'Telnet'],
          answerIndex: 0,
          explanation: 'WPA2 uses AES with CCMP, replacing older RC4/TKIP ciphers.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 2 Wireless Security'
        },
        {
          domain: 'Operating Systems',
          question: 'Which file system supports files larger than 4 GB and works natively across both Windows and macOS without third-party drivers?',
          options: ['exFAT', 'FAT32', 'ext4', 'APFS'],
          answerIndex: 0,
          explanation: 'exFAT removes the 4 GB file size limit of FAT32 while remaining natively readable and writable on Windows and macOS.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 2 File Systems'
        }
      ]
    : [
        {
          domain: 'Networking',
          question: 'Which TCP/IP port is used by default for unencrypted SMTP mail server-to-server transfer?',
          options: ['Port 25', 'Port 53', 'Port 67', 'Port 443'],
          answerIndex: 0,
          explanation: 'Simple Mail Transfer Protocol (SMTP) uses TCP port 25 by default.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 1 TCP/IP Ports'
        },
        {
          domain: 'Hardware',
          question: 'What is the maximum power delivery per port provided by IEEE 802.3at (PoE+)?',
          options: ['30 W', '15.4 W', '60 W', '90 W'],
          answerIndex: 0,
          explanation: 'IEEE 802.3at (PoE+) supplies up to 30 W of DC power at the switch port.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 1 Power over Ethernet'
        },
        {
          domain: 'Hardware and Network Troubleshooting',
          question: 'A Windows client boots up and receives a 169.254.254.1 IP address. What most likely happened?',
          options: [
            'The client failed to obtain an IP lease from a DHCP server (APIPA)',
            'A static IPv6 address conflicted with the default gateway',
            'The NIC was bound to the loopback address',
            'Port 80 was blocked on the local switch'
          ],
          answerIndex: 0,
          explanation: '169.254.0.0/16 is APIPA, automatically assigned when a DHCP server cannot be reached.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 1 IP Addressing'
        },
        {
          domain: 'Mobile Devices',
          question: 'A smartphone displays video properly, but touch input does not respond anywhere on the glass. Which part needs replacement?',
          options: ['Digitizer', 'Backlight inverter', 'SIM tray', 'NFC coil'],
          answerIndex: 0,
          explanation: 'The digitizer registers touch input; when the display image works without touch response, the digitizer has failed.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 1 Mobile Hardware'
        },
        {
          domain: 'Hardware',
          question: 'A laser printer produces a consistent vertical blank/faded streak down the left side of every page. Which component is most likely worn?',
          options: ['Imaging drum', 'Duplexer roller', 'USB cable', 'Pickup pad'],
          answerIndex: 0,
          explanation: 'A scratch or worn photosensitive coating on the imaging drum causes recurring vertical voids or streaks along the page.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 1 Printers'
        },
        {
          domain: 'Networking',
          question: 'Which remote access protocol transmits credentials and commands in plaintext and should be replaced by SSH?',
          options: ['Telnet', 'HTTPS', 'SFTP', 'LDAPS'],
          answerIndex: 0,
          explanation: 'Telnet (TCP port 23) sends data unencrypted in plaintext; SSH (TCP port 22) provides encrypted terminal sessions.',
          bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 978-1-394-33004-1) — Core 1 Network Protocols'
        }
      ];

  const pool = [];
  for (let i = 0; i < 60; i++) {
    const template = baseBank[i % baseBank.length];
    const domain = domains[i % domains.length];
    pool.push({
      domain: `${examLabel} • ${domain}`,
      question: template.question,
      options: template.options.slice(),
      answerIndex: template.answerIndex,
      explanation: template.explanation,
      bookRef: template.bookRef
    });
  }

  for (let i = pool.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    const temp = pool[i];
    pool[i] = pool[j];
    pool[j] = temp;
  }

  return pool.map(function (item, idx) {
    item.number = idx + 1;
    return item;
  });
}
