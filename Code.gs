// =========================================================================
// CONFIGURATION
// =========================================================================
const DB_SHEET_ID = '113mVrCiweHM4UxYAiIxO0H4GUf74gAD-Nr36DOo2LwY';
const USERS_TAB = 'Users';

// =========================================================================
// WEB APP ENTRY POINT
// =========================================================================
function doGet(e) {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('CompTIA A+ Study Hub')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// =========================================================================
// PASSWORD HASHING HELPER (STORES "salt:sha256" IN PASSWORD COLUMN)
// =========================================================================
function hashPassword_(password, salt) {
  const rawHash = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    salt + ':' + password,
    Utilities.Charset.UTF_8
  );
  const hex = rawHash.map(b => ('0' + (b & 0xFF).toString(16)).slice(-2)).join('');
  return salt + ':' + hex;
}

// =========================================================================
// 1. CREATE ACCOUNT (WRITES TO: First Name, Last Name, Username, Password, Score, Score Date)
// =========================================================================
function registerUser(firstName, lastName, username, password) {
  firstName = String(firstName || '').trim();
  lastName = String(lastName || '').trim();
  username = String(username || '').trim();
  password = String(password || '');

  if (!firstName || !lastName || username.length < 3 || password.length < 6) {
    return {
      success: false,
      message: 'Please enter First Name, Last Name, a 3+ character username, and a 6+ character password.'
    };
  }

  const ss = SpreadsheetApp.openById(DB_SHEET_ID);
  const sheet = ss.getSheetByName(USERS_TAB);
  const data = sheet.getDataRange().getValues();

  // Check for duplicate username (Column C -> index 2)
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][2]).trim().toLowerCase() === username.toLowerCase()) {
      return { success: false, message: 'That username is already taken. Please choose another.' };
    }
  }

  const salt = Utilities.getUuid().slice(0, 12);
  const storedPassword = hashPassword_(password, salt);

  // Append row matching: [First Name, Last Name, Username, Password, Score, Score Date]
  sheet.appendRow([firstName, lastName, username, storedPassword, '', '']);

  return {
    success: true,
    firstName: firstName,
    lastName: lastName,
    username: username
  };
}

// =========================================================================
// 2. LOG IN USER (VERIFIES USERNAME & PASSWORD AGAINST GOOGLE SHEETS)
// =========================================================================
function authenticateUser(username, password) {
  username = String(username || '').trim();
  password = String(password || '');

  const ss = SpreadsheetApp.openById(DB_SHEET_ID);
  const sheet = ss.getSheetByName(USERS_TAB);
  const data = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    const rowUser = String(data[i][2]).trim(); // Column C: Username
    if (rowUser.toLowerCase() === username.toLowerCase()) {
      const storedPassword = String(data[i][3]).trim(); // Column D: Password
      const parts = storedPassword.split(':');

      if (parts.length === 2 && hashPassword_(password, parts[0]) === storedPassword) {
        return {
          success: true,
          firstName: String(data[i][0]).trim(),
          lastName: String(data[i][1]).trim(),
          username: rowUser,
          lastScore: data[i][4],
          scoreDate: data[i][5]
        };
      }
      return { success: false, message: 'Incorrect password. Please try again.' };
    }
  }

  return { success: false, message: 'Username not found. Please create an account first.' };
}

// =========================================================================
// 3. SAVE FINAL EXAM SCORE & SCORE DATE (COLUMNS E & F)
// =========================================================================
function updateUserScore(username, score, totalQuestions) {
  if (!username) return;
  const ss = SpreadsheetApp.openById(DB_SHEET_ID);
  const sheet = ss.getSheetByName(USERS_TAB);
  const data = sheet.getDataRange().getValues();

  const pct = totalQuestions > 0 ? (score / totalQuestions) : 0;
  const today = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');

  for (let i = 1; i < data.length; i++) {
    if (String(data[i][2]).trim().toLowerCase() === String(username).trim().toLowerCase()) {
      sheet.getRange(i + 1, 5).setValue(pct).setNumberFormat('0.0%');          // Column E: Score
      sheet.getRange(i + 1, 6).setValue(today).setNumberFormat('yyyy-mm-dd'); // Column F: Score Date
      break;
    }
  }
}

// =========================================================================
// 4. RANDOMIZED 60-QUESTION ENGINE FOR CORE 1 (220-1201) & CORE 2 (220-1202)
// =========================================================================
function shuffleArray_(arr) {
  const copy = arr.slice();
  for (let i = copy.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [copy[i], copy[j]] = [copy[j], copy[i]];
  }
  return copy;
}

function getExamQuestions(examType) {
  const bank = (examType === 'core2') ? getCore2Bank_() : getCore1Bank_();
  const shuffled = shuffleArray_(bank).slice(0, 60);

  return shuffled.map((item, idx) => {
    const correctAnswerText = item.options[item.answerIndex];
    const shuffledOptions = shuffleArray_(item.options);
    return {
      number: idx + 1,
      domain: item.domain,
      question: item.question,
      options: shuffledOptions,
      answerIndex: shuffledOptions.indexOf(correctAnswerText),
      explanation: item.explanation,
      bookRef: item.bookRef
    };
  });
}

// =========================================================================
// CORE 1 (220-1201) QUESTION BANK (60 QUESTIONS)
// =========================================================================
function getCore1Bank_() {
  return [
    {
      domain: '1.0 Mobile Devices',
      question: 'A user reports that their laptop screen is very dim, though an image is faintly visible when shining a flashlight on it. Which component has most likely failed?',
      options: ['Backlight / LED inverter', 'Digitizer', 'GPU VRAM', 'CMOS battery'],
      answerIndex: 0,
      explanation: 'A faint image visible under bright light indicates the LCD panel is rendering pixels properly, but the backlight or inverter supplying illumination has failed.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 1: Mobile Devices'
    },
    {
      domain: '1.0 Mobile Devices',
      question: 'Which wireless technology is specifically designed for contactless mobile payments within a few centimeters?',
      options: ['NFC', 'Bluetooth 5.3', '802.11ax', 'Zigbee'],
      answerIndex: 0,
      explanation: 'Near Field Communication (NFC) operates at close range (typically under 4 cm) and is used for tap-to-pay mobile wallets and badge authentication.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 1: Mobile Devices'
    },
    {
      domain: '1.0 Mobile Devices',
      question: 'A technician notices a laptop keyboard is bulging upward and the trackpad is difficult to click. What is the safest immediate action?',
      options: ['Power down the laptop and safely remove/replace the swollen lithium-ion battery', 'Press the keyboard firmly back into its clips', 'Update the trackpad driver in Device Manager', 'Run a full disk defragmentation'],
      answerIndex: 0,
      explanation: 'A swollen lithium-ion battery pushes up against the trackpad and keyboard and poses a fire/rupture hazard; power off and replace it immediately.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 1: Mobile Devices'
    },
    {
      domain: '1.0 Mobile Devices',
      question: 'Which laptop component is typically routed around the edges of the display bezel to maximize wireless signal reception?',
      options: ['Wi-Fi and Bluetooth antennas', 'NFC coil', 'Digitizer ribbon', 'Webcam microphone'],
      answerIndex: 0,
      explanation: 'Main and auxiliary Wi-Fi/Bluetooth antenna wires run behind the LCD bezel for unobstructed RF reception.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 1: Mobile Devices'
    },
    {
      domain: '1.0 Mobile Devices',
      question: 'Which mobile device synchronization protocol allows calendar, contacts, and email to stay updated across devices using Microsoft 365 or Exchange?',
      options: ['Exchange ActiveSync', 'POP3', 'SFTP', 'SNMP'],
      answerIndex: 0,
      explanation: 'Exchange ActiveSync synchronizes push email, calendars, contacts, and tasks between mobile devices and Exchange/Microsoft 365 servers.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 1: Mobile Devices'
    },
    {
      domain: '1.0 Mobile Devices',
      question: 'What type of display technology provides individual self-lit pixels without requiring a separate backlight?',
      options: ['OLED', 'TN LCD', 'IPS LCD', 'VA LCD'],
      answerIndex: 0,
      explanation: 'Organic Light-Emitting Diode (OLED) panels illuminate each pixel independently, delivering deep blacks without a backlight.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 1: Mobile Devices'
    },
    {
      domain: '1.0 Mobile Devices',
      question: 'Which cellular configuration lets a traveler activate a carrier plan digitally without inserting a physical plastic card?',
      options: ['eSIM', 'Micro-SIM', 'Nano-SIM', 'PRL card'],
      answerIndex: 0,
      explanation: 'An embedded SIM (eSIM) is programmable hardware built into the device that downloads carrier profiles electronically.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 1: Mobile Devices'
    },
    {
      domain: '1.0 Mobile Devices',
      question: 'A tablet displays crisp graphics, but touch input does not register anywhere on the glass. Which component needs replacement?',
      options: ['Digitizer', 'Backlight', 'SoC', 'Accelerometer'],
      answerIndex: 0,
      explanation: 'The digitizer converts physical finger touches into digital coordinates; if display output works but touch fails, the digitizer is faulty.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 1: Mobile Devices'
    },
    {
      domain: '1.0 Mobile Devices',
      question: 'Which laptop feature disables all wireless radios (Wi-Fi, cellular, Bluetooth) with a single toggle for flight compliance?',
      options: ['Airplane mode', 'Tethering', 'Hotspot mode', 'NFC'],
      answerIndex: 0,
      explanation: 'Airplane mode turns off all RF transceivers simultaneously.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 1: Mobile Devices'
    },
    {
      domain: '1.0 Mobile Devices',
      question: 'Which cable interface allows a single USB-C port on a modern ultrabook to deliver 100W charging, dual 4K video, and 40 Gbps data through a docking station?',
      options: ['Thunderbolt 4', 'USB 2.0 Micro-B', 'eSATA', 'Lightning'],
      answerIndex: 0,
      explanation: 'Thunderbolt 4 over USB-C supports up to 40 Gbps bidirectional bandwidth, PCIe tunneling, dual 4K displays, and USB Power Delivery.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 1: Mobile Devices'
    },
    {
      domain: '2.0 Networking',
      question: 'Which port number is used by HTTPS to encrypt web traffic with TLS?',
      options: ['443', '80', '22', '3389'],
      answerIndex: 0,
      explanation: 'HTTPS uses TCP port 443 for TLS-encrypted HTTP communications, whereas unencrypted HTTP uses port 80.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 2: Networking Fundamentals'
    },
    {
      domain: '2.0 Networking',
      question: 'A workstation shows an IPv4 address of 169.254.42.19 and cannot access the internet. What is the root cause?',
      options: ['The workstation failed to reach a DHCP server and assigned itself an APIPA address', 'The DNS server is blocking outbound ICMP', 'The default gateway has a duplicate MAC address', 'Static NAT is misconfigured on port 53'],
      answerIndex: 0,
      explanation: 'Windows assigns an Automatic Private IP Addressing (APIPA) address in 169.254.0.0/16 when DHCP discovery fails.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 3: TCP/IP and Routing'
    },
    {
      domain: '2.0 Networking',
      question: 'Which PoE standard supplies up to 30W of power at the PSE to support pan-tilt-zoom IP cameras and dual-band access points?',
      options: ['IEEE 802.3at (PoE+)', 'IEEE 802.3af (PoE)', 'IEEE 802.11ac', 'IEEE 802.1X'],
      answerIndex: 0,
      explanation: '802.3at (PoE+) delivers up to 30W (25.5W at the powered device), doubling the 15.4W limit of 802.3af.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 2: Networking Hardware'
    },
    {
      domain: '2.0 Networking',
      question: 'Which protocol resolves domain names such as comptia.org into IPv4 or IPv6 addresses?',
      options: ['DNS (Port 53)', 'DHCP (Ports 67/68)', 'SNMP (Port 161)', 'LDAP (Port 389)'],
      answerIndex: 0,
      explanation: 'The Domain Name System (DNS) translates human-readable FQDNs into IP addresses over UDP/TCP port 53.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 3: TCP/IP and Routing'
    },
    {
      domain: '2.0 Networking',
      question: 'A technician needs to passively capture all outbound traffic from a SOHO router to an IDS appliance without introducing latency. Which device is best?',
      options: ['Network tap', 'Unmanaged hub', 'Cable modem', 'Patch panel'],
      answerIndex: 0,
      explanation: 'A hardware network tap copies all packets passing through a link to a monitoring port without altering timing or dropping frames.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 2: Networking Hardware'
    },
    {
      domain: '2.0 Networking',
      question: 'Which Wi-Fi standard introduced operation in the 6 GHz band alongside 2.4 GHz and 5 GHz?',
      options: ['Wi-Fi 6E (802.11ax)', 'Wi-Fi 5 (802.11ac)', '802.11n', '802.11g'],
      answerIndex: 0,
      explanation: 'Wi-Fi 6E extends 802.11ax into the 6 GHz spectrum for wider, less congested channels.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 4: Wireless Networking'
    },
    {
      domain: '2.0 Networking',
      question: 'Which twisted-pair Ethernet cable category is the minimum rated to support 10 Gbps speeds up to 100 meters?',
      options: ['Cat 6a', 'Cat 5e', 'Cat 5', 'Cat 3'],
      answerIndex: 0,
      explanation: 'Category 6a (Augmented Cat 6) supports 10GBASE-T across the full 100-meter channel, whereas standard Cat 6 is limited to 55 meters at 10 Gbps.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 2: Cables and Connectors'
    },
    {
      domain: '2.0 Networking',
      question: 'Which protocol allows administrators to securely log into a remote Linux router over an encrypted command-line session?',
      options: ['SSH (Port 22)', 'Telnet (Port 23)', 'RDP (Port 3389)', 'FTP (Port 21)'],
      answerIndex: 0,
      explanation: 'Secure Shell (SSH) encrypts remote terminal sessions on TCP port 22, replacing plaintext Telnet.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 3: TCP/IP and Routing'
    },
    {
      domain: '2.0 Networking',
      question: 'Which DNS record type maps a hostname directly to a 128-bit IPv6 address?',
      options: ['AAAA', 'A', 'MX', 'CNAME'],
      answerIndex: 0,
      explanation: 'An AAAA (quad-A) record resolves a domain name to an IPv6 address, whereas an A record maps to an IPv4 address.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 3: TCP/IP and Routing'
    },
    {
      domain: '2.0 Networking',
      question: 'Which device separates broadcast domains and forwards packets between different IP subnets?',
      options: ['Router', 'Unmanaged switch', 'Repeater', 'Media converter'],
      answerIndex: 0,
      explanation: 'Routers operate at Layer 3 (Network layer), inspecting IP addresses to route traffic across distinct subnets and broadcast domains.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 2: Networking Hardware'
    },
    {
      domain: '2.0 Networking',
      question: 'Which tool is used to verify wire mapping, open pairs, and shorts on an newly terminated RJ45 Ethernet cable?',
      options: ['Cable tester', 'Punchdown tool', 'Loopback plug', 'OTDR'],
      answerIndex: 0,
      explanation: 'A continuity/cable tester checks all 8 conductors end-to-end for shorts, opens, split pairs, or crossed wires.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 2: Networking Tools'
    },
    {
      domain: '2.0 Networking',
      question: 'Which protocol dynamically assigns IP addresses, subnet masks, default gateways, and DNS servers to network hosts?',
      options: ['DHCP', 'ARP', 'ICMP', 'SMB'],
      answerIndex: 0,
      explanation: 'Dynamic Host Configuration Protocol (DHCP) automates IP configuration leases using the DORA (Discover, Offer, Request, Acknowledge) process.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 3: TCP/IP and Routing'
    },
    {
      domain: '2.0 Networking',
      question: 'Which firewall feature translates multiple private RFC 1918 internal IP addresses to a single public IPv4 address?',
      options: ['PAT / NAT overload', 'Port forwarding', 'DMZ', 'QoS'],
      answerIndex: 0,
      explanation: 'Port Address Translation (PAT) maps many internal private IPs to one public IP by tracking unique source port numbers.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 3: TCP/IP and Routing'
    },
    {
      domain: '2.0 Networking',
      question: 'Which SMTP port is standard for unencrypted mail relay between servers?',
      options: ['25', '110', '143', '993'],
      answerIndex: 0,
      explanation: 'SMTP uses port 25 for server-to-server email routing (and port 587 for authenticated client submission).',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 3: TCP/IP and Routing'
    },
    {
      domain: '3.0 Hardware',
      question: 'Which storage interface uses the PCIe bus and NVMe protocol to achieve multi-gigabyte-per-second throughput in an M.2 form factor?',
      options: ['M.2 NVMe SSD', '2.5-inch SATA SSD', '7,200 RPM SAS HDD', 'eMMC'],
      answerIndex: 0,
      explanation: 'M.2 NVMe drives communicate directly over PCIe lanes without the 600 MB/s bottleneck of SATA III.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 6: Storage Devices'
    },
    {
      domain: '3.0 Hardware',
      question: 'Which RAID level provides striping with distributed parity across at least three disks, surviving a single drive failure?',
      options: ['RAID 5', 'RAID 0', 'RAID 1', 'RAID 10'],
      answerIndex: 0,
      explanation: 'RAID 5 stripes data and parity across 3+ drives so any single drive can fail without data loss.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 6: Storage Devices'
    },
    {
      domain: '3.0 Hardware',
      question: 'A newly assembled PC powers on, fans spin, and RGB lights turn on, but there is no video output and no POST beep. Which motherboard power connector was most likely left unplugged?',
      options: ['4/8-pin EPS12V CPU power connector', 'SATA power cable', 'Front-panel HDD LED header', 'USB 3.0 internal header'],
      answerIndex: 0,
      explanation: 'Forgetting the dedicated 4-pin or 8-pin +12V CPU power cable near the processor socket prevents the CPU from initializing during POST.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 5: Motherboards and CPUs'
    },
    {
      domain: '3.0 Hardware',
      question: 'Which RAM form factor is engineered specifically for compact laptops and small-form-factor mini-PCs?',
      options: ['SO-DIMM', 'DIMM', 'ECC RDIMM', 'SIMM'],
      answerIndex: 0,
      explanation: 'Small Outline DIMMs (SO-DIMMs) are roughly half the length of desktop DIMMs to fit inside laptops.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 5: Memory'
    },
    {
      domain: '3.0 Hardware',
      question: 'Which laser printer component uses heat and pressure to permanently bond toner particles onto the paper?',
      options: ['Fuser assembly', 'Transfer roller', 'Primary corona wire', 'Pickup roller'],
      answerIndex: 0,
      explanation: 'The fuser assembly melts the plastic-based toner powder and presses it into the paper fibers.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 8: Printers and Multifunction Devices'
    },
    {
      domain: '3.0 Hardware',
      question: 'A laser printer outputs pages with faint, faded vertical streaks on only the left side despite a full toner cartridge. Which component is most likely worn?',
      options: ['Imaging drum', 'Fuser heating element', 'Duplexer assembly', 'Separation pad'],
      answerIndex: 0,
      explanation: 'A worn or scratched photosensitive imaging drum fails to hold an even electrostatic charge along one edge, causing vertical dropout.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 8: Printers and Multifunction Devices'
    },
    {
      domain: '3.0 Hardware',
      question: 'Which legacy expansion slot architecture provides the highest bandwidth for modern discrete graphics cards?',
      options: ['PCIe x16', 'PCIe x1', 'PCI', 'AGP'],
      answerIndex: 0,
      explanation: 'PCI Express x16 slots dedicate 16 bidirectional serial lanes to graphics cards.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 5: Motherboards and Expansion'
    },
    {
      domain: '3.0 Hardware',
      question: 'Which connector type carries both uncompressed digital video and multi-channel digital audio over a single cable with a 19-pin trapezoidal plug?',
      options: ['HDMI', 'VGA', 'DVI-D', 'BNC'],
      answerIndex: 0,
      explanation: 'HDMI transmits high-definition digital video and audio simultaneously.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 7: Peripherals and Displays'
    },
    {
      domain: '3.0 Hardware',
      question: 'A desktop computer loses its BIOS date, time, and custom boot order every time it is unplugged from the wall. What should be replaced?',
      options: ['CR2032 CMOS battery', 'Power supply unit', 'Northbridge heatsink', 'NVMe boot drive'],
      answerIndex: 0,
      explanation: 'The coin-cell CMOS battery maintains the real-time clock and non-volatile BIOS settings when AC power is disconnected.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 5: Motherboards and BIOS'
    },
    {
      domain: '3.0 Hardware',
      question: 'Which power supply rating indicates at least 80% energy efficiency across 20%, 50%, and 100% loads?',
      options: ['80 PLUS', 'ATX12VO', 'Energy Star 1.0', 'RoHS'],
      answerIndex: 0,
      explanation: '80 PLUS certification (Bronze, Silver, Gold, Platinum, Titanium) verifies a PSU wastes 20% or less energy as heat.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 7: Power Supplies'
    },
    {
      domain: '3.0 Hardware',
      question: 'Which cooling compound is applied between a CPU integrated heat spreader and a heatsink to eliminate microscopic air gaps?',
      options: ['Thermal paste', 'Dielectric grease', 'Flux', 'Isopropyl alcohol'],
      answerIndex: 0,
      explanation: 'Thermal paste conducts heat efficiently from the CPU cap into the cooler baseplate.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 5: CPUs and Cooling'
    },
    {
      domain: '3.0 Hardware',
      question: 'Which printer technology uses a heated printhead to press inked ribbon against multi-part carbonless forms?',
      options: ['Impact (dot matrix)', 'Thermal', 'Laser', 'Inkjet'],
      answerIndex: 0,
      explanation: 'Impact dot-matrix printers strike pins through an ink ribbon, making them the only printer type capable of printing multi-part carbon copies.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 8: Printers and Multifunction Devices'
    },
    {
      domain: '3.0 Hardware',
      question: 'Which ECC memory feature detects and automatically corrects single-bit memory errors in mission-critical servers?',
      options: ['Error-Correcting Code (ECC)', 'Dual-channel interleaving', 'XMP overclocking', 'CAS latency'],
      answerIndex: 0,
      explanation: 'ECC RAM stores extra parity bits to detect and fix single-bit flips before they corrupt data or crash the OS.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 5: Memory'
    },
    {
      domain: '3.0 Hardware',
      question: 'Which RAID level combines disk mirroring and disk striping across a minimum of four drives for high performance and fault tolerance?',
      options: ['RAID 10 (1+0)', 'RAID 0', 'RAID 1', 'JBOD'],
      answerIndex: 0,
      explanation: 'RAID 10 mirrors pairs of drives (RAID 1) and stripes across those mirrored sets (RAID 0), requiring at least 4 disks.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 6: Storage Devices'
    },
    {
      domain: '3.0 Hardware',
      question: 'Which printer feature automatically prints on both sides of a sheet of paper without manual flipping?',
      options: ['Duplexing', 'Collation', 'Spooling', 'Calibration'],
      answerIndex: 0,
      explanation: 'A duplexer reverses the paper path inside the printer to print on both front and back faces.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 8: Printers and Multifunction Devices'
    },
    {
      domain: '4.0 Virtualization & Cloud Computing',
      question: 'Which hypervisor type installs directly onto bare-metal server hardware without requiring a host operating system?',
      options: ['Type 1 hypervisor', 'Type 2 hypervisor', 'Application container', 'Sandbox emulator'],
      answerIndex: 0,
      explanation: 'Type 1 (bare-metal) hypervisors like VMware ESXi, Microsoft Hyper-V Server, and KVM run directly on physical hardware.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 9: Virtualization'
    },
    {
      domain: '4.0 Virtualization & Cloud Computing',
      question: 'Which cloud service model provides ready-to-use web applications such as Google Workspace or Salesforce over the internet?',
      options: ['SaaS (Software as a Service)', 'IaaS (Infrastructure as a Service)', 'PaaS (Platform as a Service)', 'DaaS (Desktop as a Service)'],
      answerIndex: 0,
      explanation: 'SaaS delivers complete vendor-managed applications directly to end users via a browser or client app.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 9: Cloud Computing'
    },
    {
      domain: '4.0 Virtualization & Cloud Computing',
      question: 'Which cloud characteristic allows an e-commerce site to automatically add or remove compute instances as customer traffic fluctuates?',
      options: ['Rapid elasticity', 'Measured service', 'Resource pooling', 'On-premise isolation'],
      answerIndex: 0,
      explanation: 'Rapid elasticity enables cloud resources to scale outward and inward automatically based on real-time demand.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 9: Cloud Computing'
    },
    {
      domain: '4.0 Virtualization & Cloud Computing',
      question: 'Before running guest VMs in VMware Workstation or VirtualBox on an Intel CPU, which firmware feature must be enabled in UEFI/BIOS?',
      options: ['Intel VT-x (Virtualization Technology)', 'Secure Boot', 'Wake-on-LAN', 'Fast Boot'],
      answerIndex: 0,
      explanation: 'Hardware-assisted virtualization (Intel VT-x or AMD-V) must be enabled in UEFI/BIOS to run 64-bit virtual machines efficiently.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 9: Virtualization'
    },
    {
      domain: '4.0 Virtualization & Cloud Computing',
      question: 'Which cloud model gives developers an underlying runtime environment, database, and web server stack so they only manage their own application code?',
      options: ['PaaS (Platform as a Service)', 'IaaS (Infrastructure as a Service)', 'SaaS (Software as a Service)', 'Private bare-metal'],
      answerIndex: 0,
      explanation: 'Platform as a Service abstracts away OS and server maintenance so developers can deploy apps directly.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 9: Cloud Computing'
    },
    {
      domain: '4.0 Virtualization & Cloud Computing',
      question: 'Which virtual networking mode assigns a VM its own IP address directly on the physical LAN via the host NIC?',
      options: ['Bridged networking', 'NAT networking', 'Host-only networking', 'Internal sandbox'],
      answerIndex: 0,
      explanation: 'Bridged mode connects the VM virtual NIC directly to the physical network switch so it obtains an IP from the LAN DHCP server.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 9: Virtualization'
    },
    {
      domain: '5.0 Hardware & Network Troubleshooting',
      question: 'What is the very first step in the CompTIA 6-step troubleshooting methodology?',
      options: ['Identify the problem', 'Establish a theory of probable cause', 'Test the theory to determine cause', 'Document findings, actions, and outcomes'],
      answerIndex: 0,
      explanation: 'Step 1 is always Identify the problem (gather information, question users, identify symptoms, and determine if anything changed).',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 10: Troubleshooting Methodology'
    },
    {
      domain: '5.0 Hardware & Network Troubleshooting',
      question: 'A desktop computer intermittently shuts down completely after 10 minutes of gaming, and CPU temperatures reach 102°C. What is the most likely cause?',
      options: ['Thermal shutdown due to dried thermal paste or a failed CPU fan', 'Bad CMOS battery', 'Incorrect subnet mask', 'Corrupted print spooler'],
      answerIndex: 0,
      explanation: 'CPUs trigger emergency thermal shutdowns to prevent permanent silicon damage when cooling fails.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 10: Hardware Troubleshooting'
    },
    {
      domain: '5.0 Hardware & Network Troubleshooting',
      question: 'A user hears a repetitive clicking sound ("click of death") coming from inside their desktop tower, and the OS reports "No bootable device found." Which component has failed?',
      options: ['Mechanical hard disk drive (HDD)', 'Solid-state drive (SSD)', 'DDR4 RAM module', 'Case exhaust fan'],
      answerIndex: 0,
      explanation: 'Repetitive clicking indicates a failed read/write actuator arm inside a spinning mechanical hard drive.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 10: Storage Troubleshooting'
    },
    {
      domain: '5.0 Hardware & Network Troubleshooting',
      question: 'Which command-line utility displays the hop-by-hop path packets take to reach a remote destination and measures latency at each router?',
      options: ['tracert / traceroute', 'ipconfig /all', 'nbtstat', 'sfc /scannow'],
      answerIndex: 0,
      explanation: 'tracert (Windows) and traceroute (Linux/macOS) increment TTL values to map every router hop along a path.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 10: Network Troubleshooting'
    },
    {
      domain: '5.0 Hardware & Network Troubleshooting',
      question: 'Users in a newly carpeted office report intermittent Wi-Fi drops whenever a breakroom microwave runs. What is causing the issue?',
      options: ['2.4 GHz electromagnetic interference (EMI)', 'IP address exhaustion', 'VLAN trunk mismatch', 'Expired SSL certificate'],
      answerIndex: 0,
      explanation: 'Microwave ovens emit strong RF noise near 2.45 GHz, interfering with 2.4 GHz Wi-Fi channels.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 10: Network Troubleshooting'
    },
    {
      domain: '5.0 Hardware & Network Troubleshooting',
      question: 'A network printer queues jobs normally on users’ PCs, but nothing prints and jobs stay stuck in the queue. Which Windows service should be restarted?',
      options: ['Print Spooler', 'DHCP Client', 'Windows Update', 'BITS'],
      answerIndex: 0,
      explanation: 'Restarting the Print Spooler service clears stalled print jobs and reinitializes communication with the printer.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 8: Printer Troubleshooting'
    },
    {
      domain: '5.0 Hardware & Network Troubleshooting',
      question: 'A technician confirms a theory of probable cause during troubleshooting. What is the next step according to CompTIA methodology?',
      options: ['Establish a plan of action to resolve the problem and implement the solution', 'Verify full system functionality', 'Document findings and outcomes', 'Question the user again'],
      answerIndex: 0,
      explanation: 'After confirming the root cause (Step 3), Step 4 is Establish a plan of action to resolve the problem and implement the solution.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 10: Troubleshooting Methodology'
    },
    {
      domain: '5.0 Hardware & Network Troubleshooting',
      question: 'A PC emits a continuous series of beeps immediately upon power-on and displays nothing on screen. Which component is most commonly faulty?',
      options: ['Unseated or defective RAM module', 'Disconnected SATA data cable', 'Unplugged USB mouse', 'Disabled Wi-Fi adapter'],
      answerIndex: 0,
      explanation: 'POST beep codes before video initialization typically point to unseated or faulty memory modules.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 10: Hardware Troubleshooting'
    },
    {
      domain: '5.0 Hardware & Network Troubleshooting',
      question: 'A laser printer produces pages where toner smears easily when rubbed with a finger. Which part needs replacement?',
      options: ['Fuser assembly', 'Pickup roller', 'Paper tray sensor', 'Toner hopper'],
      answerIndex: 0,
      explanation: 'If the fuser fails to reach proper operating temperature, toner is not melted onto the paper and smudges off.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 8: Printer Troubleshooting'
    },
    {
      domain: '5.0 Hardware & Network Troubleshooting',
      question: 'A user can ping 8.8.8.8 successfully, but typing www.comptia.org in a browser returns "Server IP address could not be found." What should the technician check first?',
      options: ['DNS server settings', 'Default gateway IP', 'Ethernet link light', 'Subnet mask'],
      answerIndex: 0,
      explanation: 'Successful IP ping proves Layer 3 routing works, so failure to resolve domain names isolates the fault to DNS.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 10: Network Troubleshooting'
    },
    {
      domain: '5.0 Hardware & Network Troubleshooting',
      question: 'Which tool helps identify overlapping wireless channels and low signal-to-noise ratios across an office floor?',
      options: ['Wi-Fi analyzer', 'Crimper', 'Tone generator and probe', 'Multimeter'],
      answerIndex: 0,
      explanation: 'A Wi-Fi analyzer scans nearby SSIDs, channel congestion, and dBm signal strength.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 10: Network Troubleshooting'
    },
    {
      domain: '5.0 Hardware & Network Troubleshooting',
      question: 'A mobile phone battery drains from 100% to 15% within two hours even when idle in a basement office. What is the primary cause?',
      options: ['Poor cellular signal forcing the transceiver to boost transmit power', 'Screen auto-brightness set too low', 'Airplane mode enabled', 'NFC turned off'],
      answerIndex: 0,
      explanation: 'In low-signal areas, cellular radios continuously boost transmit power while searching for towers, rapidly depleting battery life.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 10: Mobile Troubleshooting'
    },
    {
      domain: '5.0 Hardware & Network Troubleshooting',
      question: 'A projector displays a heavily tinted yellow image from a desktop connected via VGA. What is the quickest first check?',
      options: ['Reseat or replace the VGA cable (bent/loose pin)', 'Replace the projector lamp', 'Reinstall Windows', 'Update the NIC driver'],
      answerIndex: 0,
      explanation: 'A loose or bent blue-channel pin on an analog VGA connector causes a strong yellow color cast.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 10: Display Troubleshooting'
    },
    {
      domain: '5.0 Hardware & Network Troubleshooting',
      question: 'What is the final step in the CompTIA troubleshooting process after verifying full system functionality?',
      options: ['Document findings, actions, and outcomes', 'Escalate the ticket to Tier 3', 'Reboot the server into Safe Mode', 'Disable System Restore'],
      answerIndex: 0,
      explanation: 'Step 6 is Document findings, actions, and outcomes in the ticketing system/knowledge base for future reference.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 10: Troubleshooting Methodology'
    }
  ];
}

// =========================================================================
// CORE 2 (220-1202) QUESTION BANK (60 QUESTIONS)
// =========================================================================
function getCore2Bank_() {
  return [
    {
      domain: '1.0 Operating Systems',
      question: 'Which Windows command-line utility scans protected system files and replaces corrupted versions with cached copies?',
      options: ['sfc /scannow', 'chkdsk /f', 'diskpart', 'gpresult /r'],
      answerIndex: 0,
      explanation: 'System File Checker (sfc /scannow) verifies the integrity of Windows system files and restores corrupted files.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 12: Windows Command Line'
    },
    {
      domain: '1.0 Operating Systems',
      question: 'Which file system is required to install modern Windows 11 and supports file-level permissions, encryption (EFS), and volumes larger than 4 GB?',
      options: ['NTFS', 'FAT32', 'exFAT', 'ext4'],
      answerIndex: 0,
      explanation: 'NTFS provides ACL permissions, journaling, compression, EFS encryption, and support for large partitions.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 11: Windows Installation and Disk Management'
    },
    {
      domain: '1.0 Operating Systems',
      question: 'Which file system is best suited for a 128 GB USB flash drive that must read and write files larger than 4 GB on both Windows and macOS without third-party drivers?',
      options: ['exFAT', 'FAT32', 'NTFS', 'APFS'],
      answerIndex: 0,
      explanation: 'exFAT overcomes the 4 GB single-file limit of FAT32 while remaining natively supported on both Windows and macOS.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 11: Disk Management'
    },
    {
      domain: '1.0 Operating Systems',
      question: 'Which Windows edition is the minimum required to join an on-premises Active Directory domain and enable BitLocker full-disk encryption?',
      options: ['Windows Pro', 'Windows Home', 'Windows S Mode', 'Windows IoT Core'],
      answerIndex: 0,
      explanation: 'Windows Pro (and Enterprise/Education) supports Active Directory domain join, Group Policy Editor, RDP host, and BitLocker.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 11: Windows Editions'
    },
    {
      domain: '1.0 Operating Systems',
      question: 'Which Windows administrative tool allows a technician to view real-time disk, CPU, network, and memory activity per process in granular detail?',
      options: ['Resource Monitor', 'Disk Cleanup', 'Device Manager', 'Indexing Options'],
      answerIndex: 0,
      explanation: 'Resource Monitor (resmon.exe) exposes per-process disk I/O, TCP connections, listening ports, and memory working sets.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 13: Windows Administrative Tools'
    },
    {
      domain: '1.0 Operating Systems',
      question: 'Which Windows command copies entire directory trees reliably across a network with retry logic for interrupted transfers?',
      options: ['robocopy', 'xcopy', 'attrib', 'format'],
      answerIndex: 0,
      explanation: 'Robust File Copy (robocopy) supports multi-threaded copying, resumable transfers, and NTFS attribute preservation.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 12: Windows Command Line'
    },
    {
      domain: '1.0 Operating Systems',
      question: 'Which Linux command concatenates and prints the contents of a text configuration file directly to standard output?',
      options: ['cat', 'grep', 'chmod', 'pwd'],
      answerIndex: 0,
      explanation: 'The cat command reads files sequentially and writes their contents to the terminal.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 15: Linux Operating Systems'
    },
    {
      domain: '1.0 Operating Systems',
      question: 'Which macOS file extension represents a bundled application package?',
      options: ['.app', '.dmg', '.pkg', '.deb'],
      answerIndex: 0,
      explanation: 'macOS applications are packaged as directory bundles ending in .app.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 14: macOS Basics'
    },
    {
      domain: '1.0 Operating Systems',
      question: 'Which Windows Control Panel applet configures which file types automatically launch in a specific browser, PDF reader, or media player?',
      options: ['Default Apps', 'Programs and Features', 'Credential Manager', 'Sync Center'],
      answerIndex: 0,
      explanation: 'Default Apps associates file extensions and protocols (like HTTP or MAILTO) with preferred applications.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 13: Control Panel and Settings'
    },
    {
      domain: '1.0 Operating Systems',
      question: 'Which Windows utility accelerates File Explorer searches by pre-building a catalog of specified folders and file metadata?',
      options: ['Indexing Options', 'Storage Spaces', 'Event Viewer', 'System Configuration'],
      answerIndex: 0,
      explanation: 'Indexing Options controls which locations and file properties Windows Search indexes for instant lookup.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 13: Control Panel and Settings'
    },
    {
      domain: '1.0 Operating Systems',
      question: 'Which Linux command changes read, write, and execute permissions on a file or directory?',
      options: ['chmod', 'chown', 'ls -la', 'df -h'],
      answerIndex: 0,
      explanation: 'chmod modifies permission bits for owner, group, and others (e.g., chmod 755 script.sh).',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 15: Linux Operating Systems'
    },
    {
      domain: '1.0 Operating Systems',
      question: 'Which macOS built-in backup utility creates incremental hourly, daily, and weekly snapshots onto an external drive or network volume?',
      options: ['Time Machine', 'FileVault', 'Spotlight', 'Keychain'],
      answerIndex: 0,
      explanation: 'Time Machine automatically backs up system files, apps, and user data with point-in-time recovery.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 14: macOS Basics'
    },
    {
      domain: '1.0 Operating Systems',
      question: 'Which Windows boot environment tool repairs corrupted boot configuration data (BCD) and master boot records?',
      options: ['bootrec', 'netstat', 'tasklist', 'shutdown'],
      answerIndex: 0,
      explanation: 'bootrec (/fixmbr, /fixboot, /rebuildbcd) repairs Windows startup records from the Windows Recovery Environment.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 12: Windows Command Line'
    },
    {
      domain: '1.0 Operating Systems',
      question: 'Which hardware security chip is mandatory for Windows 11 installation to store cryptographic keys and support BitLocker?',
      options: ['TPM 2.0', 'RAID controller', 'NIC boot ROM', 'FireWire controller'],
      answerIndex: 0,
      explanation: 'Trusted Platform Module (TPM) 2.0 provides hardware-backed key storage and platform integrity measurement.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 11: Windows Installation'
    },
    {
      domain: '1.0 Operating Systems',
      question: 'Which Windows feature reduces background app clutter and disables unwanted programs from launching automatically at user sign-in?',
      options: ['Task Manager > Startup tab', 'Disk Defragmenter', 'Windows Memory Diagnostic', 'Print Management'],
      answerIndex: 0,
      explanation: 'The Startup tab in Task Manager displays startup impact and lets users disable unnecessary auto-launch programs.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 13: Windows Administrative Tools'
    },
    {
      domain: '2.0 Security',
      question: 'Which Wi-Fi security protocol uses AES-CCMP encryption and is the strongest option supported by older legacy wireless clients that lack WPA3?',
      options: ['WPA2 with AES', 'WEP', 'WPA with TKIP', 'Open authentication'],
      answerIndex: 0,
      explanation: 'WPA2-AES (CCMP) provides strong 128-bit block encryption, unlike deprecated WEP or TKIP.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 17: Wireless and Network Security'
    },
    {
      domain: '2.0 Security',
      question: 'Which enterprise wireless authentication method uses digital X.509 certificates on both the RADIUS server and client devices for mutual authentication?',
      options: ['EAP-TLS', 'PSK', 'MAC filtering', 'WPS'],
      answerIndex: 0,
      explanation: 'EAP-TLS eliminates password-based vulnerabilities by requiring mutual client and server certificates.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 17: Wireless and Network Security'
    },
    {
      domain: '2.0 Security',
      question: 'Which Windows feature encrypts removable USB flash drives and external hard drives with a password or smart card?',
      options: ['BitLocker To Go', 'EFS', 'Windows Defender Firewall', 'SmartScreen'],
      answerIndex: 0,
      explanation: 'BitLocker To Go extends full-volume BitLocker encryption to removable FAT32, exFAT, and NTFS USB drives.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 16: OS Security'
    },
    {
      domain: '2.0 Security',
      question: 'A company issues smartphones to employees and needs the ability to enforce PIN policies, deploy corporate apps, and remotely wipe lost devices. Which solution is best?',
      options: ['MDM (Mobile Device Management)', 'BYOD VPN', 'Port security', 'RADIUS accounting'],
      answerIndex: 0,
      explanation: 'MDM platforms centrally manage device configuration, compliance policies, containerization, and remote wipe.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 18: Mobile Device Security'
    },
    {
      domain: '2.0 Security',
      question: 'An employee reports receiving an urgent email claiming to be from the CFO requesting an immediate wire transfer. Which social engineering attack is this?',
      options: ['Whaling / BEC (Business Email Compromise)', 'Tailgating', 'Shoulder surfing', 'Watering hole'],
      answerIndex: 0,
      explanation: 'Whaling and Business Email Compromise impersonate executives to trick staff into approving fraudulent wire transfers.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 16: Social Engineering and Threats'
    },
    {
      domain: '2.0 Security',
      question: 'Which authentication setup combines Single Sign-On (SSO) with a fingerprint scan and smart card to verify identity?',
      options: ['MFA (Multi-Factor Authentication)', 'Anonymous guest access', 'NTLM v1', 'Plaintext basic auth'],
      answerIndex: 0,
      explanation: 'Combining something you have (smart card) with something you are (biometrics) satisfies true multi-factor authentication.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 16: Identity and Access Management'
    },
    {
      domain: '2.0 Security',
      question: 'What is the most reliable remediation after confirming a workstation is infected with a kernel-level rootkit?',
      options: ['Back up user data safely, wipe the drive, and perform a clean OS reinstallation', 'Run a quick browser cache clear', 'Disable Windows Update', 'Rename the boot.ini file'],
      answerIndex: 0,
      explanation: 'Kernel rootkits subvert the OS itself, making clean reinstallation from trusted media the only guaranteed removal method.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 19: Malware Removal'
    },
    {
      domain: '2.0 Security',
      question: 'What is the very first step a technician should take when discovering active ransomware encrypting files on an office PC?',
      options: ['Immediately isolate/quarantine the PC from the network (unplug Ethernet / disable Wi-Fi)', 'Pay the ransom demand', 'Reboot the PC into Normal Mode', 'Format all mapped network shares'],
      answerIndex: 0,
      explanation: 'Quarantining the infected host prevents ransomware from spreading laterally across SMB shares and network drives.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 19: Malware Removal'
    },
    {
      domain: '2.0 Security',
      question: 'Which security control requires an employee to swipe an RFID proximity card and enter a PIN to enter a server room?',
      options: ['Physical access control badge reader with MFA', 'Mantrap turnstile without logging', 'Cable lock', 'Privacy screen filter'],
      answerIndex: 0,
      explanation: 'Smart/proximity badge readers paired with a keypad enforce physical two-factor authentication and audit logging.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 16: Physical Security'
    },
    {
      domain: '2.0 Security',
      question: 'Which Windows power setting requires users to re-enter their password when waking a laptop from sleep?',
      options: ['Sign-in options > Require sign-in when PC wakes up from sleep', 'Fast Startup', 'Hibernation file size', 'USB selective suspend'],
      answerIndex: 0,
      explanation: 'Enforcing sign-in on wake prevents unauthorized physical access if a laptop is left unattended.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 16: OS Security'
    },
    {
      domain: '2.0 Security',
      question: 'Which data sanitization method permanently destroys data on decommissioned magnetic hard drives using a powerful magnetic field?',
      options: ['Degaussing', 'Quick formatting', 'Emptying the Recycle Bin', 'Partition deletion'],
      answerIndex: 0,
      explanation: 'A degausser scrambles magnetic domains on HDD platters, rendering the drive and its data completely unrecoverable.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 18: Data Destruction'
    },
    {
      domain: '2.0 Security',
      question: 'Which security principle ensures users are granted only the minimum file and system permissions required to perform their job duties?',
      options: ['Principle of least privilege', 'Security through obscurity', 'Implicit allow', 'Separation of duties'],
      answerIndex: 0,
      explanation: 'Least privilege limits the blast radius of compromised user accounts and prevents accidental system changes.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 16: Identity and Access Management'
    },
    {
      domain: '2.0 Security',
      question: 'Which host-based defense blocks unauthorized inbound network connections on a Windows laptop connected to public airport Wi-Fi?',
      options: ['Windows Defender Firewall (Public profile)', 'Disk Quota', 'Storage Sense', 'BitLocker'],
      answerIndex: 0,
      explanation: 'The Public network firewall profile blocks unsolicited inbound connections and disables network discovery.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 16: OS Security'
    },
    {
      domain: '2.0 Security',
      question: 'A user suspects a downloaded executable contains a zero-day Trojan not yet flagged by antivirus. What should the security analyst do?',
      options: ['Submit the suspicious file sample to the AV vendor sandbox for analysis', 'Email the executable to all staff as a warning', 'Disable real-time protection', 'Run the file as Administrator'],
      answerIndex: 0,
      explanation: 'Submitting suspicious binaries to the AV vendor lets threat researchers analyze behavior and publish updated signatures.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 19: Malware Removal'
    },
    {
      domain: '2.0 Security',
      question: 'Which account lockout policy setting helps defend against automated online brute-force password guessing?',
      options: ['Account lockout threshold (e.g., 5 invalid attempts)', 'Password history of 1', 'Disable password complexity', 'Guest account enabled'],
      answerIndex: 0,
      explanation: 'Locking an account after a small number of failed attempts stops automated credential-stuffing and brute-force attacks.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 16: Identity and Access Management'
    },
    {
      domain: '3.0 Software Troubleshooting',
      question: 'A user complains that misleading fake antivirus pop-ups keep appearing in the bottom-right corner of Windows even when their web browser is closed. What is the best fix?',
      options: ['Open browser Site Settings > Notifications and block/remove the malicious site', 'Replace the monitor', 'Run chkdsk /r', 'Reset the router to factory defaults'],
      answerIndex: 0,
      explanation: 'Malicious websites abuse browser push notification permissions to display fake alerts via the Windows Action Center.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 19: Browser and Malware Troubleshooting'
    },
    {
      domain: '3.0 Software Troubleshooting',
      question: 'After a recent graphics driver update, a Windows 11 workstation experiences frequent Blue Screen of Death (BSOD) crashes. What is the fastest fix?',
      options: ['Boot into Safe Mode and use Device Manager to Roll Back Driver', 'Replace the motherboard', 'Format the C: drive', 'Disable the pagefile'],
      answerIndex: 0,
      explanation: 'Rolling back the recently updated driver in Safe Mode immediately restores the previous stable driver version.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 20: Windows OS Troubleshooting'
    },
    {
      domain: '3.0 Software Troubleshooting',
      question: 'An Android smartphone becomes sluggish and an unfamiliar flashlight app displays full-screen ads over the lock screen. What should the technician do first?',
      options: ['Boot into Android Safe Mode and uninstall the rogue third-party app', 'Replace the digitizer', 'Flash a custom baseband radio', 'Disable Wi-Fi calling'],
      answerIndex: 0,
      explanation: 'Safe Mode disables third-party apps so the malicious adware app can be cleanly uninstalled.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 20: Mobile OS Troubleshooting'
    },
    {
      domain: '3.0 Software Troubleshooting',
      question: 'A Windows application freezes and will not close when clicking the X button. Which tool lets a user immediately terminate the unresponsive process?',
      options: ['Task Manager (End task)', 'Disk Management', 'System Information', 'Event Viewer'],
      answerIndex: 0,
      explanation: 'Task Manager (Ctrl+Shift+Esc) allows terminating hung processes cleanly.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 20: Windows OS Troubleshooting'
    },
    {
      domain: '3.0 Software Troubleshooting',
      question: 'Which Windows log inside Event Viewer records application crashes, service failures, and driver errors?',
      options: ['System and Application logs under Windows Logs', 'Setup log only', 'Forwarded Events only', 'Task Scheduler history'],
      answerIndex: 0,
      explanation: 'The Application and System logs in Event Viewer capture error codes and fault modules for crashing software and services.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 13: Windows Administrative Tools'
    },
    {
      domain: '3.0 Software Troubleshooting',
      question: 'A user states their web browser redirects all search queries to an unknown search engine and the homepage cannot be changed. What type of infection is this?',
      options: ['Browser hijacker', 'Boot sector virus', 'Logic bomb', 'SQL injection'],
      answerIndex: 0,
      explanation: 'Browser hijackers modify browser settings, extensions, and default search providers to redirect traffic.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 19: Malware Removal'
    },
    {
      domain: '3.0 Software Troubleshooting',
      question: 'Which Windows recovery feature reverts system files, registry settings, and installed drivers back to an earlier snapshot without deleting personal documents?',
      options: ['System Restore', 'Reset this PC (Remove everything)', 'Diskpart clean', 'BitLocker recovery'],
      answerIndex: 0,
      explanation: 'System Restore rolls back OS state to a restore point while leaving user files intact.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 20: Windows OS Troubleshooting'
    },
    {
      domain: '3.0 Software Troubleshooting',
      question: 'A smartphone app repeatedly crashes immediately upon launch even after restarting the phone. What is the next logical troubleshooting step?',
      options: ['Clear the app cache/data or check for an app update in the app store', 'Replace the battery', 'Reset network APN settings', 'Disable Bluetooth'],
      answerIndex: 0,
      explanation: 'Corrupted local cache data or outdated app versions frequently cause immediate launch crashes.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 20: Mobile OS Troubleshooting'
    },
    {
      domain: '3.0 Software Troubleshooting',
      question: 'A Windows laptop takes over 6 minutes to boot and reaches 100% disk usage immediately after login. Which maintenance action is best on an HDD system?',
      options: ['Disable unnecessary startup programs and check drive health / upgrade to SSD', 'Disable Windows Firewall', 'Delete System32', 'Turn off Windows Defender'],
      answerIndex: 0,
      explanation: 'Trimming startup bloat and checking disk health/fragmentation relieves heavy boot disk contention.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 20: Windows OS Troubleshooting'
    },
    {
      domain: '3.0 Software Troubleshooting',
      question: 'A user tries to install a 64-bit Windows application on a PC, but receives an error stating "This app can’t run on your PC." What should the technician verify first?',
      options: ['Check System Information to see if the OS architecture is 32-bit (x86) vs. 64-bit (x64)', 'Replace the PSU', 'Change the monitor refresh rate', 'Reset BIOS time'],
      answerIndex: 0,
      explanation: '64-bit binaries cannot execute on a 32-bit operating system installation.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 20: Windows OS Troubleshooting'
    },
    {
      domain: '4.0 Operational Procedures',
      question: 'Before deploying a major firewall firmware upgrade across a production network, which change management step evaluates potential downtime and rollback procedures?',
      options: ['Change Advisory Board (CAB) risk analysis and backout plan review', 'Immediate unscheduled deployment', 'Disabling syslog monitoring', 'Deleting backup configs'],
      answerIndex: 0,
      explanation: 'Change management requires assessing business impact, scheduling maintenance windows, and preparing a tested rollback plan.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 21: Operational Procedures'
    },
    {
      domain: '4.0 Operational Procedures',
      question: 'Which backup strategy copies all selected files every Sunday (Full) and backs up only files changed since Sunday on Monday through Saturday?',
      options: ['Differential backup', 'Incremental backup', 'Synthetic snapshot only', 'Copy backup'],
      answerIndex: 0,
      explanation: 'Differential backups copy everything modified since the last Full backup, requiring only the Full + latest Differential to restore.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 21: Backup and Recovery'
    },
    {
      domain: '4.0 Operational Procedures',
      question: 'After downloading a Linux ISO image, how can an administrator verify the file was not corrupted or tampered with in transit?',
      options: ['Compare the file’s SHA-256 checksum hash against the publisher’s official hash', 'Check the file creation date', 'Open the ISO in Notepad', 'Verify the file size in kilobytes only'],
      answerIndex: 0,
      explanation: 'Cryptographic hash verification (SHA-256) confirms bit-for-bit integrity against the vendor’s published digest.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 21: Operational Procedures'
    },
    {
      domain: '4.0 Operational Procedures',
      question: 'Which environmental range is recommended in a server closet to prevent both static electricity discharge (ESD) and moisture condensation?',
      options: ['45% to 55% relative humidity', '5% to 10% relative humidity', '85% to 95% relative humidity', '0% humidity'],
      answerIndex: 0,
      explanation: 'Maintaining ~45–55% relative humidity minimizes electrostatic discharge risk while avoiding condensation and corrosion.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 22: Safety and Environmental Controls'
    },
    {
      domain: '4.0 Operational Procedures',
      question: 'Which Windows accessibility setting lets a user with low vision change the mouse pointer size and color to bright lime green?',
      options: ['Ease of Access / Accessibility > Mouse pointer and touch', 'Display calibration', 'Mouse Properties > Double-click speed', 'Power Options'],
      answerIndex: 0,
      explanation: 'Windows Accessibility / Ease of Access settings provide high-visibility pointer sizes and custom colors.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 13: Windows Settings'
    },
    {
      domain: '4.0 Operational Procedures',
      question: 'When arriving at an end user’s desk to troubleshoot an urgent issue, what is the best professional practice regarding communication?',
      options: ['Avoid distractions (silence personal phone), listen actively without interrupting, and set clear expectations', 'Immediately take over the keyboard without greeting the user', 'Blame the user for clicking the wrong button', 'Answer personal texts while the user explains the issue'],
      answerIndex: 0,
      explanation: 'Active listening, avoiding distractions, and respectful communication build user trust and speed up problem isolation.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 22: Professionalism and Communication'
    },
    {
      domain: '4.0 Operational Procedures',
      question: 'Which legal document defines the exact security rules and acceptable uses employees must follow when using company computers and internet access?',
      options: ['AUP (Acceptable Use Policy)', 'SLA (Service Level Agreement)', 'NDA (Non-Disclosure Agreement)', 'MOU (Memorandum of Understanding)'],
      answerIndex: 0,
      explanation: 'An Acceptable Use Policy (AUP) outlines permitted and prohibited employee behavior on corporate IT systems.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 21: Documentation and Policies'
    },
    {
      domain: '4.0 Operational Procedures',
      question: 'Which safety precaution must a technician ALWAYS follow before opening a desktop PC chassis to install a new RAM module?',
      options: ['Unplug the AC power cable, press the power button to discharge capacitors, and wear an ESD wrist strap', 'Leave the PC plugged in so it stays grounded through the monitor', 'Wear wool gloves on carpet', 'Open the power supply casing to inspect capacitors'],
      answerIndex: 0,
      explanation: 'Disconnecting AC power and equalizing static potential with an ESD strap prevents electrostatic damage to sensitive CMOS components.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 22: Safety Procedures'
    },
    {
      domain: '4.0 Operational Procedures',
      question: 'Which document tracks every person who handles a seized laptop from the moment of an incident through forensic investigation?',
      options: ['Chain of custody form', 'Asset inventory tag', 'Network topology map', 'Change request ticket'],
      answerIndex: 0,
      explanation: 'Chain of custody logs every transfer, timestamp, and signature to preserve evidence admissibility.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 21: Incident Response'
    },
    {
      domain: '4.0 Operational Procedures',
      question: 'Why should an IT help desk enforce detailed ticket tracking and categorization for every support call?',
      options: ['To establish accountability, track SLA compliance, and identify recurring systemic issues', 'To delay ticket resolution', 'To avoid creating knowledge base articles', 'To bypass change management'],
      answerIndex: 0,
      explanation: 'Ticketing systems maintain audit trails, SLA metrics, and trend visibility across the IT environment.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 21: Documentation'
    },
    {
      domain: '4.0 Operational Procedures',
      question: 'Which device protects a server from sudden power blackouts and brownouts long enough for an orderly operating system shutdown?',
      options: ['UPS (Uninterruptible Power Supply)', 'Basic surge protector strip', 'KVM switch', 'PoE injector'],
      answerIndex: 0,
      explanation: 'A UPS contains a battery and inverter that immediately supplies backup AC power during utility outages.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 22: Environmental Controls'
    },
    {
      domain: '4.0 Operational Procedures',
      question: 'Which fire extinguisher class is specifically rated for energized electrical and computer equipment fires?',
      options: ['Class C', 'Class A', 'Class B', 'Class K'],
      answerIndex: 0,
      explanation: 'Class C extinguishers use non-conductive extinguishing agents safe for live electrical equipment.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 22: Safety Procedures'
    },
    {
      domain: '4.0 Operational Procedures',
      question: 'Which software licensing model allows an organization to install Windows or Office on up to 500 corporate computers using a single KMS or MAK key?',
      options: ['Volume licensing', 'Single-user retail box license', 'Open-source GPL', 'Shareware'],
      answerIndex: 0,
      explanation: 'Enterprise volume licensing simplifies activation and compliance across large fleets of machines.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 21: Licensing'
    },
    {
      domain: '4.0 Operational Procedures',
      question: 'What is the purpose of scheduling automatic OS and third-party patch management across enterprise workstations?',
      options: ['To remediate known security vulnerabilities and stability bugs promptly', 'To prevent users from ever rebooting', 'To disable antivirus definitions', 'To bypass hardware testing'],
      answerIndex: 0,
      explanation: 'Automated patch management closes critical zero-day and known CVE attack vectors consistently.',
      bookRef: 'Sybex CompTIA A+ Complete Study Guide (ISBN 9781394330041), Ch. 21: Operational Procedures'
    }
  ];
}
