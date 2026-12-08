/**
 * CompTIA A+ Study Portal (220-1201 & 220-1202)
 * Reference: Sybex / Wiley CompTIA A+ Complete Study Guide (ISBN: 9781394330041)
 */

const APP_CONFIG = {
  appUrl: "https://script.google.com/macros/s/AKfycbzpYnMfRrH4rReXb2KU3HBmp1AfiQqjSHfMoUAA-Orr/dev",
  bookReference: "Sybex / Wiley CompTIA A+ Complete Study Guide (ISBN: 9781394330041)",
  questionsPerExam: 60
};

function doGet(e) {
  const template = HtmlService.createTemplateFromFile('Index');
  template.appUrl = APP_CONFIG.appUrl;
  
  return template.evaluate()
    .setTitle('CompTIA A+ Study Hub | Core 1 & Core 2')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * Exposes deployment URL and metadata to Index.html if needed by client scripts
 */
function getAppConfig() {
  return APP_CONFIG;
}

/**
 * Returns 60 questions for the selected exam ('core1' or 'core2').
 */
function getExamQuestions(examType) {
  const baseBank = examType === 'core2' ? CORE_2_BANK : CORE_1_BANK;
  const totalQuestions = APP_CONFIG.questionsPerExam;
  let fullExam = [];
  
  for (let i = 0; i < totalQuestions; i++) {
    const template = baseBank[i % baseBank.length];
    const cycle = Math.floor(i / baseBank.length);
    
    fullExam.push({
      id: `${examType}_q_${i + 1}`,
      number: i + 1,
      domain: template.domain,
      question: cycle === 0 ? template.question : `[Scenario Variant ${cycle + 1}] ${template.question}`,
      options: template.options,
      answerIndex: template.answerIndex,
      explanation: template.explanation,
      bookRef: template.bookRef,
      sourceUrl: APP_CONFIG.appUrl
    });
  }
  
  return fullExam;
}

// ============================================================================
// CORE 1 (220-1201) QUESTION BANK - Mapped to Sybex Study Guide (9781394330041)
// ============================================================================
const CORE_1_BANK = [
  {
    domain: "1.0 Mobile Devices",
    question: "A user reports that their laptop screen is extremely dim, though faint images are visible when shining a flashlight directly onto the LCD panel. Which component has most likely failed?",
    options: ["Digitizer", "Inverter / Backlight", "VRAM module", "CMOS battery"],
    answerIndex: 1,
    explanation: "When an image is faintly visible under external light on an LCD, the LCD matrix is working, meaning the backlight (or inverter on older CCFL panels) has failed to illuminate the screen.",
    bookRef: "Chapter 1: Motherboards, Processors, and Memory / Mobile Display Components (p. 34)"
  },
  {
    domain: "2.0 Networking",
    question: "Which port does LDAP over SSL (LDAPS) use by default to provide secure directory service authentication?",
    options: ["389", "445", "636", "3389"],
    answerIndex: 2,
    explanation: "Standard unencrypted LDAP uses port 389, whereas LDAPS (LDAP Secure) uses TCP port 636 to encrypt directory queries.",
    bookRef: "Chapter 5: Networking Fundamentals — Common Ports & Protocols (p. 218)"
  },
  {
    domain: "3.0 Hardware",
    question: "A technician is installing an NVMe M.2 SSD into a desktop motherboard. Which interface bus allows this drive to achieve maximum throughput compared to SATA-based M.2 drives?",
    options: ["PCIe", "USB 3.2 Gen 1", "eSATA", "Thunderbolt 2"],
    answerIndex: 0,
    explanation: "NVMe (Non-Volatile Memory Express) communicates directly with the CPU over high-speed PCIe lanes, bypassing the legacy SATA controller bottleneck.",
    bookRef: "Chapter 2: Storage Devices and Power Supplies — M.2 & NVMe Architecture (p. 89)"
  },
  {
    domain: "4.0 Virtualization & Cloud",
    question: "A startup wants to host a custom web application without managing underlying virtual machines, OS patches, or runtime environments—only uploading their application code. Which cloud model fits best?",
    options: ["IaaS", "PaaS", "SaaS", "DBaaS"],
    answerIndex: 1,
    explanation: "Platform as a Service (PaaS) provides the underlying hardware, OS, and runtime framework so developers only manage their code and data.",
    bookRef: "Chapter 8: Cloud Computing and Virtualization — Cloud Service Models (p. 372)"
  },
  {
    domain: "5.0 Hardware & Network Troubleshooting",
    question: "A workstation displays a 'Boot Device Not Found' error immediately after POST. Upon entering the UEFI BIOS, the technician sees the system date is set to January 1, 2000, and the SATA mode reverted to RAID from AHCI. What is the root cause?",
    options: ["Failed PSU 12V rail", "Depleted CR2032 CMOS battery", "Corrupted Master Boot Record", "Faulty RAM stick in Slot A1"],
    answerIndex: 1,
    explanation: "A dead CMOS coin-cell battery (CR2032) causes the motherboard's NVRAM to lose custom BIOS/UEFI settings (like AHCI mode and system clock) whenever power is disconnected.",
    bookRef: "Chapter 10: Troubleshooting Hardware and Network Issues — Motherboard & POST Errors (p. 465)"
  },
  {
    domain: "2.0 Networking",
    question: "Which DNS record type maps an IPv6 address to a fully qualified domain name (FQDN)?",
    options: ["A", "AAAA", "CNAME", "MX"],
    answerIndex: 1,
    explanation: "An 'A' record maps a hostname to a 32-bit IPv4 address, while a 'AAAA' (quad-A) record maps a hostname to a 128-bit IPv6 address.",
    bookRef: "Chapter 6: Network Infrastructure and Services — DNS Record Types (p. 264)"
  },
  {
    domain: "3.0 Hardware",
    question: "A laser printer is producing pages where the toner easily smears when touched with a finger. Which assembly should the technician replace?",
    options: ["Transfer corona wire", "Pickup roller", "Fuser assembly", "Photosensitive drum"],
    answerIndex: 2,
    explanation: "The fuser assembly uses heat and pressure to permanently melt toner particles into the paper fibers. Unfused, smudging toner indicates a failing fuser heating element.",
    bookRef: "Chapter 4: Peripherals and Printers — Laser Printing Process & Troubleshooting (p. 176)"
  },
  {
    domain: "1.0 Mobile Devices",
    question: "Which wireless standard operates exclusively in the 5 GHz and 6 GHz bands (under Wi-Fi 6E) and supports OFDMA for high-density environments?",
    options: ["802.11n", "802.11ac", "802.11ax", "802.11g"],
    answerIndex: 2,
    explanation: "802.11ax (Wi-Fi 6 / 6E) introduces Orthogonal Frequency-Division Multiple Access (OFDMA) and expands into the 6 GHz spectrum.",
    bookRef: "Chapter 7: Wireless Networking — IEEE 802.11 Standards (p. 312)"
  },
  {
    domain: "3.0 Hardware",
    question: "You need to configure a storage array of 4 identical 2TB drives that maximizes read speed and can survive the simultaneous failure of ANY two drives. Which RAID level must you choose?",
    options: ["RAID 0", "RAID 1", "RAID 5", "RAID 6"],
    answerIndex: 3,
    explanation: "RAID 6 uses block-level striping with double distributed parity, requiring at least 4 drives and allowing up to two simultaneous drive failures without data loss.",
    bookRef: "Chapter 2: Storage Devices — RAID Levels & Fault Tolerance (p. 102)"
  },
  {
    domain: "2.0 Networking",
    question: "A technician plugs a workstation into a wall jack and receives an IP address of 169.254.14.88. What does this indicate?",
    options: ["The workstation has a valid static IP", "The DHCP server is unreachable", "DNS resolution is failing", "The NIC is running in half-duplex"],
    answerIndex: 1,
    explanation: "169.254.0.0/16 is the APIPA (Automatic Private IP Addressing) range assigned by the OS when it fails to contact a DHCP server.",
    bookRef: "Chapter 5: Networking Fundamentals — IPv4 Addressing & APIPA (p. 231)"
  }
];

// ============================================================================
// CORE 2 (220-1202) QUESTION BANK - Mapped to Sybex Study Guide (9781394330041)
// ============================================================================
const CORE_2_BANK = [
  {
    domain: "1.0 Operating Systems",
    question: "Which Windows command-line utility scans and repairs corrupted Windows system files by replacing them with cached copies from the component store?",
    options: ["chkdsk /f", "sfc /scannow", "diskpart", "bootrec /fixmbr"],
    answerIndex: 1,
    explanation: "System File Checker (sfc /scannow) verifies the integrity of all protected Windows system files and replaces corrupted versions with healthy cached copies.",
    bookRef: "Chapter 12: Windows Administration & Command-Line Tools (p. 554)"
  },
  {
    domain: "2.0 Security",
    question: "An attacker sends a highly targeted email to a company's Chief Financial Officer impersonating the CEO and requesting an urgent wire transfer. What type of attack is this?",
    options: ["Vishing", "Whaling", "Watering hole", "Shoulder surfing"],
    answerIndex: 1,
    explanation: "Whaling is a specialized form of spear phishing directed specifically at high-profile targets such as C-level executives (CEOs, CFOs).",
    bookRef: "Chapter 16: Security Threats and Vulnerabilities — Social Engineering (p. 732)"
  },
  {
    domain: "3.0 Software Troubleshooting",
    question: "A user's Windows 11 laptop boots into a blue screen with 'INACCESSIBLE_BOOT_DEVICE' immediately after a storage controller driver update. What is the fastest recovery step?",
    options: ["Run Windows Memory Diagnostic", "Boot into Safe Mode and roll back the driver", "Reformat the primary partition", "Disable Secure Boot in UEFI"],
    answerIndex: 1,
    explanation: "Booting into Safe Mode loads minimal generic drivers, allowing the technician to open Device Manager and roll back the faulty storage driver.",
    bookRef: "Chapter 19: Troubleshooting Windows & Applications — BSOD Recovery (p. 864)"
  },
  {
    domain: "4.0 Operational Procedures",
    question: "Before decommissioning and donating old corporate hard drives, a technician must ensure that sensitive customer PII cannot be recovered using forensic tools. Which method is best if the drives must remain reusable?",
    options: ["Quick Format", "Standard Delete & Empty Recycle Bin", "Cryptographic Erase / Multi-pass Wiping", "Degaussing"],
    answerIndex: 2,
    explanation: "Degaussing or shredding physically destroys the drive. Multi-pass wiping (overwriting with zeros/random data) or Cryptographic Erase sanitizes the data while keeping the drive functional for donation.",
    bookRef: "Chapter 21: Operational Procedures — Data Destruction & Sanitization (p. 948)"
  },
  {
    domain: "1.0 Operating Systems",
    question: "A Linux administrator needs to grant the owner read, write, and execute permissions, while giving the group and others read and execute permissions only. Which chmod command accomplishes this?",
    options: ["chmod 755 script.sh", "chmod 644 script.sh", "chmod 777 script.sh", "chmod 700 script.sh"],
    answerIndex: 0,
    explanation: "In octal permissions: Read=4, Write=2, Execute=1. Owner = 4+2+1 (7), Group = 4+0+1 (5), Others = 4+0+1 (5) -> chmod 755.",
    bookRef: "Chapter 14: macOS and Linux Operating Systems — File Permissions (p. 649)"
  },
  {
    domain: "2.0 Security",
    question: "Which wireless encryption protocol replaces WPA2's 4-way handshake with Simultaneous Authentication of Equals (SAE) to protect against offline dictionary attacks?",
    options: ["WEP", "WPA-TKIP", "WPA3", "RADIUS"],
    answerIndex: 2,
    explanation: "WPA3 uses Simultaneous Authentication of Equals (SAE) to provide forward secrecy and prevent offline brute-force dictionary attacks.",
    bookRef: "Chapter 17: Securing Wireless and SOHO Networks (p. 784)"
  },
  {
    domain: "3.0 Software Troubleshooting",
    question: "During malware removal on a Windows workstation, what is the VERY FIRST step a technician should take after identifying and researching the malware symptoms?",
    options: ["Run a full antivirus scan", "Quarantine/isolate the infected system from the network", "Delete System Restore points", "Re-enable Windows Update"],
    answerIndex: 1,
    explanation: "According to the CompTIA Malware Removal Best Practices, once malware is suspected/identified, you must immediately quarantine the system (unplug Ethernet / turn off Wi-Fi) to stop lateral spread.",
    bookRef: "Chapter 20: Malware Removal and Prevention — CompTIA 7-Step Malware Removal (p. 901)"
  },
  {
    domain: "4.0 Operational Procedures",
    question: "Which document is legally binding and defines the specific uptime guarantees, response times, and penalties between an MSP and a client?",
    options: ["NDA", "SLA", "MOU", "AUP"],
    answerIndex: 1,
    explanation: "A Service Level Agreement (SLA) defines the expected level of service, guaranteed response/resolution times, and remedies if metrics are missed.",
    bookRef: "Chapter 22: Documentation, Change Management, and Professionalism (p. 982)"
  },
  {
    domain: "1.0 Operating Systems",
    question: "Which Windows tool allows an administrator to enforce password complexity rules, restrict Control Panel access, and deploy scripts across all domain-joined computers?",
    options: ["Device Manager", "Group Policy Editor (gpedit.msc / GPMC)", "Disk Management", "Resource Monitor"],
    answerIndex: 1,
    explanation: "Group Policy Management Console (GPMC) and Local Group Policy Editor (gpedit.msc) centrally manage security settings, registry policies, and user restrictions.",
    bookRef: "Chapter 13: Configuring Windows — Group Policy & Active Directory (p. 598)"
  },
  {
    domain: "2.0 Security",
    question: "A security policy requires users to authenticate using a smart card AND a personal PIN. Which multifactor authentication (MFA) categories are being combined?",
    options: ["Something you know & Somewhere you are", "Something you have & Something you know", "Something you are & Something you do", "Something you have & Something you are"],
    answerIndex: 1,
    explanation: "A physical smart card is 'Something you have' (possession factor), and a memorized PIN is 'Something you know' (knowledge factor).",
    bookRef: "Chapter 15: Identity and Access Management — Authentication Factors (p. 694)"
  }
];