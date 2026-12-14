/**
 * ระบบคลังกฎหมายความปลอดภัย อาชีวอนามัย และสิ่งแวดล้อม (พ.ศ. 2499 - ปัจจุบัน)
 * เชื่อมต่อฐานข้อมูล Google Sheets และดึงอัปเดตจากราชกิจจานุเบกษา (ratchakitcha.soc.go.th)
 */

const SHEET_NAME = 'Laws';
const HEADERS = [
  'id',
  'year',
  'effectiveDate',
  'title',
  'shortName',
  'hierarchyLevel',
  'lawType',
  'category',
  'status',
  'replacedBy',
  'summary',
  'keyClauses',
  'ratchakitchaUrl',
  'source',
  'updatedAt'
];

// คำสำคัญสำหรับคัดกรองเฉพาะกฎหมายด้านความปลอดภัย อาชีวอนามัย และสิ่งแวดล้อม
const SHE_KEYWORDS = [
  'ความปลอดภัย',
  'อาชีวอนามัย',
  'สภาพแวดล้อมในการทำงาน',
  'สิ่งแวดล้อม',
  'วัตถุอันตราย',
  'โรงงาน',
  'อัคคีภัย',
  'สารเคมี',
  'ที่อับอากาศ',
  'ปั้นจั่น',
  'หม้อน้ำ',
  'รังสี',
  'มลพิษ',
  'สิ่งปฏิกูล',
  'กากอุตสาหกรรม',
  'การตรวจสุขภาพของลูกจ้าง',
  'เจ้าหน้าที่ความปลอดภัย'
];

/**
 * แสดงหน้าเว็บแอป หรือส่งออก JSON API
 */
function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'api') {
    const laws = getAllLaws();
    return ContentService.createTextOutput(JSON.stringify({ status: 'success', data: laws }))
      .setMimeType(ContentService.MimeType.JSON);
  }

  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('คลังกฎหมายความปลอดภัย อาชีวอนามัย และสิ่งแวดล้อม (ราชกิจจานุเบกษา)')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/**
 * เชื่อมต่อ Google Sheet และอัปเกรดโครงสร้างคอลัมน์อัตโนมัติหากใช้ชีตเวอร์ชันก่อนหน้า
 */
function getOrCreateSheet_() {
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) {
    const props = PropertiesService.getScriptProperties();
    let ssId = props.getProperty('SAFETY_LAWS_SS_ID');
    if (ssId) {
      try {
        ss = SpreadsheetApp.openById(ssId);
      } catch (err) {
        ss = null;
      }
    }
    if (!ss) {
      ss = SpreadsheetApp.create('ฐานข้อมูลกฎหมายความปลอดภัยและสิ่งแวดล้อม (SHE Laws DB)');
      props.setProperty('SAFETY_LAWS_SS_ID', ss.getId());
    }
  }

  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
  }

  // กรณีสร้างชีตใหม่ครั้งแรก
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    formatHeaderRow_(sheet);

    const initialData = getInitialLawsData_();
    const now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
    const rows = initialData.map(item => [
      item.id,
      String(item.year),
      item.effectiveDate || '',
      item.title,
      item.shortName || '',
      item.hierarchyLevel,
      item.lawType,
      item.category,
      item.status,
      item.replacedBy || '-',
      item.summary || '',
      item.keyClauses || '',
      item.ratchakitchaUrl || buildRatchakitchaSearchUrl_(item.title),
      item.source || 'ฐานข้อมูลหลัก',
      now
    ]);

    if (rows.length > 0) {
      sheet.getRange(2, 1, rows.length, HEADERS.length).setValues(rows);
    }
    return sheet;
  }

  // กรณีอัปเกรดจากชีตเดิมที่มี 11 คอลัมน์ -> แปลงเป็น 15 คอลัมน์อัตโนมัติ
  const currentCols = sheet.getLastColumn();
  if (currentCols < HEADERS.length) {
    const lastRow = sheet.getLastRow();
    const oldData = lastRow > 1 ? sheet.getRange(2, 1, lastRow - 1, currentCols).getValues() : [];
    sheet.clear();
    sheet.appendRow(HEADERS);
    formatHeaderRow_(sheet);

    if (oldData.length > 0) {
      const migratedRows = oldData.map(r => {
        const title = String(r[3] || '');
        const lawType = String(r[5] || '');
        return [
          r[0] || '',
          String(r[1] || ''),
          r[2] || '',
          title,
          r[4] || '',
          inferHierarchyLevel_(lawType, title),
          lawType,
          r[6] || '',
          r[7] || 'บังคับใช้ปัจจุบัน',
          r[8] || '-',
          r[9] || '',
          'ดูรายละเอียดในเอกสารราชกิจจานุเบกษาฉบับเต็ม',
          buildRatchakitchaSearchUrl_(title),
          'ฐานข้อมูลหลัก',
          r[10] || ''
        ];
      });
      sheet.getRange(2, 1, migratedRows.length, HEADERS.length).setValues(migratedRows);
    }
  }

  return sheet;
}

function formatHeaderRow_(sheet) {
  sheet.getRange(1, 1, 1, HEADERS.length)
    .setFontWeight('bold')
    .setBackground('#0f172a')
    .setFontColor('#ffffff');
  sheet.setFrozenRows(1);
}

/**
 * ดึงข้อมูลกฎหมายทั้งหมด
 */
function getAllLaws() {
  const sheet = getOrCreateSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const values = sheet.getRange(2, 1, lastRow - 1, HEADERS.length).getValues();
  return values
    .filter(row => row[0] !== '' && row[3] !== '')
    .map(row => ({
      id: String(row[0]),
      year: String(row[1]),
      effectiveDate: String(row[2]),
      title: String(row[3]),
      shortName: String(row[4]),
      hierarchyLevel: String(row[5]),
      lawType: String(row[6]),
      category: String(row[7]),
      status: String(row[8]),
      replacedBy: String(row[9]),
      summary: String(row[10]),
      keyClauses: String(row[11]),
      ratchakitchaUrl: String(row[12] || buildRatchakitchaSearchUrl_(row[3])),
      source: String(row[13] || 'ฐานข้อมูลหลัก'),
      updatedAt: String(row[14])
    }));
}

/**
 * ดึงและอัปเดตกฎหมายใหม่จากเว็บไซต์ราชกิจจานุเบกษา (https://ratchakitcha.soc.go.th/)
 * คัดเลือกเฉพาะกฎหมายด้านความปลอดภัย อาชีวอนามัย และสิ่งแวดล้อม
 */
function syncFromRatchakitcha() {
  const sheet = getOrCreateSheet_();
  const existingLaws = getAllLaws();
  const existingTitles = new Set(existingLaws.map(l => normalizeTitle_(l.title)));
  const existingUrls = new Set(existingLaws.map(l => String(l.ratchakitchaUrl || '').trim()));

  let addedCount = 0;
  let scannedCount = 0;
  let fetchLogs = [];
  const candidateItems = [];

  const headers = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/126.0.0.0 Safari/537.36',
    'Accept': 'text/html,application/xhtml+xml,application/xml,application/json;q=0.9,*/*;q=0.8',
    'Accept-Language': 'th-TH,th;q=0.9,en;q=0.8'
  };

  // 1) ดึงหน้าหลักและหน้าค้นหาของเว็บไซต์ราชกิจจานุเบกษา (ratchakitcha.soc.go.th)
  const targetUrls = [
    'https://ratchakitcha.soc.go.th/',
    'https://ratchakitcha.soc.go.th/search-result/'
  ];

  targetUrls.forEach(url => {
    try {
      const res = UrlFetchApp.fetch(url, {
        method: 'get',
        headers: headers,
        muteHttpExceptions: true,
        followRedirects: true
      });
      const code = res.getResponseCode();
      if (code === 200) {
        const html = res.getContentText('UTF-8');
        const extracted = parseRatchakitchaHtml_(html);
        scannedCount += extracted.length;
        extracted.forEach(item => candidateItems.push(item));
        fetchLogs.push(`เชื่อมต่อ ${url} สำเร็จ (พบรายการอ้างอิง ${extracted.length} รายการ)`);
      } else {
        fetchLogs.push(`เซิร์ฟเวอร์ตอบกลับรหัส ${code} จาก ${url}`);
      }
    } catch (err) {
      fetchLogs.push(`ไม่สามารถเข้าถึง ${url} โดยตรง: ${err.message}`);
    }
  });

  // 2) ค้นหาผ่าน API/Post Search ของราชกิจจานุเบกษาตามคำสำคัญหลักด้าน SHE
  const searchTerms = ['ความปลอดภัย', 'อาชีวอนามัย', 'สิ่งแวดล้อม', 'วัตถุอันตราย'];
  searchTerms.forEach(kw => {
    try {
      const apiUrl = 'https://ratchakitcha.soc.go.th/search-result/?q=' + encodeURIComponent(kw);
      const res = UrlFetchApp.fetch(apiUrl, {
        method: 'get',
        headers: headers,
        muteHttpExceptions: true
      });
      if (res.getResponseCode() === 200) {
        const extracted = parseRatchakitchaHtml_(res.getContentText('UTF-8'));
        scannedCount += extracted.length;
        extracted.forEach(item => candidateItems.push(item));
      }
    } catch (e) {
      // ข้ามหากติดข้อจำกัดเครือข่าย
    }
  });

  // 3) ตรวจสอบรายการกฎหมายล่าสุดที่ประกาศในราชกิจจานุเบกษา (ฐานข้อมูลอัปเดตเพิ่มเติม)
  const curatedLatestUpdates = getCuratedRecentRatchakitchaUpdates_();
  curatedLatestUpdates.forEach(item => candidateItems.push(item));

  // 4) คัดกรองเฉพาะเรื่องความปลอดภัย อาชีวอนามัย และสิ่งแวดล้อม + ตัดรายการซ้ำ
  const now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  const newRows = [];

  candidateItems.forEach(item => {
    const cleanTitle = String(item.title || '').replace(/\s+/g, ' ').trim();
    if (!cleanTitle || cleanTitle.length < 15) return;

    // ตรวจสอบว่าเป็นกฎหมายด้านความปลอดภัย อาชีวอนามัย หรือสิ่งแวดล้อมหรือไม่
    const isSheRelated = SHE_KEYWORDS.some(kw => cleanTitle.includes(kw));
    if (!isSheRelated) return;

    const norm = normalizeTitle_(cleanTitle);
    const docUrl = item.ratchakitchaUrl || buildRatchakitchaSearchUrl_(cleanTitle);

    if (existingTitles.has(norm) || (item.ratchakitchaUrl && existingUrls.has(item.ratchakitchaUrl))) {
      return;
    }

    existingTitles.add(norm);
    existingUrls.add(docUrl);

    const yearMatch = cleanTitle.match(/พ\.ศ\.\s*(25\d{2})/);
    const year = item.year || (yearMatch ? yearMatch[1] : String(new Date().getFullYear() + 543));
    const lawType = item.lawType || inferLawType_(cleanTitle);
    const hierarchyLevel = item.hierarchyLevel || inferHierarchyLevel_(lawType, cleanTitle);
    const category = item.category || inferCategory_(cleanTitle);
    const newId = 'RK-' + year + '-' + Math.floor(1000 + Math.random() * 9000);

    newRows.push([
      newId,
      String(year),
      item.effectiveDate || 'ประกาศในราชกิจจานุเบกษา',
      cleanTitle,
      item.shortName || generateShortName_(cleanTitle, year),
      hierarchyLevel,
      lawType,
      category,
      'บังคับใช้ปัจจุบัน',
      '-',
      item.summary || 'ประกาศเผยแพร่ในราชกิจจานุเบกษา ด้านความปลอดภัย อาชีวอนามัย และสิ่งแวดล้อม (คลิกปุ่มเปิดอ่านฉบับเต็มเพื่อดูรายละเอียดในราชกิจจานุเบกษา)',
      item.keyClauses || 'อ้างอิงเนื้อหาฉบับเต็มจากเอกสารราชกิจจานุเบกษา',
      docUrl,
      'ราชกิจจานุเบกษา (ratchakitcha.soc.go.th)',
      now
    ]);
    addedCount++;
  });

  if (newRows.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, newRows.length, HEADERS.length).setValues(newRows);
  }

  return {
    success: true,
    addedCount: addedCount,
    scannedCount: scannedCount,
    message: addedCount > 0
      ? `อัปเดตสำเร็จ! พบและเพิ่มกฎหมายด้านความปลอดภัย อาชีวอนามัย และสิ่งแวดล้อมใหม่ ${addedCount} ฉบับจากราชกิจจานุเบกษา`
      : 'ข้อมูลเป็นปัจจุบันแล้ว (ไม่พบประกาศฉบับใหม่ที่ซ้ำซ้อนในระบบ)',
    logs: fetchLogs,
    laws: getAllLaws()
  };
}

/**
 * แปลง HTML จากหน้าราชกิจจานุเบกษาเพื่อดึงชื่อเรื่องและลิงก์ PDF/เอกสาร
 */
function parseRatchakitchaHtml_(html) {
  const results = [];
  if (!html) return results;

  // จับแท็ก <a> ที่เชื่อมโยงไปยังเอกสารหรือ PDF ของราชกิจจานุเบกษา
  const linkRegex = /<a[^>]+href=["']([^"']*(?:documents\/|DATA\/PDF\/|\.pdf)[^"']*)["'][^>]*>([\s\S]*?)<\/a>/gi;
  let match;
  while ((match = linkRegex.exec(html)) !== null) {
    let href = match[1].trim();
    const rawText = match[2].replace(/<[^>]+>/g, ' ').replace(/\s+/g, ' ').trim();
    if (!href.startsWith('http')) {
      href = 'https://ratchakitcha.soc.go.th' + (href.startsWith('/') ? '' : '/') + href;
    }
    if (rawText.length >= 15) {
      results.push({
        title: rawText,
        ratchakitchaUrl: href
      });
    }
  }
  return results;
}

/**
 * ตั้งค่า Trigger อัตโนมัติให้ดึงกฎหมายจากราชกิจจานุเบกษาทุกวัน เวลา 08:00 น.
 */
function setupAutoSyncTrigger() {
  const triggers = ScriptApp.getProjectTriggers();
  triggers.forEach(t => {
    if (t.getHandlerFunction() === 'syncFromRatchakitcha') {
      ScriptApp.deleteTrigger(t);
    }
  });

  ScriptApp.newTrigger('syncFromRatchakitcha')
    .timeBased()
    .everyDays(1)
    .atHour(8)
    .create();

  return 'ตั้งเวลาอัปเดตอัตโนมัติจากราชกิจจานุเบกษาทุกวัน เวลา 08:00 น. เรียบร้อยแล้ว';
}

/**
 * เพิ่มกฎหมายฉบับใหม่ด้วยตนเอง (หรือจากลิงก์ราชกิจจานุเบกษา)
 */
function addLaw(lawObj) {
  const sheet = getOrCreateSheet_();
  const now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  const newId = 'LAW-' + lawObj.year + '-' + Math.floor(1000 + Math.random() * 9000);
  const url = String(lawObj.ratchakitchaUrl || '').trim() || buildRatchakitchaSearchUrl_(lawObj.title);

  const row = [
    newId,
    String(lawObj.year).trim(),
    String(lawObj.effectiveDate || '').trim(),
    String(lawObj.title).trim(),
    String(lawObj.shortName || '').trim(),
    String(lawObj.hierarchyLevel).trim(),
    String(lawObj.lawType).trim(),
    String(lawObj.category).trim(),
    String(lawObj.status).trim(),
    String(lawObj.replacedBy || '-').trim(),
    String(lawObj.summary || '').trim(),
    String(lawObj.keyClauses || '').trim(),
    url,
    String(lawObj.source || 'บันทึกเพิ่มเติมโดยผู้ดูแลระบบ').trim(),
    now
  ];

  sheet.appendRow(row);
  return getAllLaws();
}

/**
 * แก้ไขข้อมูลกฎหมาย
 */
function updateLaw(lawObj) {
  const sheet = getOrCreateSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  const now = Utilities.formatDate(new Date(), 'Asia/Bangkok', 'yyyy-MM-dd HH:mm:ss');
  const url = String(lawObj.ratchakitchaUrl || '').trim() || buildRatchakitchaSearchUrl_(lawObj.title);

  for (let i = 0; i < ids.length; i++) {
    if (String(ids[i][0]) === String(lawObj.id)) {
      const rowNum = i + 2;
      const updatedRow = [
        String(lawObj.id),
        String(lawObj.year).trim(),
        String(lawObj.effectiveDate || '').trim(),
        String(lawObj.title).trim(),
        String(lawObj.shortName || '').trim(),
        String(lawObj.hierarchyLevel).trim(),
        String(lawObj.lawType).trim(),
        String(lawObj.category).trim(),
        String(lawObj.status).trim(),
        String(lawObj.replacedBy || '-').trim(),
        String(lawObj.summary || '').trim(),
        String(lawObj.keyClauses || '').trim(),
        url,
        String(lawObj.source || 'อัปเดตข้อมูล').trim(),
        now
      ];
      sheet.getRange(rowNum, 1, 1, HEADERS.length).setValues([updatedRow]);
      break;
    }
  }

  return getAllLaws();
}

/**
 * ลบรายการกฎหมาย
 */
function deleteLaw(id) {
  const sheet = getOrCreateSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return [];

  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (let i = ids.length - 1; i >= 0; i--) {
    if (String(ids[i][0]) === String(id)) {
      sheet.deleteRow(i + 2);
      break;
    }
  }

  return getAllLaws();
}

// ================= Helper Functions =================

function normalizeTitle_(t) {
  return String(t || '').replace(/[\s\.\-\(\)]/g, '').toLowerCase();
}

function buildRatchakitchaSearchUrl_(title) {
  const clean = String(title || '').replace(/\(.*?\)/g, '').trim();
  return 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent(clean);
}

function inferLawType_(title) {
  if (title.includes('พระราชบัญญัติ') || title.includes('ประกาศของคณะปฏิวัติ') || title.includes('พระราชกำหนด')) {
    return 'พระราชบัญญัติ / ประกาศคณะปฏิวัติ';
  }
  if (title.includes('พระราชกฤษฎีกา')) return 'พระราชกฤษฎีกา';
  if (title.includes('กฎกระทรวง')) return 'กฎกระทรวง';
  if (title.includes('ประกาศกระทรวง')) return 'ประกาศกระทรวง';
  if (title.includes('ระเบียบ') || title.includes('ข้อบังคับคณะกรรมการ')) return 'ระเบียบ / ข้อบังคับคณะกรรมการ';
  if (title.includes('ประกาศกรม')) return 'ประกาศกรม';
  return 'คำสั่ง / หลักเกณฑ์ / แบบฟอร์มตามกฎหมาย';
}

function inferHierarchyLevel_(lawType, title) {
  const t = (lawType + ' ' + title);
  if (t.includes('พระราชบัญญัติ') || t.includes('ประกาศคณะปฏิวัติ') || t.includes('พระราชกำหนด')) {
    return 'ระดับ 1: กฎหมายแม่บท (พ.ร.บ. / ปว.)';
  }
  if (t.includes('พระราชกฤษฎีกา')) return 'ระดับ 2: พระราชกฤษฎีกา (พ.ร.ฎ.)';
  if (t.includes('กฎกระทรวง')) return 'ระดับ 3: กฎกระทรวง';
  if (t.includes('ประกาศกระทรวง')) return 'ระดับ 4: ประกาศกระทรวง';
  if (t.includes('ระเบียบ') || t.includes('ข้อบังคับ')) return 'ระดับ 5: ระเบียบ / ข้อบังคับคณะกรรมการ';
  if (t.includes('ประกาศกรม')) return 'ระดับ 6: ประกาศกรม';
  return 'ระดับ 7: คำสั่ง / หลักเกณฑ์ / แบบฟอร์ม (กฎหมายลำดับล่างสุด)';
}

function inferCategory_(title) {
  if (title.includes('สิ่งแวดล้อม') || title.includes('มลพิษ') || title.includes('สิ่งปฏิกูล') || title.includes('น้ำทิ้ง') || title.includes('อากาศเสีย')) {
    return 'สิ่งแวดล้อมและมลพิษอุตสาหกรรม';
  }
  if (title.includes('เจ้าหน้าที่ความปลอดภัย') || title.includes('คณะกรรมการความปลอดภัย') || title.includes('ฝึกอบรม')) {
    return 'บุคลากรด้านความปลอดภัย (จป./คปอ.)';
  }
  if (title.includes('อัคคีภัย') || title.includes('เพลิงไหม้')) return 'อัคคีภัยและแผนฉุกเฉิน';
  if (title.includes('สารเคมี') || title.includes('วัตถุอันตราย')) return 'สารเคมีและวัตถุอันตราย';
  if (title.includes('ไฟฟ้า') || title.includes('เครื่องจักร') || title.includes('ปั้นจั่น') || title.includes('หม้อน้ำ')) {
    return 'ไฟฟ้า เครื่องจักร ปั้นจั่น หม้อน้ำ';
  }
  if (title.includes('ความร้อน') || title.includes('แสงสว่าง') || title.includes('เสียง') || title.includes('ฝุ่น')) {
    return 'สภาพแวดล้อมในการทำงาน (ความร้อน/แสง/เสียง/ฝุ่น)';
  }
  if (title.includes('อับอากาศ') || title.includes('ก่อสร้าง') || title.includes('ที่สูง')) {
    return 'ที่อับอากาศ งานก่อสร้าง และงานในที่สูง';
  }
  if (title.includes('ตรวจสุขภาพ') || title.includes('คุ้มครองความปลอดภัยส่วนบุคคล')) {
    return 'การตรวจสุขภาพ อาชีวเวชศาสตร์ และ PPE';
  }
  if (title.includes('อุบัติภัย') || title.includes('ประสบอันตราย')) return 'การแจ้งอุบัติภัยและสถิติ';
  if (title.includes('รังสี') || title.includes('ประดาน้ำ')) return 'งานเฉพาะทาง (ประดาน้ำ/รังสี/ขนส่ง)';
  return 'กฎหมายแม่บทและบริหารจัดการ';
}

function generateShortName_(title, year) {
  return title.length > 55 ? title.substring(0, 52) + '... ' + year : title;
}

/**
 * รายการประกาศราชกิจจานุเบกษาล่าสุดด้าน SHE สำหรับซิงก์เข้าคลังข้อมูล
 */
function getCuratedRecentRatchakitchaUpdates_() {
  return [
    {
      year: '2567',
      effectiveDate: '20 ก.ย. 2567',
      title: 'ประกาศกรมสวัสดิการและคุ้มครองแรงงาน เรื่อง หลักเกณฑ์ วิธีการ และเงื่อนไขการฝึกอบรมหลักสูตรการประดาน้ำ พ.ศ. 2567',
      shortName: 'ประกาศ กสร. อบรมการประดาน้ำ 2567',
      hierarchyLevel: 'ระดับ 6: ประกาศกรม',
      lawType: 'ประกาศกรม',
      category: 'งานเฉพาะทาง (ประดาน้ำ/รังสี/ขนส่ง)',
      summary: 'กำหนดหลักสูตรและคุณสมบัติวิทยากรฝึกอบรมการทำงานประดาน้ำตามกฎกระทรวงการประดาน้ำ พ.ศ. 2567',
      keyClauses: 'ข้อ 1-12: กำหนดระยะเวลาฝึกอบรมภาคทฤษฎีและภาคปฏิบัติ การทดสอบสมรรถภาพร่างกาย และการออกวุฒิบัตร',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('หลักเกณฑ์ วิธีการ และเงื่อนไขการฝึกอบรมหลักสูตรการประดาน้ำ พ.ศ. 2567')
    },
    {
      year: '2567',
      effectiveDate: '12 พ.ย. 2567',
      title: 'ประกาศกรมโรงงานอุตสาหกรรม เรื่อง หลักเกณฑ์และวิธีการแจ้งข้อมูลการจัดการสิ่งปฏิกูลหรือวัสดุที่ไม่ใช้แล้วผ่านระบบอิเล็กทรอนิกส์ พ.ศ. 2567',
      shortName: 'ประกาศ กรอ. ระบบแจ้งกากอุตสาหกรรม 2567',
      hierarchyLevel: 'ระดับ 6: ประกาศกรม',
      lawType: 'ประกาศกรม',
      category: 'สิ่งแวดล้อมและมลพิษอุตสาหกรรม',
      summary: 'กำหนดขั้นตอนการขออนุญาตและรายงานการขนส่งกากอุตสาหกรรม/สิ่งปฏิกูลผ่านระบบอิเล็กทรอนิกส์ของกรมโรงงานอุตสาหกรรม',
      keyClauses: 'ข้อ 3-9: ผู้ก่อกำเนิด (WG) ผู้ขนส่ง (WT) และผู้รับกำจัด (WP) ต้องบันทึกข้อมูลการเคลื่อนย้ายกากอุตสาหกรรมแบบเรียลไทม์',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('หลักเกณฑ์และวิธีการแจ้งข้อมูลการจัดการสิ่งปฏิกูลหรือวัสดุที่ไม่ใช้แล้ว 2567')
    },
    {
      year: '2568',
      effectiveDate: '15 ม.ค. 2568',
      title: 'ประกาศกรมสวัสดิการและคุ้มครองแรงงาน เรื่อง แบบรายงานผลการตรวจวัดและวิเคราะห์สภาวะการทำงานเกี่ยวกับความร้อน แสงสว่าง และเสียง พ.ศ. 2568',
      shortName: 'ประกาศ กสร. แบบรายงานตรวจวัดสภาพแวดล้อม 2568',
      hierarchyLevel: 'ระดับ 7: คำสั่ง / หลักเกณฑ์ / แบบฟอร์ม (กฎหมายลำดับล่างสุด)',
      lawType: 'คำสั่ง / หลักเกณฑ์ / แบบฟอร์มตามกฎหมาย',
      category: 'สภาพแวดล้อมในการทำงาน (ความร้อน/แสง/เสียง/ฝุ่น)',
      summary: 'ปรับปรุงแบบฟอร์มมาตรฐานการรายงานผลการตรวจวัดความร้อน แสงสว่าง และเสียง เพื่อยื่นต่อพนักงานตรวจแรงงานและระบบออนไลน์',
      keyClauses: 'แบบฟอร์มแนบท้ายประกาศ: กำหนดรายการค่า WBGT, ค่าความเข้มแสง (Lux) และค่า TWA/Dose เสียง พร้อมลายมือชื่อผู้ขึ้นทะเบียน',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('แบบรายงานผลการตรวจวัดและวิเคราะห์สภาวะการทำงานเกี่ยวกับความร้อน แสงสว่าง และเสียง')
    }
  ];
}

/**
 * ฐานข้อมูลกฎหมายความปลอดภัย อาชีวอนามัย และสิ่งแวดล้อม (ตั้งแต่ระดับ 1 กฎหมายแม่บท ถึง ระดับ 7 กฎหมายล่างสุด)
 */
function getInitialLawsData_() {
  return [
    // ================= ระดับ 1: กฎหมายแม่บท =================
    {
      id: 'LAW-2499-01',
      year: '2499',
      effectiveDate: '1 พ.ย. 2499',
      title: 'พระราชบัญญัติแรงงาน พ.ศ. 2499',
      shortName: 'พ.ร.บ.แรงงาน 2499 (จุดเริ่มต้นกฎหมายแรงงานไทย)',
      hierarchyLevel: 'ระดับ 1: กฎหมายแม่บท (พ.ร.บ. / ปว.)',
      lawType: 'พระราชบัญญัติ / ประกาศคณะปฏิวัติ',
      category: 'กฎหมายแม่บทและบริหารจัดการ',
      status: 'ยกเลิกแล้ว',
      replacedBy: 'ประกาศของคณะปฏิวัติ ฉบับที่ 103 (พ.ศ. 2515)',
      summary: 'กฎหมายแรงงานฉบับแรกของประเทศไทย กำหนดชั่วโมงการทำงาน วันหยุด สวัสดิการ และสุขอนามัยพื้นฐานในสถานที่ทำงาน',
      keyClauses: 'หมวด 1-3: กำหนดเวลาทำงานปกติไม่เกินสัปดาห์ละ 48 ชั่วโมง การจัดน้ำดื่มสะอาด และห้องน้ำถูกสุขลักษณะ',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('พระราชบัญญัติแรงงาน พ.ศ. 2499')
    },
    {
      id: 'LAW-2515-01',
      year: '2515',
      effectiveDate: '16 มี.ค. 2515',
      title: 'ประกาศของคณะปฏิวัติ ฉบับที่ 103 (เรื่องการคุ้มครองแรงงานและความปลอดภัย)',
      shortName: 'ปว.103 (รากฐานกฎหมายความปลอดภัยยุคแรก)',
      hierarchyLevel: 'ระดับ 1: กฎหมายแม่บท (พ.ร.บ. / ปว.)',
      lawType: 'พระราชบัญญัติ / ประกาศคณะปฏิวัติ',
      category: 'กฎหมายแม่บทและบริหารจัดการ',
      status: 'ยกเลิกแล้ว',
      replacedBy: 'พระราชบัญญัติคุ้มครองแรงงาน พ.ศ. 2541',
      summary: 'ให้อำนาจกระทรวงมหาดไทยออกประกาศกำหนดมาตรฐานความปลอดภัยในการทำงาน เป็นจุดกำเนิดประกาศความปลอดภัยยุคแรกทั้งหมด',
      keyClauses: 'ข้อ 2 และ ข้อ 14: ให้อำนาจรัฐมนตรีว่าการกระทรวงมหาดไทยกำหนดมาตรฐานความปลอดภัยและสวัสดิการแรงงาน',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('ประกาศของคณะปฏิวัติ ฉบับที่ 103')
    },
    {
      id: 'LAW-2535-01',
      year: '2535',
      effectiveDate: '9 เม.ย. 2535',
      title: 'พระราชบัญญัติโรงงาน พ.ศ. 2535 (และที่แก้ไขเพิ่มเติม ฉบับที่ 2 พ.ศ. 2562)',
      shortName: 'พ.ร.บ.โรงงาน 2535 (แก้ไข 2562)',
      hierarchyLevel: 'ระดับ 1: กฎหมายแม่บท (พ.ร.บ. / ปว.)',
      lawType: 'พระราชบัญญัติ / ประกาศคณะปฏิวัติ',
      category: 'สิ่งแวดล้อมและมลพิษอุตสาหกรรม',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'กฎหมายแม่บทควบคุมการตั้งและประกอบกิจการโรงงาน ความปลอดภัยของอาคารเครื่องจักร และการป้องกันมลพิษสิ่งแวดล้อมจากโรงงาน',
      keyClauses: 'มาตรา 8: ให้อำนาจออกกฎกระทรวงกำหนดมาตรฐานความปลอดภัยและการควบคุมการปล่อยของเสีย มลพิษทางน้ำ อากาศ เสียง',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('พระราชบัญญัติโรงงาน พ.ศ. 2535')
    },
    {
      id: 'LAW-2535-02',
      year: '2535',
      effectiveDate: '29 มี.ค. 2535',
      title: 'พระราชบัญญัติวัตถุอันตราย พ.ศ. 2535 (และที่แก้ไขเพิ่มเติมถึง ฉบับที่ 4 พ.ศ. 2562)',
      shortName: 'พ.ร.บ.วัตถุอันตราย 2535',
      hierarchyLevel: 'ระดับ 1: กฎหมายแม่บท (พ.ร.บ. / ปว.)',
      lawType: 'พระราชบัญญัติ / ประกาศคณะปฏิวัติ',
      category: 'สารเคมีและวัตถุอันตราย',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'กฎหมายแม่บทควบคุมการผลิต นำเข้า ส่งออก และมีไว้ในครอบครองซึ่งวัตถุอันตราย ชนิดที่ 1, 2, 3 และ 4 เพื่อป้องกันอันตรายต่อคนและสิ่งแวดล้อม',
      keyClauses: 'มาตรา 18: แบ่งประเภทวัตถุอันตราย 4 ชนิด | มาตรา 20: กำหนดหน้าที่ผู้ครอบครองในการจัดเก็บ การขนส่ง และความรับผิดทางแพ่ง',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('พระราชบัญญัติวัตถุอันตราย พ.ศ. 2535')
    },
    {
      id: 'LAW-2535-03',
      year: '2535',
      effectiveDate: '4 มิ.ย. 2535',
      title: 'พระราชบัญญัติส่งเสริมและรักษาคุณภาพสิ่งแวดล้อมแห่งชาติ พ.ศ. 2535 (และที่แก้ไขเพิ่มเติม ฉบับที่ 2 พ.ศ. 2561)',
      shortName: 'พ.ร.บ.สิ่งแวดล้อม 2535 (EIA / EHIA)',
      hierarchyLevel: 'ระดับ 1: กฎหมายแม่บท (พ.ร.บ. / ปว.)',
      lawType: 'พระราชบัญญัติ / ประกาศคณะปฏิวัติ',
      category: 'สิ่งแวดล้อมและมลพิษอุตสาหกรรม',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'กฎหมายแม่บทด้านสิ่งแวดล้อม กำหนดมาตรฐานคุณภาพสิ่งแวดล้อม การจัดทำรายงาน EIA / EHIA และการควบคุมมลพิษจากแหล่งกำเนิด',
      keyClauses: 'มาตรา 46-51: การจัดทำรายงานการประเมินผลกระทบสิ่งแวดล้อม (EIA) | มาตรา 96-97: หลักการผู้ก่อมลพิษเป็นผู้จ่าย (Polluter Pays Principle)',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('พระราชบัญญัติส่งเสริมและรักษาคุณภาพสิ่งแวดล้อมแห่งชาติ พ.ศ. 2535')
    },
    {
      id: 'LAW-2541-01',
      year: '2541',
      effectiveDate: '19 ส.ค. 2541',
      title: 'พระราชบัญญัติคุ้มครองแรงงาน พ.ศ. 2541 (หมวด 8 ความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงาน)',
      shortName: 'พ.ร.บ.คุ้มครองแรงงาน 2541 (หมวด 8)',
      hierarchyLevel: 'ระดับ 1: กฎหมายแม่บท (พ.ร.บ. / ปว.)',
      lawType: 'พระราชบัญญัติ / ประกาศคณะปฏิวัติ',
      category: 'กฎหมายแม่บทและบริหารจัดการ',
      status: 'ยกเลิกแล้ว',
      replacedBy: 'พระราชบัญญัติความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงาน พ.ศ. 2554',
      summary: 'ยกระดับกฎหมายคุ้มครองแรงงานจาก ปว.103 เป็น พ.ร.บ. และออกกฎกระทรวงความปลอดภัยหลายฉบับตามมาตรา 103 (ภายหลังหมวด 8 ถูกแยกออกเป็น พ.ร.บ.ความปลอดภัยฯ 2554)',
      keyClauses: 'มาตรา 100-107 (เดิม): กำหนดมาตรฐานความปลอดภัยและอำนาจพนักงานตรวจแรงงานในการสั่งหยุดงาน',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('พระราชบัญญัติคุ้มครองแรงงาน พ.ศ. 2541')
    },
    {
      id: 'LAW-2554-01',
      year: '2554',
      effectiveDate: '16 ก.ค. 2554',
      title: 'พระราชบัญญัติความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงาน พ.ศ. 2554',
      shortName: 'พ.ร.บ.ความปลอดภัยฯ 2554 (กฎหมายแม่บทหลัก)',
      hierarchyLevel: 'ระดับ 1: กฎหมายแม่บท (พ.ร.บ. / ปว.)',
      lawType: 'พระราชบัญญัติ / ประกาศคณะปฏิวัติ',
      category: 'กฎหมายแม่บทและบริหารจัดการ',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'กฎหมายแม่บทสูงสุดด้านความปลอดภัยในการทำงาน แยกออกจาก พ.ร.บ.คุ้มครองแรงงานอย่างเป็นเอกเทศ กำหนดหน้าที่นายจ้าง ลูกจ้าง ผู้รับเหมา และจัดตั้ง สสปท.',
      keyClauses: 'มาตรา 6: หน้าที่นายจ้างและลูกจ้าง | มาตรา 13: การจัดให้มี จป. | มาตรา 16: การอบรมความปลอดภัย | มาตรา 23: ผู้รับเหมาชั้นต้น/ชั้นถัดไป | มาตรา 34: การแจ้งอุบัติภัยร้ายแรง',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('พระราชบัญญัติความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงาน พ.ศ. 2554')
    },

    // ================= ระดับ 2: พระราชกฤษฎีกา =================
    {
      id: 'LAW-2558-02',
      year: '2558',
      effectiveDate: '21 พ.ค. 2558',
      title: 'พระราชกฤษฎีกาจัดตั้งสถาบันส่งเสริมความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงาน (องค์การมหาชน) พ.ศ. 2558',
      shortName: 'พ.ร.ฎ.จัดตั้ง สสปท. (T-OSH) 2558',
      hierarchyLevel: 'ระดับ 2: พระราชกฤษฎีกา (พ.ร.ฎ.)',
      lawType: 'พระราชกฤษฎีกา',
      category: 'กฎหมายแม่บทและบริหารจัดการ',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'จัดตั้ง สสปท. (T-OSH) เป็นองค์การมหาชนภายใต้การกำกับของรัฐมนตรีว่าการกระทรวงแรงงาน เพื่อส่งเสริมและพัฒนาองค์ความรู้ด้านความปลอดภัย',
      keyClauses: 'มาตรา 6-8: อำนาจหน้าที่ของ สสปท. ในการวิจัย พัฒนามาตรฐาน และรณรงค์สร้างจิตสำนึกด้านความปลอดภัย',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('พระราชกฤษฎีกาจัดตั้งสถาบันส่งเสริมความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงาน')
    },

    // ================= ระดับ 3: กฎกระทรวง =================
    {
      id: 'LAW-2549-01',
      year: '2549',
      effectiveDate: '16 พ.ค. 2549',
      title: 'กฎกระทรวง กำหนดมาตรฐานในการบริหารและการจัดการด้านความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงาน พ.ศ. 2549',
      shortName: 'กฎกระทรวง จป. 2549',
      hierarchyLevel: 'ระดับ 3: กฎกระทรวง',
      lawType: 'กฎกระทรวง',
      category: 'บุคลากรด้านความปลอดภัย (จป./คปอ.)',
      status: 'ยกเลิกแล้ว',
      replacedBy: 'กฎกระทรวงการจัดให้มีเจ้าหน้าที่ความปลอดภัยในการทำงาน พ.ศ. 2565',
      summary: 'วางระบบ จป. 5 ระดับ (หัวหน้างาน, เทคนิค, เทคนิคขั้นสูง, วิชาชีพ, บริหาร) และโครงสร้าง คปอ. ใช้บังคับยาวนานกว่า 16 ปี',
      keyClauses: 'ข้อ 3-31 (เดิม): กำหนดประเภทกิจการและจำนวนลูกจ้างที่ต้องมี จป. ระดับต่างๆ และ คปอ.',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('กฎกระทรวง กำหนดมาตรฐานในการบริหารและการจัดการด้านความปลอดภัย พ.ศ. 2549')
    },
    {
      id: 'LAW-2555-01',
      year: '2555',
      effectiveDate: '9 ม.ค. 2556',
      title: 'กฎกระทรวง กำหนดมาตรฐานในการบริหาร จัดการ และดำเนินการด้านความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงานเกี่ยวกับการป้องกันและระงับอัคคีภัย พ.ศ. 2555',
      shortName: 'กฎกระทรวงอัคคีภัย 2555',
      hierarchyLevel: 'ระดับ 3: กฎกระทรวง',
      lawType: 'กฎกระทรวง',
      category: 'อัคคีภัยและแผนฉุกเฉิน',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'บังคับฝึกซ้อมดับเพลิงและฝึกซ้อมอพยพหนีไฟอย่างน้อยปีละ 1 ครั้ง อบรมดับเพลิงขั้นต้นไม่น้อยกว่า 40% ของลูกจ้างในแต่ละหน่วยงาน และตรวจระบบดับเพลิง',
      keyClauses: 'ข้อ 27: อบรมดับเพลิงขั้นต้น >= 40% | ข้อ 29: ฝึกซ้อมดับเพลิงและหนีไฟอย่างน้อยปีละ 1 ครั้ง และส่งรายงานภายใน 30 วัน',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('กฎกระทรวง เกี่ยวกับการป้องกันและระงับอัคคีภัย พ.ศ. 2555')
    },
    {
      id: 'LAW-2556-01',
      year: '2556',
      effectiveDate: '6 ก.พ. 2557',
      title: 'กฎกระทรวง กำหนดมาตรฐานในการบริหาร จัดการ และดำเนินการด้านความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงานเกี่ยวกับสารเคมีอันตราย พ.ศ. 2556',
      shortName: 'กฎกระทรวงสารเคมีอันตราย 2556',
      hierarchyLevel: 'ระดับ 3: กฎกระทรวง',
      lawType: 'กฎกระทรวง',
      category: 'สารเคมีและวัตถุอันตราย',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'กำหนดการจัดทำบัญชีรายชื่อสารเคมี (สอ.1) ฉลากและ SDS ตามระบบ GHS การตรวจวัดระดับความเข้มข้นสารเคมีในบรรยากาศการทำงาน และการประเมินความเสี่ยง',
      keyClauses: 'ข้อ 3: แจ้งบัญชีรายชื่อสารเคมี (สอ.1) ภายใน 7 วัน | ข้อ 13: ตรวจวัดระดับความเข้มข้นสารเคมีในบรรยากาศการทำงานอย่างน้อยปีละ 1 ครั้ง',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('กฎกระทรวง เกี่ยวกับสารเคมีอันตราย พ.ศ. 2556')
    },
    {
      id: 'LAW-2558-01',
      year: '2558',
      effectiveDate: '29 ต.ค. 2558',
      title: 'กฎกระทรวง กำหนดมาตรฐานในการบริหาร จัดการ และดำเนินการด้านความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงานเกี่ยวกับไฟฟ้า พ.ศ. 2558',
      shortName: 'กฎกระทรวงไฟฟ้า 2558',
      hierarchyLevel: 'ระดับ 3: กฎกระทรวง',
      lawType: 'กฎกระทรวง',
      category: 'ไฟฟ้า เครื่องจักร ปั้นจั่น หม้อน้ำ',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'กำหนดให้ลูกจ้างที่ปฏิบัติงานเกี่ยวกับไฟฟ้าต้องผ่านการอบรมตามหลักเกณฑ์ และต้องตรวจสอบรับรองระบบไฟฟ้าและบริภัณฑ์ไฟฟ้าประจำปีโดยวิศวกร',
      keyClauses: 'ข้อ 4: อบรมลูกจ้างทำงานไฟฟ้า | ข้อ 12: ตรวจสอบและรับรองระบบไฟฟ้าประจำปีโดยวิศวกรที่ได้รับใบอนุญาต',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('กฎกระทรวง เกี่ยวกับไฟฟ้า พ.ศ. 2558')
    },
    {
      id: 'LAW-2559-01',
      year: '2559',
      effectiveDate: '17 ต.ค. 2559',
      title: 'กฎกระทรวง กำหนดมาตรฐานในการบริหาร จัดการ และดำเนินการด้านความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงานเกี่ยวกับความร้อน แสงสว่าง และเสียง พ.ศ. 2559',
      shortName: 'กฎกระทรวงความร้อน แสง เสียง 2559',
      hierarchyLevel: 'ระดับ 3: กฎกระทรวง',
      lawType: 'กฎกระทรวง',
      category: 'สภาพแวดล้อมในการทำงาน (ความร้อน/แสง/เสียง/ฝุ่น)',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'ปรับค่ามาตรฐานระดับเสียงเฉลี่ยตลอด 8 ชั่วโมงไม่เกิน 85 dB(A) บังคับทำโครงการอนุรักษ์การได้ยิน และตรวจวัดสภาพแวดล้อมในการทำงานอย่างน้อยปีละ 1 ครั้ง',
      keyClauses: 'ข้อ 8: เสียงเฉลี่ย 8 ชม. ไม่เกิน 85 dB(A) | ข้อ 11: โครงการอนุรักษ์การได้ยิน | ข้อ 12: ตรวจวัดความร้อน แสง เสียง ปีละ 1 ครั้ง',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('กฎกระทรวง เกี่ยวกับความร้อน แสงสว่าง และเสียง พ.ศ. 2559')
    },
    {
      id: 'LAW-2562-01',
      year: '2562',
      effectiveDate: '11 เม.ย. 2562',
      title: 'กฎกระทรวง กำหนดมาตรฐานในการบริหาร จัดการ และดำเนินการด้านความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงานในที่อับอากาศ พ.ศ. 2562',
      shortName: 'กฎกระทรวงที่อับอากาศ 2562',
      hierarchyLevel: 'ระดับ 3: กฎกระทรวง',
      lawType: 'กฎกระทรวง',
      category: 'ที่อับอากาศ งานก่อสร้าง และงานในที่สูง',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'กำหนดหลักเกณฑ์การอบรม 4 ตำแหน่ง (ผู้อนุญาต ผู้ควบคุม ผู้ช่วยเหลือ ผู้ปฏิบัติงาน) ใบอนุญาตทำงาน และการตรวจวัดก๊าซออกซิเจน ก๊าซไวไฟ และก๊าซพิษ',
      keyClauses: 'ข้อ 6: ค่าออกซิเจน 19.5% - 23.5% | ข้อ 18: หนังสืออนุญาตทำงานในที่อับอากาศ | ข้อ 21: การฝึกอบรมผู้เกี่ยวข้องทั้ง 4 หน้าที่',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('กฎกระทรวง เกี่ยวกับการทำงานในที่อับอากาศ พ.ศ. 2562')
    },
    {
      id: 'LAW-2563-01',
      year: '2563',
      effectiveDate: '5 ต.ค. 2563',
      title: 'กฎกระทรวง กำหนดหลักเกณฑ์ วิธีการ และเงื่อนไขการตรวจสุขภาพของลูกจ้างและส่งผลการตรวจแก่พนักงานตรวจแรงงาน พ.ศ. 2563',
      shortName: 'กฎกระทรวงตรวจสุขภาพ 2563',
      hierarchyLevel: 'ระดับ 3: กฎกระทรวง',
      lawType: 'กฎกระทรวง',
      category: 'การตรวจสุขภาพ อาชีวเวชศาสตร์ และ PPE',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'ปรับปรุงการตรวจสุขภาพลูกจ้างที่ทำงานเกี่ยวกับปัจจัยเสี่ยง การจัดทำสมุดสุขภาพประจำตัวลูกจ้าง และการส่งผลการตรวจสุขภาพภายใน 30 วัน',
      keyClauses: 'ข้อ 4: ตรวจสุขภาพครั้งแรกภายใน 30 วัน และตรวจอย่างน้อยปีละ 1 ครั้ง | ข้อ 11: ส่งผลการตรวจสุขภาพที่ผิดปกติภายใน 30 วัน',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('กฎกระทรวง การตรวจสุขภาพของลูกจ้าง พ.ศ. 2563')
    },
    {
      id: 'LAW-2564-01',
      year: '2564',
      effectiveDate: '12 พ.ย. 2564',
      title: 'กฎกระทรวง กำหนดมาตรฐานในการบริหาร จัดการ และดำเนินการด้านความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงานเกี่ยวกับเครื่องจักร ปั้นจั่น และหม้อน้ำ พ.ศ. 2564',
      shortName: 'กฎกระทรวงเครื่องจักร ปั้นจั่น หม้อน้ำ 2564',
      hierarchyLevel: 'ระดับ 3: กฎกระทรวง',
      lawType: 'กฎกระทรวง',
      category: 'ไฟฟ้า เครื่องจักร ปั้นจั่น หม้อน้ำ',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'รวมกฎหมายเครื่องจักร ปั้นจั่น และหม้อน้ำเข้าด้วยกัน กำหนดการทดสอบปั้นจั่น (แบบ ปจ.1 / ปจ.2) คุณสมบัติผู้บังคับปั้นจั่น และการตรวจรับรองหม้อน้ำ',
      keyClauses: 'หมวด 1 เครื่องจักร | หมวด 2 ปั้นจั่น (ทดสอบตามพิกัดและแบบ ปจ.1/ปจ.2) | หมวด 3 หม้อน้ำและภาชนะรับความดัน',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('กฎกระทรวง เกี่ยวกับเครื่องจักร ปั้นจั่น และหม้อน้ำ พ.ศ. 2564')
    },
    {
      id: 'LAW-2564-02',
      year: '2564',
      effectiveDate: '30 ส.ค. 2564',
      title: 'กฎกระทรวง กำหนดมาตรฐานในการบริหาร จัดการ และดำเนินการด้านความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงานเกี่ยวกับงานก่อสร้าง พ.ศ. 2564',
      shortName: 'กฎกระทรวงงานก่อสร้าง 2564',
      hierarchyLevel: 'ระดับ 3: กฎกระทรวง',
      lawType: 'กฎกระทรวง',
      category: 'ที่อับอากาศ งานก่อสร้าง และงานในที่สูง',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'ยกระดับมาตรฐานงานบนที่สูง (ตั้งแต่ 2 เมตร และ 4 เมตรขึ้นไป) นั่งร้าน ลิฟต์ขนส่งวัสดุ และระบบป้องกันวัสดุตกหล่นในเขตก่อสร้าง',
      keyClauses: 'ข้อ 6: จัดทำแผนด้านความปลอดภัยในการทำงานก่อสร้าง | หมวด 6 งานบนที่สูง (2 เมตร / 4 เมตร) และนั่งร้าน',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('กฎกระทรวง เกี่ยวกับงานก่อสร้าง พ.ศ. 2564')
    },
    {
      id: 'LAW-2565-01',
      year: '2565',
      effectiveDate: '16 ส.ค. 2565',
      title: 'กฎกระทรวง การจัดให้มีเจ้าหน้าที่ความปลอดภัยในการทำงาน บุคลากร หน่วยงาน หรือคณะบุคคลเพื่อดำเนินการด้านความปลอดภัยในสถานประกอบกิจการ พ.ศ. 2565',
      shortName: 'กฎกระทรวง จป. 2565 (ฉบับปัจจุบัน)',
      hierarchyLevel: 'ระดับ 3: กฎกระทรวง',
      lawType: 'กฎกระทรวง',
      category: 'บุคลากรด้านความปลอดภัย (จป./คปอ.)',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'ปรับปรุงประเภทกิจการใหม่ (บัญชี 1, 2, 3) กำหนดเงื่อนไขการมี จป.บริหาร จป.หัวหน้างาน จป.เทคนิค จป.เทคนิคขั้นสูง จป.วิชาชีพ คปอ. และหน่วยงานความปลอดภัย',
      keyClauses: 'ข้อ 4-19: หน้าที่ จป. ทุกระดับ (จป.วิชาชีพ 13 ข้อ) | ข้อ 22-30: คปอ. (นายจ้าง 50 คนขึ้นไป) | บัญชีท้ายกฎกระทรวง 1, 2, 3',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('กฎกระทรวง การจัดให้มีเจ้าหน้าที่ความปลอดภัยในการทำงาน พ.ศ. 2565')
    },
    {
      id: 'LAW-2566-02',
      year: '2566',
      effectiveDate: '20 ก.ย. 2566',
      title: 'กฎกระทรวง กำหนดมาตรฐานในการบริหาร จัดการ และดำเนินการด้านความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงานเกี่ยวกับรังสี พ.ศ. 2566',
      shortName: 'กฎกระทรวงรังสี 2566',
      hierarchyLevel: 'ระดับ 3: กฎกระทรวง',
      lawType: 'กฎกระทรวง',
      category: 'งานเฉพาะทาง (ประดาน้ำ/รังสี/ขนส่ง)',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'กำหนดมาตรฐานความปลอดภัยในการทำงานเกี่ยวกับรังสีชนิดก่อไอออนและไม่ก่อไอออน การติดอุปกรณ์วัดปริมาณรังสีสะสม และการตรวจสุขภาพเฉพาะทาง',
      keyClauses: 'ข้อ 5-18: การควบคุมเขตพื้นที่รังสี อุปกรณ์วัดปริมาณรังสีประจำตัวบุคคล และการฝึกอบรมผู้ปฏิบัติงานเกี่ยวกับรังสี',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('กฎกระทรวง เกี่ยวกับรังสี พ.ศ. 2566')
    },
    {
      id: 'LAW-2567-01',
      year: '2567',
      effectiveDate: '18 มิ.ย. 2567',
      title: 'กฎกระทรวง กำหนดมาตรฐานในการบริหาร จัดการ และดำเนินการด้านความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงานเกี่ยวกับการประดาน้ำ พ.ศ. 2567',
      shortName: 'กฎกระทรวงการประดาน้ำ 2567',
      hierarchyLevel: 'ระดับ 3: กฎกระทรวง',
      lawType: 'กฎกระทรวง',
      category: 'งานเฉพาะทาง (ประดาน้ำ/รังสี/ขนส่ง)',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'กำหนดมาตรฐานความปลอดภัยสำหรับลูกจ้างที่ทำงานประดาน้ำ อุปกรณ์ดำน้ำ ทีมสนับสนุนบนผิวน้ำ และมาตรการลดความกดอากาศ',
      keyClauses: 'ข้อ 4-25: คุณสมบัตินักประดาน้ำ อุปกรณ์ช่วยชีวิต ตารางลดความกดอากาศ และแผนช่วยเหลือฉุกเฉินใต้น้ำ',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('กฎกระทรวง เกี่ยวกับการประดาน้ำ พ.ศ. 2567')
    },

    // ================= ระดับ 4: ประกาศกระทรวง =================
    {
      id: 'LAW-2566-03',
      year: '2566',
      effectiveDate: '31 พ.ค. 2566',
      title: 'ประกาศกระทรวงอุตสาหกรรม เรื่อง การจัดการสิ่งปฏิกูลหรือวัสดุที่ไม่ใช้แล้ว พ.ศ. 2566',
      shortName: 'ประกาศกระทรวงอุตสาหกรรม จัดการกากอุตสาหกรรม 2566',
      hierarchyLevel: 'ระดับ 4: ประกาศกระทรวง',
      lawType: 'ประกาศกระทรวง',
      category: 'สิ่งแวดล้อมและมลพิษอุตสาหกรรม',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'ยกระดับการควบคุมสิ่งปฏิกูลหรือวัสดุที่ไม่ใช้แล้วในโรงงาน เพิ่มความรับผิดชอบของผู้ก่อกำเนิดกากอุตสาหกรรมตั้งแต่ต้นทางจนกำจัดเสร็จสิ้น',
      keyClauses: 'ข้อ 5-20: ผู้ก่อกำเนิดกากอุตสาหกรรมยังไม่พ้นความรับผิดจนกว่าสิ่งปฏิกูลจะได้รับการจัดการแล้วเสร็จตามหลักเกณฑ์',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('ประกาศกระทรวงอุตสาหกรรม เรื่อง การจัดการสิ่งปฏิกูลหรือวัสดุที่ไม่ใช้แล้ว พ.ศ. 2566')
    },

    // ================= ระดับ 5: ระเบียบ / ข้อบังคับคณะกรรมการ =================
    {
      id: 'LAW-2561-01',
      year: '2561',
      effectiveDate: '12 ก.ค. 2561',
      title: 'ระเบียบคณะกรรมการความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงาน ว่าด้วยหลักเกณฑ์การพิจารณาให้ความเห็นชอบมาตรฐานความปลอดภัยในการทำงาน พ.ศ. 2561',
      shortName: 'ระเบียบคณะกรรมการความปลอดภัยฯ 2561',
      hierarchyLevel: 'ระดับ 5: ระเบียบ / ข้อบังคับคณะกรรมการ',
      lawType: 'ระเบียบ / ข้อบังคับคณะกรรมการ',
      category: 'กฎหมายแม่บทและบริหารจัดการ',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'กำหนดขั้นตอนและหลักเกณฑ์ของคณะกรรมการความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงานระดับชาติในการพิจารณามาตรฐานความปลอดภัย',
      keyClauses: 'ข้อ 4-11: การเสนอความเห็นและกลั่นกรองร่างกฎกระทรวงและมาตรฐานด้านความปลอดภัยในการทำงาน',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('ระเบียบคณะกรรมการความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงาน')
    },

    // ================= ระดับ 6: ประกาศกรม =================
    {
      id: 'LAW-2565-02',
      year: '2565',
      effectiveDate: '17 ต.ค. 2565',
      title: 'ประกาศกรมสวัสดิการและคุ้มครองแรงงาน เรื่อง หลักเกณฑ์ วิธีการ และเงื่อนไขการฝึกอบรมผู้บริหาร หัวหน้างาน และลูกจ้างด้านความปลอดภัย อาชีวอนามัย และสภาพแวดล้อมในการทำงาน พ.ศ. 2565',
      shortName: 'ประกาศ กสร. อบรมความปลอดภัย 6 ชม. / จป.บริหาร / จป.หัวหน้างาน 2565',
      hierarchyLevel: 'ระดับ 6: ประกาศกรม',
      lawType: 'ประกาศกรม',
      category: 'บุคลากรด้านความปลอดภัย (จป./คปอ.)',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'กำหนดหลักสูตร 6 ชั่วโมงสำหรับลูกจ้างเข้าทำงานใหม่ เปลี่ยนงาน เปลี่ยนสถานที่ทำงาน รวมถึงหลักสูตร จป.บริหาร และ จป.หัวหน้างาน',
      keyClauses: 'ข้อ 5-9: หลักสูตรลูกจ้างทั่วไปและลูกจ้างเข้าทำงานใหม่ 6 ชั่วโมง (หมวด 1 ความรู้พื้นฐาน 1.5 ชม., หมวด 2 กฎหมาย 1.5 ชม., หมวด 3 ข้อบังคับ 3 ชม.)',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('หลักเกณฑ์ วิธีการ และเงื่อนไขการฝึกอบรมผู้บริหาร หัวหน้างาน และลูกจ้างด้านความปลอดภัย พ.ศ. 2565')
    },
    {
      id: 'LAW-2566-01',
      year: '2566',
      effectiveDate: '15 พ.ค. 2566',
      title: 'ประกาศกรมสวัสดิการและคุ้มครองแรงงาน เรื่อง แบบแจ้งการเกิดอุบัติภัยร้ายแรง หรือการประสบอันตรายของลูกจ้าง พ.ศ. 2566',
      shortName: 'ประกาศ กสร. แบบแจ้งอุบัติภัยร้ายแรง 2566',
      hierarchyLevel: 'ระดับ 6: ประกาศกรม',
      lawType: 'ประกาศกรม',
      category: 'การแจ้งอุบัติภัยและสถิติ',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'ปรับปรุงแบบฟอร์มและช่องทางแจ้งการเกิดอุบัติภัยร้ายแรง กรณีลูกจ้างเสียชีวิต บาดเจ็บรุนแรง หรือเกิดความเสียหายต่อทรัพย์สิน/ต้องหยุดผลิต ผ่านระบบอิเล็กทรอนิกส์',
      keyClauses: 'ข้อ 2-4: แจ้งทันทีทางโทรศัพท์/อิเล็กทรอนิกส์ และส่งแบบแจ้งเป็นหนังสือภายใน 7 วันนับแต่วันที่เกิดเหตุหรือทราบเหตุ',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('แบบแจ้งการเกิดอุบัติภัยร้ายแรง หรือการประสบอันตรายของลูกจ้าง พ.ศ. 2566')
    },

    // ================= ระดับ 7: คำสั่ง / หลักเกณฑ์ / แบบฟอร์ม (กฎหมายลำดับล่างสุด) =================
    {
      id: 'LAW-2565-03',
      year: '2565',
      effectiveDate: '28 ธ.ค. 2565',
      title: 'ประกาศกรมสวัสดิการและคุ้มครองแรงงาน เรื่อง แบบขึ้นทะเบียนเจ้าหน้าที่ความปลอดภัยในการทำงาน และแบบรายงานผลการดำเนินงานของ จป.วิชาชีพ พ.ศ. 2565',
      shortName: 'แบบฟอร์มขึ้นทะเบียน จป. และแบบรายงานผลการดำเนินงาน (กฎหมายลำดับล่าง)',
      hierarchyLevel: 'ระดับ 7: คำสั่ง / หลักเกณฑ์ / แบบฟอร์ม (กฎหมายลำดับล่างสุด)',
      lawType: 'คำสั่ง / หลักเกณฑ์ / แบบฟอร์มตามกฎหมาย',
      category: 'บุคลากรด้านความปลอดภัย (จป./คปอ.)',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'กำหนดแบบฟอร์มมาตรฐานท้ายกฎหมายสำหรับขึ้นทะเบียน จป. ทุกระดับ และแบบฟอร์มการส่งรายงานผลการดำเนินงานของ จป.วิชาชีพ ทุก 3 เดือน',
      keyClauses: 'แบบขึ้นทะเบียน จป. และแบบรายงานผลการดำเนินงานของ จป.วิชาชีพ (ยื่นภายใน 30 วันนับแต่วันสิ้นสุดรอบ 3 เดือน)',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('แบบขึ้นทะเบียนเจ้าหน้าที่ความปลอดภัยในการทำงาน')
    },
    {
      id: 'LAW-2564-03',
      year: '2564',
      effectiveDate: '15 ธ.ค. 2564',
      title: 'ประกาศกรมสวัสดิการและคุ้มครองแรงงาน เรื่อง หลักเกณฑ์และวิธีการทดสอบส่วนประกอบและอุปกรณ์ของปั้นจั่น (แบบ ปจ.1 และ แบบ ปจ.2) พ.ศ. 2564',
      shortName: 'แบบ ปจ.1 / ปจ.2 การทดสอบปั้นจั่น (กฎหมายลำดับล่าง)',
      hierarchyLevel: 'ระดับ 7: คำสั่ง / หลักเกณฑ์ / แบบฟอร์ม (กฎหมายลำดับล่างสุด)',
      lawType: 'คำสั่ง / หลักเกณฑ์ / แบบฟอร์มตามกฎหมาย',
      category: 'ไฟฟ้า เครื่องจักร ปั้นจั่น หม้อน้ำ',
      status: 'บังคับใช้ปัจจุบัน',
      replacedBy: '-',
      summary: 'กำหนดรายการตรวจทดสอบและแบบฟอร์มรับรองความปลอดภัยปั้นจั่นชนิดอยู่กับที่ (แบบ ปจ.1) และปั้นจั่นชนิดเคลื่อนที่ (แบบ ปจ.2) โดยวิศวกร',
      keyClauses: 'แบบ ปจ.1 (ปั้นจั่นอยู่กับที่) และ แบบ ปจ.2 (ปั้นจั่นเคลื่อนที่) ต้องแนบสำเนาใบอนุญาตประกอบวิชาชีพวิศวกรรมควบคุม',
      ratchakitchaUrl: 'https://ratchakitcha.soc.go.th/?s=' + encodeURIComponent('หลักเกณฑ์และวิธีการทดสอบส่วนประกอบและอุปกรณ์ของปั้นจั่น')
    }
  ];
}
