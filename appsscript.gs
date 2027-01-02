// ============================================================
// PROM Takip Sistemi – Google Apps Script Backend
// Omuz Kalsifik Tendinit | VAS · ROM · DASH
// Bu kodu Google Apps Script'e yapıştırın ve deploy edin.
// ============================================================

// Tanıya göre çizelge sayfası — her tanının verileri kendi sayfasında tutulur
const DIAG_SHEETS = {
  'Kalsifik Tendinit': 'PROM_Kalsifik_Tendinit',
  'Rotator Manşet':    'PROM_Rotator_Manset',
  'Bankart Lezyonu':   'PROM_Bankart',
};
const DEFAULT_SHEET = 'PROM_Kayitlar'; // eski kayıtlar + bilinmeyen tanılar

// ═══ Hasta kimliği ═══════════════════════════════════════════════════════════
// Benzersiz kimlik PROTOKOL NO. Karşılaştırmada boşluk ve harf büyüklüğü yok
// sayılır ("4253 7328" = "42537328"); tabloya girildiği gibi yazılır.
// Aynı protokol + aynı taraf = aynı vaka. Karşı taraf ayrı vakadır. Taraf boş
// olan satır her iki tarafla eşleşir (hekim tarafı sonradan girebilir).
function protKey_(v) { return String(v == null ? '' : v).replace(/\s+/g, '').toUpperCase(); }
function tarafKey_(v) {
  const s = String(v == null ? '' : v).toLowerCase();
  if (s.indexOf('sol') > -1 || s.indexOf('left') > -1) return 'sol';
  if (s.indexOf('sağ') > -1 || s.indexOf('sag') > -1 || s.indexOf('right') > -1) return 'sag';
  return '';
}
// Ameliyat tarihi karşılaştırması için gün anahtarı ('' = bilinmiyor)
function gunKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Europe/Istanbul', 'yyyy-MM-dd');
  const s = String(v == null ? '' : v).trim();
  const m = s.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})/);
  if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
  return s.slice(0, 10);
}
// values içinde (protokol, taraf[, dönem][, ameliyat tarihi]) eşleşen satırın dizini; yoksa -1.
// EN SON eşleşme döner: aynı tarafa yıllar sonra revizyon yapıldıysa yeni anket
// yeni vakaya bağlanır, eski vakaya dokunulmaz. Ameliyat tarihleri ikisinde de
// biliniyor ve farklıysa bu ayrı ameliyattır (revizyon) — eşleşmez.
function bulSatir_(values, protIdx, sideIdx, prot, side, fuIdx, fu, dateIdx, date) {
  const p = protKey_(prot), t = tarafKey_(side);
  if (!p) return -1;
  const g = dateIdx === undefined ? '' : gunKey_(date);
  let son = -1;
  for (let i = 0; i < values.length; i++) {
    if (protKey_(values[i][protIdx]) !== p) continue;
    const rt = tarafKey_(values[i][sideIdx]);
    if (rt && t && rt !== t) continue;
    if (fuIdx !== undefined && fuIdx !== null &&
        String(values[i][fuIdx] || '').trim() !== String(fu || '').trim()) continue;
    if (g) { const rg = gunKey_(values[i][dateIdx]); if (rg && rg !== g) continue; }
    son = i;
  }
  return son;
}

// Kalça artroskopisi ayrı bir modül: kendi sayfası ve kendi PROM sütunları
const HIP_SHEET = 'PROM_Kalca_Artroskopisi';
const HIP_HEADERS = [
  'Zaman Damgası', 'Tarih', 'Saat', 'Hasta ID', 'Hasta Adı', 'Tanı',
  'Girişim Tarihi', 'Post-op Gün', 'Taraf', 'Takip',
  'VAS (0-10)', 'iHOT-12 (0-100)', 'mHHS (0-100)', 'HOS-ADL (0-100)', 'HOS-Spor (0-100)',
  'Hip-RSI (0-100)', 'SF-12 PCS', 'SF-12 MCS',
  'Güncelleme',   // aynı dönem yeniden gönderilince üzerine yazıldığı zaman
  'Telefon',      // ameliyat öncesi anketin başında hastadan alınır
];

function isHip(data) {
  return data.module === 'hip' || data.diagnosis === 'Kalça Artroskopisi';
}

// Kalça cerrahi kaydı (doktor girişi) — hasta başına tek satır
const HIP_OP_SHEET = 'Kalca_Cerrahi_Kayit';
// Sütun blokları: kimlik → PRE-OP değerlendirme → İNTRA-OP bulgular → pre-op PROM
const HIP_OP_HEADERS = [
  'Zaman Damgası', 'Hasta ID', 'Hasta Adı', 'Yaş', 'Taraf', 'Cerrahi Tarihi',
  // Pre-op (radyografi / MR)
  'Lateral CE (°)', 'CE Sınıflaması', 'Dunn Alfa (°)', 'Alfa Sınıflaması', 'FAI Tipi',
  'Kondrolabral BD — MR',
  // İntra-op (artroskopik)
  'Traksiyon (dk)', 'Kondrolabral BD — Artroskopik', 'MR / Artroskopi Uyumu',
  'Yırtık Başlangıç', 'Yırtık Bitiş', 'Yırtık Süresi (saat)',
  'Ankor Sayısı', 'Ankorlar (saat · tip)', 'Knotless', 'Düğümlü', 'Labrum İşlemi',
  'Notlar',
  // Takip anketi WhatsApp ile gider — sona eklendi, önceki sütunlar kaymadı
  'Telefon',
  'Cerrah', 'Kaydeden',
  'Vaka No',     // aynı kalçaya revizyon ayrı vakadır; düzenleme bu numarayla
];
const HIP_TEL_COL = 25, HIP_CERRAH_COL = 26, HIP_KAYDEDEN_COL = 27, HIP_VAKA_COL = 28;

function isHipOp(data) { return data.module === 'hipop'; }

function saveHipOpRow(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(HIP_OP_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(HIP_OP_SHEET);
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(3, 160);
    sheet.setColumnWidth(20, 260);            // Ankorlar dökümü
    sheet.getRange('P:Q').setNumberFormat('@'); // Yırtık başlangıç/bitiş = metin
  }
  if (sheet.getRange(1, HIP_OP_HEADERS.length).getValue() !== HIP_OP_HEADERS[HIP_OP_HEADERS.length - 1]) {
    sheet.getRange(1, 1, 1, HIP_OP_HEADERS.length).setValues([HIP_OP_HEADERS]);
    const hr = sheet.getRange(1, 1, 1, HIP_OP_HEADERS.length);
    hr.setBackground('#1e6fff'); hr.setFontColor('#ffffff');
    hr.setFontWeight('bold'); hr.setFontSize(11);
  }

  const n = v => (v !== undefined && v !== null && v !== '') ? Number(v) : '';
  const row = [
    data.timestamp || '', data.patientId || '', data.patientName || '', n(data.age),
    data.side || '', data.surgeryDate || '',
    // Pre-op
    n(data.ce), data.ceClass || '', n(data.alpha), data.alphaClass || '', data.fai || '',
    data.clbPre || '',
    // İntra-op
    n(data.traction), data.clbIntra || '', data.clbConcord || '',
    data.tearStart || '', data.tearEnd || '', n(data.tearHours),
    n(data.anchorCount), data.anchors || '', n(data.knotless), n(data.knotted), data.proc || '',
    data.notes || '',
  ];   // Telefon (25) ayrıca yazılır: dashboard kaydı telefonu göndermez, silmesin

  // Önce Vaka No; yoksa aynı protokol + taraf (revizyon için yeniVaka ile atlanır)
  const last = sheet.getLastRow();
  let target = 0;
  if (data.vaka && last >= 2) {
    const ks = sheet.getRange(2, HIP_VAKA_COL, last - 1, 1).getValues();
    for (let i = 0; i < ks.length; i++) if (String(ks[i][0] || '').trim() === String(data.vaka).trim()) { target = i + 2; break; }
  }
  if (!target && !data.yeniVaka && last >= 2) {
    const vals = sheet.getRange(2, 2, last - 1, 4).getValues(); // Hasta ID, Ad, Yaş, Taraf
    const id = protKey_(data.patientId), taraf = tarafKey_(data.side);
    const nm = String(data.patientName || '').trim().toLowerCase();
    for (let i = 0; i < vals.length; i++) {
      const rid = protKey_(vals[i][0]);
      const rnm = String(vals[i][1] || '').trim().toLowerCase();
      if (id) {
        if (rid !== id) continue;
        const rt = tarafKey_(vals[i][3]);
        if (rt && taraf && rt !== taraf) continue;   // karşı kalça ayrı vaka
        target = i + 2; continue;                    // en son vaka (revizyon varsa o)
      }
      if (!rid && nm && rnm === nm) { target = i + 2; break; }
    }
  }
  if (target) sheet.getRange(target, 1, 1, row.length).setValues([row]);
  else { sheet.appendRow(row); target = sheet.getLastRow(); }
  if (!String(sheet.getRange(target, HIP_VAKA_COL).getValue() || '').trim())
    sheet.getRange(target, HIP_VAKA_COL).setValue(data.vaka || ('KA-' + Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase()));
  if (data.cerrah !== undefined) sheet.getRange(target, HIP_CERRAH_COL).setValue(String(data.cerrah || ''));
  if (data._kaydeden) sheet.getRange(target, HIP_KAYDEDEN_COL).setValue(data._kaydeden);
  data._vaka = String(sheet.getRange(target, HIP_VAKA_COL).getValue());

  // Yırtık saatleri ("12:30") Sheets tarafından saat değerine çevrilmesin — düz metin
  sheet.getRange(target, 16, 1, 2)
    .setNumberFormat('@')
    .setValues([[String(data.tearStart || ''), String(data.tearEnd || '')]]);
  // Telefon "0532…" baştaki sıfırı kaybetmesin
  if ('phone' in data) sheet.getRange(target, HIP_TEL_COL).setNumberFormat('@').setValue(String(data.phone || ''));

  // Sütunlar (1-based): CE=7, Alfa=9, KLB-MR=12, KLB-Artro=14, Uyum=15
  colorCE(sheet, target, 7, data.ce);
  colorAlpha(sheet, target, 9, data.alpha);
  colorCLB(sheet, target, 14, data.clbIntra);
  colorConcord(sheet, target, 15, data.clbConcord);
}

// Lateral CE: <20 displazi (kırmızı) · 20-25 borderline (sarı) · 25-40 normal (yeşil) · >40 overcoverage (turuncu)
function colorCE(sheet, row, col, v) {
  if (v === undefined || v === null || v === '') return;
  v = Number(v);
  const bg = v < 20 ? '#fee2e2' : v <= 25 ? '#fef9c3' : v <= 40 ? '#dcfce7' : '#ffedd5';
  sheet.getRange(row, col).setBackground(bg);
}

// Kondrolabral breakdown (artroskopik): Var = sarı, Yok = yeşil
function colorCLB(sheet, row, col, v) {
  if (!v) return;
  sheet.getRange(row, col).setBackground(v === 'Var' ? '#fef9c3' : '#dcfce7');
}

// MR / artroskopi uyumu: MR'da kaçmışsa kırmızı, uyumluysa yeşil/sarı
function colorConcord(sheet, row, col, v) {
  if (!v) return;
  const bg = v.indexOf('görülmedi') > -1 ? '#fee2e2'
           : v.indexOf('intra-op yok') > -1 ? '#ffedd5'
           : v.indexOf('uyumlu (yok)') > -1 ? '#dcfce7' : '#fef9c3';
  sheet.getRange(row, col).setBackground(bg);
}

// Dunn alfa: ≤55 normal · 55-60 sınırda · >60 CAM
function colorAlpha(sheet, row, col, v) {
  if (v === undefined || v === null || v === '') return;
  v = Number(v);
  const bg = v <= 55 ? '#dcfce7' : v <= 60 ? '#fef9c3' : '#fee2e2';
  sheet.getRange(row, col).setBackground(bg);
}

// ═══ Tümör modülü — 3 sayfa: hasta künyesi · olaylar · lezyon çizimleri ═══
const TUMOR_SHEET  = 'Tumor_Hastalar';
const TUMOR_EVENTS = 'Tumor_Olaylar';
const TUMOR_DRAWS  = 'Tumor_Cizimler';

const TUMOR_HEADERS = [
  'Zaman Damgası', 'Hasta ID', 'Hasta Adı', 'Yaş', 'Tümör Tipi',
  'Ön Tanı', 'Biyopsi', 'Kesin Tanı',
  'Lokalizasyon', 'Bölge Kodları',
  'Cerrahi Tarihi', 'Cerrahi Sınır',
  'Nüks', 'Nüks Tarihi', 'Nüks Süresi (ay)',
  'Metastaz', 'Metastaz Bölgeleri', 'Metastaz Kodları',
  'Olay Sayısı', 'Çizim Sayısı', 'Notlar',
  // Yumuşak doku tümörlerine özel (sona eklendi — mevcut sütun sırası bozulmasın)
  'Derinlik', 'Büyüklük (cm)', 'Grade', 'RT', 'RT Zamanlama', 'KT', 'KT Zamanlama',
  'Tanı Tarihi', 'Nüks Bölgeleri', 'Nüks Kodları', 'Alt Tip',
];
const TUMOR_EVENT_HEADERS = [
  'Zaman Damgası', 'Hasta ID', 'Hasta Adı', 'Olay Tarihi', 'Olay Tipi', 'Bölgeler', 'Not',
  'Olay Kodu', 'Bölge Kodları', 'Bitiş Tarihi', 'Sonuç',
];
const TUMOR_DRAW_HEADERS = [
  'Zaman Damgası', 'Hasta ID', 'Hasta Adı', 'Bölge', 'Çizim (PNG)',
];

function isTumor(data) { return data.module === 'tumor'; }

function ensureSheet(name, headers, widths) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.setFrozenRows(1);
    (widths || []).forEach(function (w) { sheet.setColumnWidth(w[0], w[1]); });
  }
  // Yeni sütunlar tablonun sağ kenarını aşabilir: önce yer aç
  const enFazla = sheet.getMaxColumns();
  if (enFazla < headers.length) sheet.insertColumnsAfter(enFazla, headers.length - enFazla);
  // Yalnız son başlığa bakmak yetmiyordu: ortadaki bir sütun yeniden adlandırılınca
  // başlık satırı güncellenmeden kalıyordu. Tüm başlıkları karşılaştır.
  const mevcut = sheet.getRange(1, 1, 1, headers.length).getValues()[0];
  const farkli = headers.some(function (h, i) { return String(mevcut[i] || '') !== String(h); });
  if (farkli) {
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    const hr = sheet.getRange(1, 1, 1, headers.length);
    hr.setBackground('#1e6fff'); hr.setFontColor('#ffffff');
    hr.setFontWeight('bold'); hr.setFontSize(11);
  }
  return sheet;
}

// Bir hastanın mevcut satırlarını sil (olaylar/çizimler yeniden yazılacak)
function clearPatientRows(sheet, idCol, id, nameCol, name) {
  const last = sheet.getLastRow();
  if (last < 2) return;
  const vals = sheet.getRange(2, 1, last - 1, Math.max(idCol, nameCol)).getValues();
  for (let i = vals.length - 1; i >= 0; i--) {
    const rid = String(vals[i][idCol - 1] || '').trim();
    const rnm = String(vals[i][nameCol - 1] || '').trim().toLowerCase();
    const match = (id && rid) ? rid === id : (name && rnm === name);
    if (match) sheet.deleteRow(i + 2);
  }
}

function saveTumorData(data) {
  const id = String(data.patientId || '').trim();
  const nameLc = String(data.patientName || '').trim().toLowerCase();
  const n = v => (v !== undefined && v !== null && v !== '') ? Number(v) : '';

  // ── 1) Hasta künyesi (hasta başına tek satır: varsa güncelle) ──
  const sheet = ensureSheet(TUMOR_SHEET, TUMOR_HEADERS, [[1, 160], [3, 160], [9, 260], [17, 200]]);
  const row = [
    data.timestamp || '', data.patientId || '', data.patientName || '', n(data.age),
    data.ttype || '', data.preDx || '', data.biopsy || '', data.finalDx || '',
    data.regionLabels || '', data.regionIds || '',
    data.surgery || '', data.margin || '',
    data.rec || '', data.recDate || '', n(data.recMonths),
    (data.mets && data.mets.length) ? 'Var' : 'Yok', data.metLabels || '',
    (data.mets || []).join(' | '),
    n(data.eventCount), n(data.drawCount), data.notes || '',
    data.depth || '', n(data.size), data.grade || '',
    data.rt || '', data.rtWhen || '', data.kt || '', data.ktWhen || '',
    data.dxDate || '', data.recLabels || '', (data.recRegions || []).join(' | '),
    data.subtype || '',
  ];
  const last = sheet.getLastRow();
  let target = 0;
  if (last >= 2) {
    const vals = sheet.getRange(2, 2, last - 1, 2).getValues();
    for (let i = 0; i < vals.length; i++) {
      const rid = String(vals[i][0] || '').trim();
      const rnm = String(vals[i][1] || '').trim().toLowerCase();
      if ((id && rid) ? rid === id : (nameLc && rnm === nameLc)) { target = i + 2; break; }
    }
  }
  if (target) sheet.getRange(target, 1, 1, row.length).setValues([row]);
  else { sheet.appendRow(row); target = sheet.getLastRow(); }
  colorMargin(sheet, target, 12, data.margin);
  colorRec(sheet, target, 13, data.rec);
  colorMet(sheet, target, 16, (data.mets && data.mets.length) ? 'Var' : 'Yok');
  colorDepth(sheet, target, 22, data.depth);
  colorGrade(sheet, target, 24, data.grade);

  // ── 2) Zaman çizelgesi olayları (hastanın satırları yeniden yazılır) ──
  if (data.events) {
    const ev = ensureSheet(TUMOR_EVENTS, TUMOR_EVENT_HEADERS, [[1, 160], [3, 160], [6, 240], [7, 320]]);
    clearPatientRows(ev, 2, id, 3, nameLc);
    data.events.forEach(function (e) {
      ev.appendRow([data.timestamp || '', data.patientId || '', data.patientName || '',
                    e.date || '', e.typeLabel || e.type || '', e.regionLabels || '', e.note || '',
                    e.type || '', (e.regionIds || []).join(' | '), e.end || '', e.outcome || '']);
    });
  }

  // ── 3) Lezyon çizimleri ──
  if (data.drawings) {
    const dr = ensureSheet(TUMOR_DRAWS, TUMOR_DRAW_HEADERS, [[1, 160], [3, 160], [4, 200], [5, 420]]);
    clearPatientRows(dr, 2, id, 3, nameLc);
    data.drawings.forEach(function (d) {
      const png = String(d.png || '');
      dr.appendRow([data.timestamp || '', data.patientId || '', data.patientName || '',
                    d.label || '', png.length > 45000 ? '[çok büyük — yerel]' : png]);
    });
  }
}

// Cerrahi sınır: Temiz yeşil · Marjinal sarı · Pozitif kırmızı
function colorMargin(sheet, row, col, v) {
  if (!v) return;
  const bg = v === 'Temiz' ? '#dcfce7' : v === 'Marjinal' ? '#fef9c3' : '#fee2e2';
  sheet.getRange(row, col).setBackground(bg);
}
function colorRec(sheet, row, col, v) {
  if (!v) return;
  sheet.getRange(row, col).setBackground(v === 'Var' ? '#fee2e2' : '#dcfce7');
}
function colorMet(sheet, row, col, v) {
  if (!v) return;
  sheet.getRange(row, col).setBackground(v === 'Var' ? '#f3e8ff' : '#dcfce7');
}

function sheetNameFor(diag) {
  return DIAG_SHEETS[diag] || DEFAULT_SHEET;
}

// Takip dönemi sırası — aynı hastanın satırları tabloda bu sıraya göre alt alta dizilir
// Yaklaşık gün değeriyle sıralanır — omuz (6. hafta, 6. ay) ve kalça (1./3./12. ay) birlikte çalışır
const FU_ORDER = {
  'Pre-op': 0, '1. Ay': 30, '6. Hafta': 42,
  '3. Ay': 90, '6. Ay': 180, '12. Ay': 365,
};
function fuRank(label) {
  return FU_ORDER.hasOwnProperty(label) ? FU_ORDER[label] : 9999;
}

// Yeni kaydın gideceği satır numarası: aynı hastanın bloğu içinde dönem sırasına
// göre konum bulur (hasta anahtarı: Hasta ID, yoksa ad). Hasta yoksa null → sona eklenir.
function findInsertRow(sheet, data) {
  return findInsertRowIn(sheet, data, HEADERS.length, 20);
}

function findInsertRowIn(sheet, data, colCount, fuCol) {
  const last = sheet.getLastRow();
  if (last < 2) return null;
  const values = sheet.getRange(2, 1, last - 1, colCount).getValues();
  const newId   = protKey_(data.patientId);
  const newName = String(data.patientName || '').trim().toLowerCase();
  const newRank = fuRank(String(data.followup || ''));

  let lastMatch = -1; // hastanın son satırı (values dizini)
  let insertAt  = -1; // dönem sırası daha büyük olan ilk satırı (onun üstüne girilir)
  for (let i = 0; i < values.length; i++) {
    const id   = protKey_(values[i][3]);
    const name = String(values[i][4] || '').trim().toLowerCase();
    // Protokol no varsa tek ölçüt odur; isim yalnız ikisinde de protokol yoksa kullanılır
    const same = newId ? id === newId : (!id && newName !== '' && name === newName);
    if (!same) continue;
    lastMatch = i;
    if (insertAt === -1 && fuRank(String(values[i][fuCol] || '')) > newRank) insertAt = i;
  }
  if (lastMatch === -1) return null;      // yeni hasta
  if (insertAt !== -1) return insertAt + 2; // bu satırın üstüne (sheet satır no = dizin + 2)
  return lastMatch + 3;                     // bloğun hemen altına
}

// Sütun sırası (0-based index):
// 0:timestamp  1:date      2:time       3:patientId  4:patientName  5:diagnosis
// 6:surgeryDate 7:daysPostOp 8:surgeryLeg
// 9:vas  10:rom_abduction  11:rom_flexion  12:rom_ir  13:rom_ir_label  14:rom_er
// 15:dash  16:constant  17:sleep_vas  18:sf12_pcs  19:sf12_mcs  20:followup
const HEADERS = [
  'Zaman Damgası', 'Tarih', 'Saat', 'Hasta ID', 'Hasta Adı', 'Tanı',
  'Girişim Tarihi', 'Post-op Gün', 'Taraf',
  'VAS (0-10)', 'Abduksiyon (°)', 'Öne Fleksiyon (°)', 'İç Rotasyon', 'İR Pozisyon', 'Dış Rotasyon (°)',
  'DASH (0-100)', 'Constant (0-100)', 'Uyku VAS (0-10)', 'SF-12 PCS', 'SF-12 MCS', 'Takip',
  // ─── Yalnız takip dönemlerinde dolar ───
  'Komplikasyon', 'Komplikasyon Not',
  'Spora Dönüş', 'Aynı Spor', 'Eski Seviye', 'Dönüş Süresi (ay)', 'Dönememe Nedeni',
  'Güncelleme',   // aynı dönem yeniden gönderilince üzerine yazıldığı zaman
  'Telefon',      // ameliyat öncesi anketin başında hastadan alınır
  // ─── Yalnız Bankart: WOSI, yüksek = iyi ───
  'WOSI (0-100)', 'WOSI Fiziksel', 'WOSI Spor/İş', 'WOSI Yaşam', 'WOSI Duygu', 'WOSI ham',
];
const TEL_COL = 30, WOSI_COL = 31;

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    saveGuarded_(data);
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'ok' }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService
      .createTextOutput(JSON.stringify({ status: 'error', message: err.message }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  // Hasta formları yalnızca ?data= ile gelir. Hekim uygulaması ?action=aclDoc&data=…
  // kullanır ve JSON yanıt bekler — bu yüzden action varsa aşağıdaki dala düşsün.
  if (e.parameter.data && !e.parameter.action) {
    try {
      const data = JSON.parse(e.parameter.data);
      saveGuarded_(data);
      return HtmlService.createHtmlOutput('<script>window.close();</script>');
    } catch (err) {
      return HtmlService.createHtmlOutput('<script>window.close();</script>');
    }
  }
  if (e.parameter.action === 'getData') {
    if (!pinOk_(e)) return unauthorized_();
    return getSheetData();
  }
  if (e.parameter.action === 'tumorDrawings') {
    if (!pinOk_(e)) return unauthorized_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sh = ss.getSheetByName(TUMOR_DRAWS);
    const rows = [TUMOR_DRAW_HEADERS];
    if (sh && sh.getLastRow() >= 2) {
      const d = sh.getDataRange().getValues();
      for (let i = 1; i < d.length; i++) rows.push(d[i]);
    }
    return ContentService.createTextOutput(JSON.stringify({ rows: rows }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (e.parameter.action === 'aclDoc') {
    const kim = izinli_(e, 'acl');
    if (!kim) return unauthorized_();
    const lock = LockService.getScriptLock();
    let alindi = false;
    try { alindi = lock.tryLock(25000); } catch (err) { alindi = false; }
    try {
      const d = JSON.parse(e.parameter.data || '{}');
      d._kaydeden = kim.ad;
      const vaka = saveAclDoctorRow(d);
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok', vaka: vaka }))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.message }))
        .setMimeType(ContentService.MimeType.JSON);
    } finally {
      if (alindi) { try { lock.releaseLock(); } catch (e2) {} }
    }
  }
  // Kalça hekim uygulaması: yalnız kalça sayfalarını döner (omuz/tümör verisi inmez)
  if (e.parameter.action === 'hipCases') {
    const kim = izinli_(e, 'kalca');
    if (!kim) return unauthorized_();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const dump = (name, headers) => {
      const out = [headers], sh = ss.getSheetByName(name);
      if (sh && sh.getLastRow() >= 2) {
        const d = sh.getDataRange().getValues();
        for (let i = 1; i < d.length; i++) out.push(d[i]);
      }
      return out;
    };
    return ContentService.createTextOutput(JSON.stringify({
      status: 'ok', ops: dump(HIP_OP_SHEET, HIP_OP_HEADERS), proms: dump(HIP_SHEET, HIP_HEADERS),
    })).setMimeType(ContentService.MimeType.JSON);
  }
  if (e.parameter.action === 'hipOp') {
    const kim = izinli_(e, 'kalca');
    if (!kim) return unauthorized_();
    const lock = LockService.getScriptLock();
    let alindi = false;
    try { alindi = lock.tryLock(25000); } catch (err) { alindi = false; }
    try {
      const d = JSON.parse(e.parameter.data || '{}');
      if (!String(d.patientId || '').trim()) throw new Error('Protokol no zorunlu');
      d._kaydeden = kim.ad;
      saveHipOpRow(d);
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok', vaka: d._vaka }))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.message }))
        .setMimeType(ContentService.MimeType.JSON);
    } finally {
      if (alindi) { try { lock.releaseLock(); } catch (e2) {} }
    }
  }
  if (e.parameter.action === 'aclEdit') {
    const kim = izinli_(e, 'acl');
    if (!kim) return unauthorized_();
    const lock = LockService.getScriptLock();
    let alindi = false;
    try { alindi = lock.tryLock(25000); } catch (err) { alindi = false; }
    try {
      const d = JSON.parse(e.parameter.data || '{}');
      if (!d.editor) d.editor = kim.ad;
      const degisen = saveAclPatientEdit(d);
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok', changed: degisen }))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.message }))
        .setMimeType(ContentService.MimeType.JSON);
    } finally {
      if (alindi) { try { lock.releaseLock(); } catch (e2) {} }
    }
  }
  if (e.parameter.action === 'rcDoc') {
    const kim = izinli_(e, 'rc');
    if (!kim) return unauthorized_();
    const lock = LockService.getScriptLock();
    let alindi = false;
    try { alindi = lock.tryLock(25000); } catch (err) { alindi = false; }
    try {
      const d = JSON.parse(e.parameter.data || '{}');
      d._kaydeden = kim.ad;
      const vaka = saveRcDoctorRow(d);
      return ContentService.createTextOutput(JSON.stringify({ status: 'ok', vaka: vaka }))
        .setMimeType(ContentService.MimeType.JSON);
    } catch (err) {
      return ContentService.createTextOutput(JSON.stringify({ status: 'error', message: err.message }))
        .setMimeType(ContentService.MimeType.JSON);
    } finally { if (alindi) { try { lock.releaseLock(); } catch (e2) {} } }
  }
  if (e.parameter.action === 'rcCases') {
    const kim = izinli_(e, 'rc');
    if (!kim) return unauthorized_();
    return ContentService.createTextOutput(JSON.stringify({ status: 'ok', cases: rcCaseList() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (e.parameter.action === 'rcCase') {
    const kim = izinli_(e, 'rc');
    if (!kim) return unauthorized_();
    return ContentService.createTextOutput(JSON.stringify({ status: 'ok', vaka: rcCaseDetail(e.parameter.vaka) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (e.parameter.action === 'aclCases') {
    const kim = izinli_(e, 'acl');
    if (!kim) return unauthorized_();
    return ContentService.createTextOutput(JSON.stringify({ status: 'ok', cases: aclCaseList() }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (e.parameter.action === 'aclCase') {
    const kim = izinli_(e, 'acl');
    if (!kim) return unauthorized_();
    return ContentService.createTextOutput(JSON.stringify({ status: 'ok', vaka: aclCaseDetail(e.parameter.vaka) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  // Kim olduğunu uygulamaya bildirir (giriş kontrolü + başlıkta ad)
  if (e.parameter.action === 'whoami') {
    const kim = kimlik_(e);
    if (!kim) return unauthorized_();
    return ContentService.createTextOutput(JSON.stringify(Object.assign({ status: 'ok', cerrahOneri: cerrahOneri_() }, kim)))
      .setMimeType(ContentService.MimeType.JSON);
  }
  // Hekim uygulaması "Takipler" sekmesi: zamanı gelen kontrol anketleri (girenin modülleri)
  if (e.parameter.action === 'takipler') {
    const kim = kimlik_(e);
    if (!kim) return unauthorized_();
    return ContentService.createTextOutput(JSON.stringify(Object.assign({ status: 'ok' }, takipListesi_(kim))))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (e.parameter.action === 'newlink') {
    const izin = izinli_(e, e.parameter.module || 'omuz');
    if (!izin) return unauthorized_();
    const code = makeShortLink(e.parameter);
    return ContentService.createTextOutput(JSON.stringify({ status: 'ok', code: code }))
      .setMimeType(ContentService.MimeType.JSON);
  }
  if (e.parameter.action === 'link') {
    const rec = resolveShortLink(e.parameter.k);
    return ContentService.createTextOutput(JSON.stringify(rec))
      .setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'ok', message: 'PROM API çalışıyor' }))
    .setMimeType(ContentService.MimeType.JSON);
}

// Aynı hastanın iki kaydı aynı anda işlenirse satırlar çakışıyor: biri silerken
// diğeri okuyor, sonuç çift satır. Yazma işlemini betik kilidiyle sıraya sok.
function saveGuarded_(data) {
  const lock = LockService.getScriptLock();
  let alindi = false;
  try { alindi = lock.tryLock(25000); } catch (err) { alindi = false; }
  try {
    saveToSheet(data);
  } finally {
    if (alindi) { try { lock.releaseLock(); } catch (err2) {} }
  }
}

function saveToSheet(data) {
  if (data && data.module === 'rc')   { saveRcRow(data);   return; }
  if (data && data.module === 'acl-hekim') { saveAclDoctorRow(data); return; }
  if (data && data.module === 'acl-tegner') { saveAclTegner_(data); return; }
  if (data && data.module === 'acl-rev')    { saveAclRev_(data); return; }
  if (data && data.module === 'acl-fu')     { saveAclFu_(data); return; }
  if (data && data.module === 'acl')  { saveAclRow(data);  return; }
  if (data && data.module === 'uyku') { saveUykuRow(data); return; }
  if (isTumor(data)) { saveTumorData(data); return; }
  if (isHipOp(data)) { saveHipOpRow(data); return; }
  if (isHip(data)) { saveHipRow(data); return; }
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheetName = sheetNameFor(data.diagnosis);
  let sheet = ss.getSheetByName(sheetName);

  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 160);  // Zaman Damgası
    sheet.setColumnWidth(5, 160);  // Hasta Adı
  }

  // Başlık satırını yaz / yeni sütun eklendiğinde mevcut sayfada tamamla
  // Yeni açılan sayfa 26 sütunla gelir: başlıklar sığmıyorsa önce yer aç
  const enFazla = sheet.getMaxColumns();
  if (enFazla < HEADERS.length) sheet.insertColumnsAfter(enFazla, HEADERS.length - enFazla);
  if (sheet.getRange(1, HEADERS.length).getValue() !== HEADERS[HEADERS.length - 1]) {
    sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    const hr = sheet.getRange(1, 1, 1, HEADERS.length);
    hr.setBackground('#1e6fff');
    hr.setFontColor('#ffffff');
    hr.setFontWeight('bold');
    hr.setFontSize(11);
  }

  const n = v => (v !== undefined && v !== null && v !== '') ? Number(v) : '';

  const row = [
    data.timestamp    || '',
    data.date         || '',
    data.time         || '',
    data.patientId    || '',
    data.patientName  || '',
    data.diagnosis    || '',
    data.surgeryDate  || '',
    n(data.daysPostOp),
    data.surgeryLeg   || '',
    n(data.vas),
    n(data.rom_abduction),
    n(data.rom_flexion),
    n(data.rom_ir),
    data.rom_ir_label || '',
    n(data.rom_er),
    n(data.dash),
    n(data.constant),
    n(data.sleep_vas),
    n(data.sf12_pcs),
    n(data.sf12_mcs),
    data.followup || '',
    data.complication || '', data.complicationNote || '',
    data.rts || '', data.rtsSameSport || '', data.rtsLevel || '',
    n(data.rtsMonths), data.rtsReason || '',
  ];

  // Aynı vakanın aynı dönemi zaten varsa yeni satır açılmaz, üzerine yazılır
  let rowIdx = 0;
  const sonSatir = sheet.getLastRow();
  if (sonSatir >= 2 && protKey_(data.patientId)) {
    const v = sheet.getRange(2, 1, sonSatir - 1, HEADERS.length).getValues();
    const i = bulSatir_(v, 3, 8, data.patientId, data.surgeryLeg, 20, data.followup, 6, data.surgeryDate);
    if (i > -1) {
      rowIdx = i + 2;
      row[3] = v[i][3];       // protokol ilk yazıldığı biçimde kalsın
      row.push(new Date());   // Güncelleme
      sheet.getRange(rowIdx, 1, 1, row.length).setValues([row]);
    }
  }
  if (!rowIdx) {
    // Aynı hastanın satırları dönem sırasıyla alt alta gelecek şekilde yerleştir
    const target = findInsertRow(sheet, data);
    if (target === null || target > sheet.getLastRow()) {
      sheet.appendRow(row);
      rowIdx = sheet.getLastRow();
    } else {
      sheet.insertRowsBefore(target, 1);
      sheet.getRange(target, 1, 1, row.length).setValues([row]);
      rowIdx = target;
    }
  }

  if (data.wosi !== undefined && data.wosi !== '')
    sheet.getRange(rowIdx, WOSI_COL, 1, 6).setValues([[n(data.wosi), n(data.wosiP), n(data.wosiS), n(data.wosiL), n(data.wosiE), data.wosiRaw || '']]);
  if (data.phone) sheet.getRange(rowIdx, TEL_COL).setNumberFormat('@').setValue(String(data.phone));
  // Sütun numaraları (1-based): VAS=10, Abd=11, Flex=12, ER=15, DASH=16, Constant=17, Uyku=18, PCS=19, MCS=20
  colorVAS(sheet, rowIdx, 10, data.vas);
  colorROM(sheet, rowIdx, 11, data.rom_abduction, 150, 90);
  colorROM(sheet, rowIdx, 12, data.rom_flexion,   150, 90);
  colorROM(sheet, rowIdx, 15, data.rom_er,          60, 30);
  colorDASH(sheet, rowIdx, 16, data.dash);
  colorConstant(sheet, rowIdx, 17, data.constant);
  colorSleep(sheet, rowIdx, 18, data.sleep_vas);
  colorSF12(sheet, rowIdx, 19, data.sf12_pcs);
  colorSF12(sheet, rowIdx, 20, data.sf12_mcs);
}

// VAS: düşük = iyi
function colorVAS(sheet, row, col, score) {
  if (score === undefined || score === null || score === '') return;
  const v = Number(score);
  const bg = v <= 3 ? '#dcfce7' : v <= 6 ? '#fef9c3' : '#fee2e2';
  sheet.getRange(row, col).setBackground(bg);
}

// ROM: yüksek = iyi
function colorROM(sheet, row, col, score, good, mid) {
  if (score === undefined || score === null || score === '') return;
  const v = Number(score);
  const bg = v >= good ? '#dcfce7' : v >= mid ? '#fef9c3' : '#fee2e2';
  sheet.getRange(row, col).setBackground(bg);
}

// DASH: düşük = iyi (0=bağımsız, 100=tam kısıtlı)
function colorDASH(sheet, row, col, score) {
  if (score === undefined || score === null || score === '') return;
  const v = Number(score);
  const bg = v <= 25 ? '#dcfce7' : v <= 50 ? '#fef9c3' : '#fee2e2';
  sheet.getRange(row, col).setBackground(bg);
}

// Constant: yüksek = iyi (≥80=mükemmel, ≥60=orta, <60=kötü)
function colorConstant(sheet, row, col, score) {
  if (score === undefined || score === null || score === '') return;
  const v = Number(score);
  const bg = v >= 80 ? '#dcfce7' : v >= 60 ? '#fef9c3' : '#fee2e2';
  sheet.getRange(row, col).setBackground(bg);
}

// Uyku VAS: yüksek = iyi (≥7=iyi, ≥4=orta, <4=kötü)
function colorSleep(sheet, row, col, score) {
  if (score === undefined || score === null || score === '') return;
  const v = Number(score);
  const bg = v >= 7 ? '#dcfce7' : v >= 4 ? '#fef9c3' : '#fee2e2';
  sheet.getRange(row, col).setBackground(bg);
}

// SF-12 PCS/MCS: norm 50 ± 10 (≥50=iyi, ≥40=orta, <40=kötü)
function colorSF12(sheet, row, col, score) {
  if (score === undefined || score === null || score === '') return;
  const v = Number(score);
  const bg = v >= 50 ? '#dcfce7' : v >= 40 ? '#fef9c3' : '#fee2e2';
  sheet.getRange(row, col).setBackground(bg);
}

// Kalça artroskopisi kaydı — kendi sayfasına, hasta bazında dönem sırasıyla
function saveHipRow(data) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(HIP_SHEET);
  if (!sheet) {
    sheet = ss.insertSheet(HIP_SHEET);
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 160);
    sheet.setColumnWidth(5, 160);
  }
  if (sheet.getRange(1, HIP_HEADERS.length).getValue() !== HIP_HEADERS[HIP_HEADERS.length - 1]) {
    sheet.getRange(1, 1, 1, HIP_HEADERS.length).setValues([HIP_HEADERS]);
    const hr = sheet.getRange(1, 1, 1, HIP_HEADERS.length);
    hr.setBackground('#1e6fff'); hr.setFontColor('#ffffff');
    hr.setFontWeight('bold'); hr.setFontSize(11);
  }

  const n = v => (v !== undefined && v !== null && v !== '') ? Number(v) : '';
  const row = [
    data.timestamp || '', data.date || '', data.time || '',
    data.patientId || '', data.patientName || '', 'Kalça Artroskopisi',
    data.surgeryDate || '', n(data.daysPostOp), data.surgeryLeg || '', data.followup || '',
    n(data.vas), n(data.ihot12), n(data.mhhs), n(data.hos_adl), n(data.hos_sport),
    n(data.hip_rsi), n(data.sf12_pcs), n(data.sf12_mcs),
  ];

  // Aynı vakanın aynı dönemi zaten varsa üzerine yazılır
  let rowIdx = 0;
  const sonSatir = sheet.getLastRow();
  if (sonSatir >= 2 && protKey_(data.patientId)) {
    const v = sheet.getRange(2, 1, sonSatir - 1, HIP_HEADERS.length).getValues();
    const i = bulSatir_(v, 3, 8, data.patientId, data.surgeryLeg, 9, data.followup, 6, data.surgeryDate);
    if (i > -1) {
      rowIdx = i + 2;
      row[3] = v[i][3];       // protokol ilk yazıldığı biçimde kalsın
      row.push(new Date());   // Güncelleme
      sheet.getRange(rowIdx, 1, 1, row.length).setValues([row]);
    }
  }
  if (!rowIdx) {
    // Aynı hastanın satırları dönem sırasıyla alt alta
    const target = findInsertRowIn(sheet, data, HIP_HEADERS.length, 9);
    if (target === null || target > sheet.getLastRow()) {
      sheet.appendRow(row); rowIdx = sheet.getLastRow();
    } else {
      sheet.insertRowsBefore(target, 1);
      sheet.getRange(target, 1, 1, row.length).setValues([row]);
      rowIdx = target;
    }
  }

  if (data.phone) sheet.getRange(rowIdx, HIP_HEADERS.length).setNumberFormat('@').setValue(String(data.phone));
  colorVAS(sheet, rowIdx, 11, data.vas);
  colorHip(sheet, rowIdx, 12, data.ihot12);
  colorHip(sheet, rowIdx, 13, data.mhhs);
  colorHip(sheet, rowIdx, 14, data.hos_adl);
  colorHip(sheet, rowIdx, 15, data.hos_sport);
  colorRSI(sheet, rowIdx, 16, data.hip_rsi);
  colorSF12(sheet, rowIdx, 17, data.sf12_pcs);
  colorSF12(sheet, rowIdx, 18, data.sf12_mcs);
}

// Hip-RSI: ≥70 hazır · ≥50 kısmen · <50 hazır değil
function colorRSI(sheet, row, col, score) {
  if (score === undefined || score === null || score === '') return;
  const v = Number(score);
  const bg = v >= 70 ? '#dcfce7' : v >= 50 ? '#fef9c3' : '#fee2e2';
  sheet.getRange(row, col).setBackground(bg);
}

// Kalça PROM'ları: yüksek = iyi (≥80 yeşil, ≥60 sarı, <60 kırmızı)
function colorHip(sheet, row, col, score) {
  if (score === undefined || score === null || score === '') return;
  const v = Number(score);
  const bg = v >= 80 ? '#dcfce7' : v >= 60 ? '#fef9c3' : '#fee2e2';
  sheet.getRange(row, col).setBackground(bg);
}

function getSheetData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  // Tüm tanı sayfalarını tek listede birleştir (ilk satır ortak başlık)
  const names = [DEFAULT_SHEET].concat(Object.keys(DIAG_SHEETS).map(k => DIAG_SHEETS[k]));
  const rows = [HEADERS];
  names.forEach(name => {
    const sheet = ss.getSheetByName(name);
    if (!sheet || sheet.getLastRow() < 2) return;
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) rows.push(data[i]); // başlığı atla
  });
  // Kalça artroskopisi kayıtları ayrı sütun düzeninde
  const hipRows = [HIP_HEADERS];
  const hipSheet = ss.getSheetByName(HIP_SHEET);
  if (hipSheet && hipSheet.getLastRow() >= 2) {
    const hd = hipSheet.getDataRange().getValues();
    for (let i = 1; i < hd.length; i++) hipRows.push(hd[i]);
  }

  // Kalça cerrahi kayıtları
  const hipOpRows = [HIP_OP_HEADERS];
  const opSheet = ss.getSheetByName(HIP_OP_SHEET);
  if (opSheet && opSheet.getLastRow() >= 2) {
    const od = opSheet.getDataRange().getValues();
    for (let i = 1; i < od.length; i++) hipOpRows.push(od[i]);
  }

  // Tümör: hasta künyeleri ve olaylar (çizimler yanıta dahil edilmez — boyut)
  function dumpSheet(name, headers) {
    const out = [headers];
    const sh = ss.getSheetByName(name);
    if (sh && sh.getLastRow() >= 2) {
      const d = sh.getDataRange().getValues();
      for (let i = 1; i < d.length; i++) out.push(d[i]);
    }
    return out;
  }
  const tumorRows = dumpSheet(TUMOR_SHEET, TUMOR_HEADERS);
  const tumorEventRows = dumpSheet(TUMOR_EVENTS, TUMOR_EVENT_HEADERS);
  const uykuRows = dumpSheet(UYKU_SHEET, UYKU_HEADERS);
  const aclRows = dumpSheet(ACL_SHEET, ACL_HEADERS);
  const rcRows  = dumpSheet(RC_SHEET,  RC_HEADERS);
  const aclFuRows = dumpSheet(ACL_FU_SHEET, ACL_FU_HEADERS);

  return ContentService
    .createTextOutput(JSON.stringify({ rows: rows, hipRows: hipRows, hipOpRows: hipOpRows,
                                       tumorRows: tumorRows, tumorEventRows: tumorEventRows,
                                       uykuRows: uykuRows, aclRows: aclRows, rcRows: rcRows, aclFuRows: aclFuRows,
                                       sorumlular: sorumluHaritasi_() }))
    .setMimeType(ContentService.MimeType.JSON);
}


// ═══════════════════════════════════════════════════════════════════════════
// KISA LİNK — hasta adı/tarihi URL'de görünmesin diye kod tabanlı yönlendirme
// ═══════════════════════════════════════════════════════════════════════════
const LINK_SHEET = 'Kisa_Linkler';
const LINK_HEADERS = ['Kod', 'Modül', 'Ad Soyad', 'Hasta ID', 'Girişim Tarihi',
                      'Taraf', 'Dönem', 'Tanı', 'Oluşturma', 'İlk Açılma', 'Açılma Sayısı', 'Dil',
                      'Tel Son4'];   // hekimin girdiği numaranın yalnız son 4 hanesi — anket "numaranız bu mu?" diye sorar
// Karışabilen karakterler (I, O, 0, 1) alfabede yok — telefonda okunaklı olsun
const LINK_ALPHABET = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';

function linkSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(LINK_SHEET);
  if (!sh) {
    sh = ss.insertSheet(LINK_SHEET);
    sh.getRange(1, 1, 1, LINK_HEADERS.length).setValues([LINK_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, LINK_HEADERS.length).setBackground('#1e293b').setFontColor('#ffffff');
    sh.setColumnWidth(1, 80);
  }
  // Yeni sütun eklendiğinde mevcut sayfanın başlık satırını tamamla
  if (String(sh.getRange(1, LINK_HEADERS.length).getValue()) !== LINK_HEADERS[LINK_HEADERS.length - 1])
    sh.getRange(1, 1, 1, LINK_HEADERS.length).setValues([LINK_HEADERS]).setFontWeight('bold');
  return sh;
}

function makeShortLink(p) {
  const sh = linkSheet_();
  const last = sh.getLastRow();
  const used = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(function (r) { return String(r[0]); }) : [];
  let code = '';
  for (let tries = 0; tries < 40; tries++) {
    code = '';
    for (let i = 0; i < 5; i++) code += LINK_ALPHABET.charAt(Math.floor(Math.random() * LINK_ALPHABET.length));
    if (used.indexOf(code) === -1) break;
  }
  sh.appendRow([code, p.module || 'omuz', p.name || '', p.pid || '', p.surgery || '',
                p.leg || '', p.fu || '', p.procedure || '', new Date(), '', 0, p.lang || '',
                String(p.tel4 || '').replace(/\D/g, '').slice(-4)]);
  // Kod ve Hasta ID metin kalsın (Sheets sayıya çevirmesin)
  sh.getRange(sh.getLastRow(), 1).setNumberFormat('@').setValue(code);
  sh.getRange(sh.getLastRow(), 4).setNumberFormat('@').setValue(String(p.pid || ''));
  return code;
}

function resolveShortLink(code) {
  const key = String(code || '').toUpperCase().trim();
  if (!key) return { status: 'error', message: 'kod yok' };
  const sh = linkSheet_();
  if (sh.getLastRow() < 2) return { status: 'error', message: 'bulunamadı' };
  const d = sh.getRange(2, 1, sh.getLastRow() - 1, LINK_HEADERS.length).getValues();
  for (let i = 0; i < d.length; i++) {
    if (String(d[i][0]).toUpperCase().trim() !== key) continue;
    const row = i + 2;
    if (!d[i][9]) sh.getRange(row, 10).setValue(new Date());
    sh.getRange(row, 11).setValue((Number(d[i][10]) || 0) + 1);
    return {
      status: 'ok',
      module: String(d[i][1] || 'omuz'),
      name: String(d[i][2] || ''),
      id: String(d[i][3] || ''),
      surgery: fmtDate_(d[i][4]),
      leg: String(d[i][5] || ''),
      fu: String(d[i][6] || ''),
      procedure: String(d[i][7] || ''),
      lang: String(d[i][11] || ''),
      tel4: String(d[i][12] || '').replace(/\D/g, '').slice(-4)
    };
  }
  return { status: 'error', message: 'bulunamadı' };
}

// Tarih hücresi Date olarak dönerse YYYY-MM-DD'ye çevir (saat dilimi kaymasın)
function fmtDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Europe/Istanbul', 'yyyy-MM-dd');
  return String(v || '');
}



// ═══════════════════════════════════════════════════════════════════════════
// DASHBOARD PIN — hasta verisini okuyan uçlar PIN ister.
// PIN kod içinde DEĞİL, Script Properties'te (DASH_PIN) durur; bu dosya
// herkese açık depoda olduğu için buraya asla yazılmamalı.
// Hasta anketi gönderimleri (doPost / ?data=) PIN istemez — hastada PIN yok.
// ═══════════════════════════════════════════════════════════════════════════
function pinOk_(e) {
  const want = PropertiesService.getScriptProperties().getProperty('DASH_PIN');
  if (!want) return true; // PIN kurulmamışsa sistemi kilitleme
  return String((e && e.parameter && e.parameter.pin) || '') === String(want);
}

// Kalça hekimi için ayrı kod: yalnız kalça uçlarını açar (omuz/tümör/uyku açılmaz).
// Script Properties ▸ HIP_PIN. Ana PIN (DASH_PIN) her yerde geçerli kalır.
function hipPinOk_(e) {
  if (pinOk_(e)) return true;
  const hip = PropertiesService.getScriptProperties().getProperty('HIP_PIN');
  return !!hip && String((e && e.parameter && e.parameter.pin) || '') === String(hip);
}

// ═══ Araştırmacılar ═══════════════════════════════════════════════════════════
// Uydu araştırmacılar Google E-Tablo'ya erişmez; uygulamaya kendi koduyla girer.
// Kod bu sayfadadır (tablo yalnız ana araştırmacıda). Bütün hastaları ve skorları
// görürler; yalnız izin verilen modüllerde. Dashboard yalnız ana PIN'le açılır.
const ARS_SHEET = 'Arastirmacilar';
const ARS_HEADERS = ['Kod', 'Ad Soyad', 'Cerrahlar', 'Modüller', 'Aktif', 'Not'];
function arsSheet_() {
  return ensureSheet(ARS_SHEET, ARS_HEADERS, [[1, 120], [2, 190], [3, 260], [4, 170], [6, 260]]);
}
const MODUL_AD = { rc: 'omuz', omuz: 'omuz', acl: 'acl', hip: 'kalca', kalca: 'kalca' };
// null → yetkisiz. Dönen nesne: { rol, ad, cerrahlar[], moduller[] }
function kimlik_(e) {
  const pin = String((e && e.parameter && e.parameter.pin) || '').trim();
  const P = PropertiesService.getScriptProperties();
  const ana = P.getProperty('DASH_PIN');
  if (!ana || pin === String(ana))
    return { rol: 'ana', ad: 'Ana araştırmacı', cerrahlar: [], moduller: ['omuz', 'acl', 'kalca'] };
  if (!pin) return null;
  const hip = P.getProperty('HIP_PIN');
  if (hip && pin === String(hip)) return { rol: 'kalca', ad: 'Kalça', cerrahlar: [], moduller: ['kalca'] };
  if (pin.length < 6) return null;                     // kısa kodlar araştırmacı kodu sayılmaz
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ARS_SHEET);
  if (!sh || sh.getLastRow() < 2) return null;
  const v = sh.getRange(2, 1, sh.getLastRow() - 1, ARS_HEADERS.length).getValues();
  for (let i = 0; i < v.length; i++) {
    if (String(v[i][0] || '').trim().toUpperCase() !== pin.toUpperCase()) continue;   // harf büyüklüğü fark etmez
    if (/^hay/i.test(String(v[i][4] || '').trim())) return null;   // Aktif = Hayır
    const mods = String(v[i][3] || 'omuz, acl, kalca').toLowerCase().replace(/ç/g, 'c')
      .split(/[,;\s]+/).map(function (m) { return MODUL_AD[m] || m; }).filter(Boolean);
    return {
      rol: 'uydu', ad: String(v[i][1] || '').trim() || 'Araştırmacı',
      cerrahlar: String(v[i][2] || '').split(/[,;]/).map(function (x) { return x.trim(); }).filter(Boolean),
      moduller: mods,
    };
  }
  return null;
}
// Primer takip eden uzman: ameliyatı yapan cerraha göre belirlenir (kullanıcı kararı 30.12.2026).
// Ana araştırmacının cerrahları burada; uydu araştırmacılarınki Araştırmacılar sayfasının
// Cerrahlar sütunundan (ör. Dr. Barış Kocaoğlu → Dr. Özer). Kodlar panele GİTMEZ.
const ANA_SORUMLU = { ad: 'Dr. Yiğit Cırdı', cerrahlar: ['Dr. Umut Akgün', 'Dr. Yiğit Cırdı'] };
function sorumluHaritasi_() {
  const out = [ANA_SORUMLU];
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ARS_SHEET);
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 2, sh.getLastRow() - 1, 4).getValues().forEach(function (r) {   // B Ad … E Aktif
    const ad = String(r[0] || '').trim();
    const cer = String(r[1] || '').split(/[,;]/).map(function (x) { return x.trim(); }).filter(Boolean);
    if (!ad || !cer.length || /^hay/i.test(String(r[3] || '').trim())) return;
    out.push({ ad: ad, cerrahlar: cer });
  });
  return out;
}

// ─── Takip planı (dashboard "Takipler" ile aynı kurallar) ───────────────────
// Hasta başına sıradaki doldurulmamış dönem; bir sonraki dönemin günü gelmişse
// önceki kaçırılmış sayılır. Primer takip: cerraha göre, yoksa kaydeden/hekime göre.
const TAKIP_PLAN = {
  omuz:  [['6. Hafta', 42, '6w'], ['6. Ay', 180, '6m']],
  acl:   [['6. Ay', 180, '6m'], ['1. Yıl', 365, '1y'], ['2. Yıl', 730, '2y']],
  kalca: [['3. Ay', 90, '3m'], ['6. Ay', 180, '6m'], ['12. Ay', 365, '12m']],
};
function takipListesi_(kim) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const S = function (v) { return String(v == null ? '' : v).trim(); };
  const gun = function (v) {
    if (v instanceof Date) return Utilities.formatDate(v, 'Europe/Istanbul', 'yyyy-MM-dd');
    const t = S(v), m = t.match(/^(\d{1,2})\.(\d{1,2})\.(\d{4})/);
    if (m) return m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
    return /^\d{4}-\d{2}-\d{2}/.test(t) ? t.slice(0, 10) : '';
  };
  const pk = function (v) { return S(v).toUpperCase().replace(/\s+/g, ''); };
  const rows = function (name) {
    const sh = ss.getSheetByName(name);
    return sh && sh.getLastRow() >= 2 ? sh.getDataRange().getValues().slice(1) : [];
  };
  const har = sorumluHaritasi_();
  const UNV = /^((prof|doç|doc|op|uzm|dr)\.?\s*)+/i;
  const key = function (v) { return S(v).replace(/\s+/g, ' ').replace(UNV, '').trim().toLocaleLowerCase('tr'); };
  function sorumlu(cerrah, kaydeden, hekim) {
    const k = key(cerrah);
    if (k) for (let i = 0; i < har.length; i++)
      if (har[i].cerrahlar.some(function (c) { return key(c) === k; })) return har[i].ad;
    if (S(kaydeden) === 'Ana araştırmacı') return har[0].ad;
    const adlar = [kaydeden, hekim];
    for (let j = 0; j < adlar.length; j++) {
      const h = key(adlar[j]);
      if (h.length < 3) continue;
      for (let i = 0; i < har.length; i++) { const a = key(har[i].ad); if (a === h || a.indexOf(h + ' ') === 0) return har[i].ad; }
    }
    return '';
  }
  const mod = function (m) { return kim.rol === 'ana' || kim.moduller.indexOf(m) > -1; };
  const L = [];

  if (mod('omuz')) {
    const om = {};
    const ok = function (id, ad) { return pk(id) || ('ad:' + S(ad).toLocaleLowerCase('tr')); };
    rows(RC_SHEET).forEach(function (r) {
      if (!S(r[2]) && !S(r[3])) return;
      om[ok(r[2], r[3])] = { modul: 'omuz', ad: S(r[3]), id: S(r[2]), taraf: S(r[11]), tani: S(r[RC_DOC_COL + 1]),
        amel: gun(r[RC_DOC_COL + 11]), hekim: S(r[RC_DOC_COL - 1]), tel: S(r[RC_TEL_COL - 1]),
        cerrah: S(r[RC_CERRAH_COL - 1]), kaydeden: S(r[RC_KAYDEDEN_COL - 1]), vaka: S(r[RC_VAKA_COL - 1]), done: {} };
    });
    [DEFAULT_SHEET].concat(Object.keys(DIAG_SHEETS).map(function (k) { return DIAG_SHEETS[k]; })).forEach(function (n) {
      rows(n).forEach(function (r) {
        if (!S(r[3]) && !S(r[4])) return;
        const k = ok(r[3], r[4]);
        let p = om[k];
        if (!p) p = om[k] = { modul: 'omuz', ad: S(r[4]), id: S(r[3]), taraf: S(r[8]), tani: S(r[5]), amel: '',
                              hekim: '', tel: '', cerrah: '', kaydeden: '', vaka: '', done: {} };
        if (!p.amel) p.amel = gun(r[6]);
        if (!p.tel) p.tel = S(r[TEL_COL - 1]);
        let fu = S(r[20]);
        if (['Pre-op', '6. Hafta', '6. Ay'].indexOf(fu) < 0) {
          const d = r[7] === '' || r[7] == null ? null : Number(r[7]);
          fu = d === null || d <= 0 ? 'Pre-op' : d <= 100 ? '6. Hafta' : '6. Ay';
        }
        p.done[fu] = 1;
      });
    });
    Object.keys(om).forEach(function (k) { L.push(om[k]); });
  }
  const aclDone = {};
  if (mod('acl')) rows(ACL_FU_SHEET).forEach(function (r) {
    const k = pk(r[2]); if (!k) return;
    (aclDone[k] = aclDone[k] || {})[S(r[7])] = 1;
  });
  if (mod('acl')) rows(ACL_SHEET).forEach(function (r) {
    if (!S(r[2]) && !S(r[3])) return;
    L.push({ modul: 'acl', done: aclDone[pk(r[2])] || {}, ad: S(r[3]), id: S(r[2]), taraf: S(r[14]),
      tani: S(r[87]) === 'Revizyon' ? 'ACL revizyonu' : 'ACL rekonstrüksiyonu', amel: gun(r[70]), hekim: S(r[47]),
      tel: S(r[ACL_TEL_COL - 1]), cerrah: S(r[ACL_CERRAH_COL - 1]), kaydeden: S(r[ACL_KAYDEDEN_COL - 1]) });
  });
  if (mod('kalca')) {
    const hk = {};
    rows(HIP_OP_SHEET).forEach(function (r) {
      const k = (S(r[1]) || S(r[2])).toLowerCase();
      if (!k) return;
      hk[k] = { modul: 'kalca', ad: S(r[2]), id: S(r[1]), taraf: S(r[4]), tani: 'Kalça artroskopisi', amel: gun(r[5]),
        hekim: '', tel: S(r[HIP_TEL_COL - 1]), cerrah: S(r[HIP_CERRAH_COL - 1]), kaydeden: S(r[HIP_KAYDEDEN_COL - 1]), done: {} };
    });
    rows(HIP_SHEET).forEach(function (r) {
      const k = (S(r[3]) || S(r[4])).toLowerCase();
      if (!k) return;
      if (!hk[k]) hk[k] = { modul: 'kalca', ad: S(r[4]), id: S(r[3]), taraf: S(r[8]), tani: 'Kalça artroskopisi',
                            amel: gun(r[6]), hekim: '', tel: '', cerrah: '', kaydeden: '', done: {} };
      if (S(r[9])) hk[k].done[S(r[9])] = 1;
    });
    Object.keys(hk).forEach(function (k) { L.push(hk[k]); });
  }

  const bugun = new Date(Utilities.formatDate(new Date(), 'Europe/Istanbul', 'yyyy-MM-dd') + 'T00:00:00Z');
  const hedef = function (iso, g) {
    const d = new Date(iso + 'T00:00:00Z'); d.setUTCDate(d.getUTCDate() + g);
    return { tarih: d.toISOString().slice(0, 10), kalan: Math.round((d - bugun) / 86400000) };
  };
  const items = [], eksik = [];
  L.forEach(function (p) {
    const out = { modul: p.modul, ad: p.ad, id: p.id, taraf: p.taraf, tani: p.tani, amel: p.amel, tel: p.tel,
                  cerrah: p.cerrah, vaka: p.vaka || '', sorumlu: sorumlu(p.cerrah, p.kaydeden, p.hekim) };
    if (!p.amel) { eksik.push(out); return; }
    const plan = TAKIP_PLAN[p.modul];
    for (let i = 0; i < plan.length; i++) {
      if (p.done[plan[i][0]]) continue;
      const h = hedef(p.amel, plan[i][1]);
      const sn = plan[i + 1] && !p.done[plan[i + 1][0]] ? hedef(p.amel, plan[i + 1][1]) : null;
      if (sn && sn.kalan <= 0) continue;
      out.donem = plan[i][0]; out.fu = plan[i][2]; out.hedef = h.tarih; out.kalan = h.kalan;
      items.push(out);
      return;
    }
  });
  // Bu dönem için daha önce link gönderildi mi, hasta açtı mı (Kisa_Linkler kaydı)
  const lk = {};
  rows(LINK_SHEET).forEach(function (r) {
    if (!(r[8] instanceof Date) || !S(r[3]) || !S(r[6])) return;
    const k = pk(r[3]) + '|' + S(r[6]);
    if (!lk[k] || r[8] > lk[k].t) lk[k] = { t: r[8], acildi: Number(r[10]) || 0 };
  });
  items.forEach(function (x) {
    const l = x.fu && lk[pk(x.id) + '|' + x.fu];
    if (l) x.link = { tarih: Utilities.formatDate(l.t, 'Europe/Istanbul', 'yyyy-MM-dd'), acildi: l.acildi };
  });
  items.sort(function (a, b) { return a.kalan - b.kalan; });
  // Uydu araştırmacının kendi adı sorumlu listesinde varsa uygulama onunla açılır
  const ben = kim.rol === 'ana' ? har[0].ad
    : (har.filter(function (x) { return key(x.ad) === key(kim.ad); })[0] || {}).ad || '';
  return { items: items, eksik: eksik, ben: ben };
}

// Cerrah alanına öneri: sayfadaki bütün araştırmacıların cerrah listeleri
function cerrahOneri_() {
  // Araştırmacılar sayfasındaki cerrahlar + kayıtlarda daha önce girilmiş tüm cerrahlar.
  // "Umut Akgün" ile "Dr. Umut Akgün" tek kişi: unvanlı yazım kalır. Sık girilen önce.
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const UNV = /^((prof|doç|doc|op|uzm|dr)\.?\s*)+/i;
  const say = {}, ad = {};
  function ekle(x, w) {
    x = String(x || '').trim().replace(/\s+/g, ' ');
    if (!x) return;
    const k = x.replace(UNV, '').trim().toLocaleLowerCase('tr');
    if (!k) return;
    say[k] = (say[k] || 0) + w;
    if (!ad[k] || (!UNV.test(ad[k]) && UNV.test(x))) ad[k] = x;
  }
  const ars = ss.getSheetByName(ARS_SHEET);
  if (ars && ars.getLastRow() > 1) ars.getRange(2, 3, ars.getLastRow() - 1, 1).getValues()
    .forEach(function (r) { String(r[0] || '').split(/[,;]/).forEach(function (x) { ekle(x, 1); }); });
  [RC_SHEET, ACL_SHEET, HIP_OP_SHEET].forEach(function (n) {
    const sh = ss.getSheetByName(n);
    if (!sh || sh.getLastRow() < 2) return;
    const col = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].indexOf('Cerrah');
    if (col < 0) return;
    sh.getRange(2, col + 1, sh.getLastRow() - 1, 1).getValues().forEach(function (r) { ekle(r[0], 1); });
  });
  return Object.keys(ad).sort(function (a, b) { return (say[b] - say[a]) || ad[a].localeCompare(ad[b], 'tr'); })
    .map(function (k) { return ad[k]; });
}

// E-Tablo menüsü: kodu boş araştırmacılara kod üretir. Kodlar yalnız tabloda durur;
// ana araştırmacı menüyü kendisi çalıştırır ve kodu ilgili kişiye kendisi iletir.
function onOpen() {
  SpreadsheetApp.getUi().createMenu('PROM')
    .addItem('Boş kodlara kod üret', 'kodUret')
    .addToUi();
}
function kodUret() {
  const sh = arsSheet_();
  const last = sh.getLastRow();
  if (last < 2) return;
  const A = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';           // karışan I, O, 0, 1 yok
  const v = sh.getRange(2, 1, last - 1, 2).getValues();
  const var_ = {}; v.forEach(function (r) { if (r[0]) var_[String(r[0]).trim()] = 1; });
  let n = 0;
  for (let i = 0; i < v.length; i++) {
    if (String(v[i][0] || '').trim() || !String(v[i][1] || '').trim()) continue;   // kodu olan / adı boş satır
    let k = '';
    do {
      const b = Utilities.getUuid().replace(/-/g, '');
      k = '';
      for (let j = 0; j < 8; j++) k += A.charAt(parseInt(b.substr(j * 2, 2), 16) % A.length);
    } while (var_[k]);
    var_[k] = 1;
    sh.getRange(i + 2, 1).setNumberFormat('@').setValue(k);
    n++;
  }
  SpreadsheetApp.getUi().alert(n ? n + ' kişiye kod üretildi. Kodu ilgili kişiye kendiniz iletin.' : 'Kodu boş araştırmacı yok.');
}

function izinli_(e, modul) {
  const k = kimlik_(e);
  if (!k) return null;
  if (k.rol === 'ana') return k;                     // ana araştırmacı her modülde (uyku dahil)
  return k.moduller.indexOf(MODUL_AD[modul] || modul) > -1 ? k : null;
}

function unauthorized_() {
  return ContentService
    .createTextOutput(JSON.stringify({ status: 'unauthorized' }))
    .setMimeType(ContentService.MimeType.JSON);
}




// Derinlik ve grade renk kodları — derin ve yüksek grade daha riskli
function colorDepth(sheet, row, col, v) {
  const c = String(v || '') === 'Derin' ? '#fee2e2' : (String(v || '') === 'Yüzeysel' ? '#dcfce7' : null);
  sheet.getRange(row, col).setBackground(c);
}

function colorGrade(sheet, row, col, v) {
  const g = String(v || '').charAt(0);
  const map = { '1': '#dcfce7', '2': '#fef9c3', '3': '#fee2e2' };
  sheet.getRange(row, col).setBackground(map[g] || null);
}



// ═══════════════════════════════════════════════════════════════════════════
// PROM ÇALIŞMALARI — Uyku Pozisyonu ve Omuz Ağrısı
// Bu çalışma diğer modüllerden bağımsız; kendi sayfasında toplanır.
// ═══════════════════════════════════════════════════════════════════════════
const UYKU_SHEET = 'PROM_Uyku_Pozisyonu';
const UYKU_HEADERS = [
  'Zaman Damgası', 'Tarih', 'Hasta ID', 'Ad Soyad', 'Tanı',
  'Cinsiyet', 'Yaş', 'Boy (cm)', 'Kilo (kg)', 'VKİ',
  'Meslek', 'Mesai', 'Dominant El', 'Ek Hastalıklar',
  'Uyku Pozisyonu', 'Pozisyon Kodu', 'Yattığı Kol',
  'Partner', 'Yatak Tarafı',
  'Ağrılı Omuz', 'Ağrı Süresi', 'Gece Uyandırma', 'Sabah Tutukluğu',
  'Geçmiş Omuz Ağrısı', 'Başlangıç', 'Omuza Yük',
  'İzinde Ağrı', 'Hafta Sonu Ağrı', 'Ağrı Saatleri',
  'Pozisyon No', 'Kaynak',
];

function saveUykuRow(data) {
  // n() bu projede global değil, her fonksiyonda ayrı tanımlı
  const n = v => (v !== undefined && v !== null && v !== '') ? Number(v) : '';
  const sheet = ensureSheet(UYKU_SHEET, UYKU_HEADERS, [[4, 150], [5, 160], [11, 140], [14, 200], [15, 130]]);
  const ts = data.timestamp ? new Date(data.timestamp) : new Date();
  sheet.appendRow([
    ts, Utilities.formatDate(ts, 'Europe/Istanbul', 'yyyy-MM-dd'),
    data.patientId || '', data.name || '', data.dx || '',
    data.gender || '', n(data.age), n(data.height), n(data.weight), n(data.bmi),
    data.job || '', data.shift || '', data.dominant || '', data.comorbid || '',
    data.sleepPos || '', data.sleepPosCode || '', data.lieOnArm || '',
    data.partner || '', data.bedSide || '',
    data.painSide || '', data.duration || '', data.nightPain || '', data.stiffness || '',
    data.priorPain || '', data.onset || '', data.load || '',
    data.leavePain || '', data.weekendPain || '', data.painHours || '',
    data.sleepPosId || '', data.src || '',
  ]);
  const row = sheet.getLastRow();
  colorEvetHayir(sheet, row, 22, data.nightPain);
  colorEvetHayir(sheet, row, 23, data.stiffness);
  colorBmi(sheet, row, 10, data.bmi);
}

// Evet = dikkat (kırmızımsı), Hayır = sakin (yeşilimsi)
function colorEvetHayir(sheet, row, col, v) {
  const c = String(v || '') === 'Evet' ? '#fee2e2' : (String(v || '') === 'Hayır' ? '#dcfce7' : null);
  sheet.getRange(row, col).setBackground(c);
}

function colorBmi(sheet, row, col, v) {
  const b = Number(v);
  if (!b) { sheet.getRange(row, col).setBackground(null); return; }
  const c = b < 18.5 ? '#fef9c3' : b < 25 ? '#dcfce7' : b < 30 ? '#fef9c3' : '#fee2e2';
  sheet.getRange(row, col).setBackground(c);
}



// ═══════════════════════════════════════════════════════════════════════════
// ACL AMELİYAT ÖNCESİ — kayıt sistemi uyumlu veri seti
// Sütun düzeni Norveç (NKLR), Kaiser Permanente ve İsveç kayıtlarıyla
// karşılaştırılabilir olacak şekilde seçildi.
// ═══════════════════════════════════════════════════════════════════════════
const ACL_SHEET = 'PROM_ACL_PreOp';
const ACL_HEADERS = [
  'Zaman Damgası', 'Tarih', 'Hasta ID', 'Ad Soyad', 'Kaynak',
  'Yaş', 'Cinsiyet', 'Boy (cm)', 'Kilo (kg)', 'VKİ', 'Dominant Bacak', 'Sigara',
  'Yaralanma Tarihi', 'Geçen Gün', 'Taraf',
  'Spor', 'Düzey', 'Zemin', 'Ortam',
  'Haftada Kez', 'Seans (dk)', 'Yılda Ay', 'Kaç Yıldır', 'Haftalık Saat', 'Toplam Saat',
  'Mekanizma', 'Durum',
  'Pop Sesi', 'Devam Edebildi', 'İlk 24s Şişlik',
  'Önceki ACL (aynı)', 'Önceki ACL (karşı)', 'Önceki Diz Yaralanması', 'Ailede ACL',
  'Yoğunluk Artışı', 'Önleyici Program',
  'Tegner (öncesi)', 'Tegner (şimdi)',
  'KOOS Belirti', 'KOOS Ağrı', 'KOOS GYA', 'KOOS Spor', 'KOOS YK', 'Marx',
  'KOOS ham', 'Marx ham',
  // ─── Hekim bölümü — hasta satırına sonradan yazılır ───
  'Vaka No', 'Hekim', 'Hekim Kayıt Zamanı',
  'Ekstansiyon Defisiti', 'Fleksiyon (°)', 'Efüzyon', 'Lachman', 'Pivot Shift',
  'Uyluk Atrofisi (cm)', 'MCL', 'PCL / PLK', 'Muayene Not',
  'MM Yırtık', 'MM Yeri', 'MM Tipi', 'LM Yırtık', 'LM Yeri', 'LM Tipi',
  'Kıkırdak Bölge', 'Kıkırdak ICRS', 'Kemik Kontüzyonu', 'Segond',
  'MR Diğer Bağ', 'MR Not',
  'Ameliyat Tarihi', 'Greft', 'Greft Çapı (mm)',
  'MM Girişim', 'LM Girişim', 'Ramp Tamiri', 'Ek Lateral Prosedür', 'Kıkırdak Girişimi',
  'İntra-op Not', 'Komplikasyon', 'Hekim Tamamlandı',
  // ─── Düzenleme izi ───
  'Veri Düzenleyen', 'Düzenleme Zamanı', 'Düzenlenen Alanlar',
  'Telefon',
  'Cerrah',      // ameliyatı yapan (anketi toplayan araştırmacıdan farklı olabilir)
  'Kaydeden',    // hekim bölümünü son kaydeden araştırmacı (giriş kodundan)
  // ─── Revizyon (21.12.2026 sonrası) — primer vakada boş kalır ───
  'Ameliyat Tipi',                                   // Primer / Revizyon — hekim vakayı açarken seçer
  // hastanın beyanı
  'Önceki ACL Ameliyatı Sayısı', 'İlk ACL Ameliyatı Yılı', 'Son ACL Ameliyatı Yılı',
  'Önceki Ameliyat Yeri', 'Yeniden Kopma Durumu', 'Önceki Ameliyat Sonrası Spora Dönüş',
  // hekimin girdiği
  'Revizyon Sırası', 'Önceki Greft', 'Önceki Fiksasyon', 'Önceki Lateral Prosedür',
  'Femoral Tünel', 'Tibial Tünel', 'Tünel Genişlemesi', 'Tibial Slope (°)',
  'Yetmezlik Nedeni', 'Revizyon Aşaması', 'Ek Osteotomi',
];
const ACL_TEL_COL = 85, ACL_CERRAH_COL = 86, ACL_KAYDEDEN_COL = 87;
const ACL_TIP_COL = 88, ACL_REV_HASTA_COL = 89, ACL_REV_HEKIM_COL = 95;
function aclRevHasta_(d) {
  const n = v => (v !== undefined && v !== null && v !== '') ? Number(v) : '';
  return [d.revN || '', n(d.revYil), n(d.revYilSon), d.revYer || '', d.revOlay || '', d.revSpor || ''];
}

// Vaka No hasta satırı yazılırken üretilir; hekim girişi bu anahtarla aynı satırı bulur.
const ACL_VAKA_COL = 47;            // 'Vaka No' sütunu (1 tabanlı)
const ACL_DOC_COL  = 48;            // hekim alanları buradan başlar
const ACL_DOC_LEN  = 34;            // 'Hekim' … 'Hekim Tamamlandı'

// Hastanın kendi doldurduğu bölümden SONRADAN düzeltilebilecek alanlar.
// KOOS / Marx / Tegner bilerek yok: onlar hastanın beyanı, hekim değiştiremez.
const ACL_EDIT_COLS = {
  patientId: 3, name: 4, age: 6, gender: 7, height: 8, weight: 9,
  dominant: 11, smoke: 12, injDate: 13, side: 15,
  sport: 16, level: 17, surface: 18, setting: 19,
  freqWeek: 20, sessionMin: 21, monthsYear: 22, yearsPlaying: 23,
  mechanism: 26, situation: 27, pop: 28, continued: 29, swelling: 30,
  priorAclSame: 31, priorAclOther: 32, priorKnee: 33, familyAcl: 34,
  rampUp: 35, preventionProg: 36,
};
const ACL_EDIT_NUM = ['age', 'height', 'weight', 'freqWeek', 'sessionMin', 'monthsYear', 'yearsPlaying'];
const ACL_AUDIT_COL = 82;           // 'Veri Düzenleyen' … 'Düzenlenen Alanlar'

function newVakaNo_() {
  return 'ACL-' + Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase();
}

function saveAclRow(data) {
  // Protokol no eşleştirme anahtarı; büyük/küçük harf farkı iki ayrı hasta yaratmasın
  data.patientId = String(data.patientId || '').trim().toUpperCase();
  const n = v => (v !== undefined && v !== null && v !== '') ? Number(v) : '';
  const sheet = ensureSheet(ACL_SHEET, ACL_HEADERS, [[4, 150], [5, 150], [16, 150], [17, 180], [45, 240]]);
  const ts = data.timestamp ? new Date(data.timestamp) : new Date();
  const hasta = [
    ts, Utilities.formatDate(ts, 'Europe/Istanbul', 'yyyy-MM-dd'),
    data.patientId || '', data.name || '', data.src || '',
    n(data.age), data.gender || '', n(data.height), n(data.weight), n(data.bmi),
    data.dominant || '', data.smoke || '',
    data.injDate || '', n(data.daysSinceInjury), data.side || '',
    data.sport || '', data.level || '', data.surface || '', data.setting || '',
    n(data.freqWeek), n(data.sessionMin), n(data.monthsYear), n(data.yearsPlaying),
    n(data.hoursWeek), n(data.hoursTotal),
    data.mechanism || '', data.situation || '',
    data.pop || '', data.continued || '', data.swelling || '',
    data.priorAclSame || '', data.priorAclOther || '', data.priorKnee || '', data.familyAcl || '',
    data.rampUp || '', data.preventionProg || '',
    n(data.tegnerPre), n(data.tegnerNow),
    n(data.koosS), n(data.koosP), n(data.koosA), n(data.koosSP), n(data.koosQ), n(data.marx),
    data.koosRaw || '', data.marxRaw || '',
  ];

  // Bir protokol no = bir ACL vakası. Aynı protokolle yeniden gelen anket
  // yeni satır açmaz, o satırın hasta bölümünü yeniden yazar — hekim verisi ve
  // Vaka No korunur. Hekimin anketsiz açtığı satır da böylece kendiliğinden dolar.
  // Karşı diz ayrı bir vakadır: taraf tutmuyorsa eşleştirme yapılmaz.
  let row = 0, yeniden = false;
  const last = sheet.getLastRow();
  if (protKey_(data.patientId) && last >= 2) {
    const v = sheet.getRange(2, 1, last - 1, ACL_HEADERS.length).getValues();
    const i = bulSatir_(v, 2, 14, data.patientId, data.side);   // karşı diz → ayrı vaka
    if (i > -1) {
      row = i + 2;
      yeniden = v[i][38] !== '' && v[i][38] !== null;           // KOOS doluysa anket tekrar dolduruluyor
    }
  }
  if (row) {
    hasta[2] = sheet.getRange(row, 3).getValue() || hasta[2];   // protokol ilk yazıldığı biçimde kalsın
    sheet.getRange(row, 1, 1, hasta.length).setValues([hasta]);
    if (yeniden) {
      // Hangi satırın üzerine yazıldığı kayda geçsin
      const iz = sheet.getRange(row, ACL_AUDIT_COL, 1, 3).getValues()[0];
      sheet.getRange(row, ACL_AUDIT_COL, 1, 3).setValues([[
        iz[0] || 'hasta',
        new Date(),
        ('Anket yeniden dolduruldu' + (iz[2] ? ' · ' + iz[2] : '')).slice(0, 2000),
      ]]);
    }
  } else {
    sheet.appendRow(hasta.concat([newVakaNo_()]).concat(new Array(ACL_DOC_LEN).fill('')));
    row = sheet.getLastRow();
  }
  if (data.phone) sheet.getRange(row, ACL_TEL_COL).setNumberFormat('@').setValue(String(data.phone));
  if (data.rev) sheet.getRange(row, ACL_REV_HASTA_COL, 1, 6).setValues([aclRevHasta_(data)]);
  colorGecenGun(sheet, row, 14, data.daysSinceInjury);
  [39, 40, 41, 42, 43].forEach(function (c) { colorKoos(sheet, row, c); });
}

// Hastaya Tegner yeniden soruldu (form-acl.html?yalniz=tegner): yalnız iki Tegner hücresi
// yeni yanıtla değiştirilir, diğer yanıtlara dokunulmaz. Kullanıcı kararı: eski değer hiçbir
// yerde tutulmaz (veri karışıklığı olmasın). Vaka bulunamazsa yeni satır AÇILMAZ.
function saveAclTegner_(d) {
  const sheet = ensureSheet(ACL_SHEET, ACL_HEADERS, [[4, 150], [5, 150], [16, 150], [17, 180], [45, 240]]);
  const last = sheet.getLastRow();
  if (last < 2 || !protKey_(d.patientId)) return;
  const v = sheet.getRange(2, 1, last - 1, ACL_HEADERS.length).getValues();
  const i = bulSatir_(v, 2, 14, d.patientId, d.side);
  if (i < 0) return;
  const n = x => (x === '' || x === null || x === undefined) ? '' : Number(x);
  sheet.getRange(i + 2, 37, 1, 2).setValues([[n(d.tegnerPre), n(d.tegnerNow)]]);   // 37 Tegner (öncesi), 38 Tegner (şimdi)
}

// Anketi primer olarak doldurmuş hastaya yalnız revizyon soruları soruldu
// (form-acl.html?dx=Revizyon-ek): yalnız o altı hücre yazılır. Vaka yoksa satır AÇILMAZ.
// ─── ACL takip anketi (6. ay / 1. yıl / 2. yıl) ─────────────────────────────
// KOOS + Tegner + Marx + IKDC + SF-12 + ACL-RSI (kısa) + spora dönüş / yeniden yaralanma.
// Aynı hasta + aynı dönem yeniden doldurursa satır güncellenir (çift kayıt açılmaz).
const ACL_FU_SHEET = 'PROM_ACL_Takip';
const ACL_FU_HEADERS = ['Zaman Damgası', 'Tarih', 'Hasta ID', 'Ad Soyad', 'Taraf', 'Ameliyat Tarihi', 'Post-op Gün', 'Takip',
  'Spora Dönüş', 'Dönüş (ay)', 'Dönmeme Nedeni', 'Greft Kopması', 'Boşalma', 'Yeniden Ameliyat', 'Yeniden Ameliyat Türü', 'Karşı Diz ÖÇB',
  'Tegner Şimdi', 'KOOS Belirti', 'KOOS Ağrı', 'KOOS Günlük Yaşam', 'KOOS Spor', 'KOOS Yaşam Kalitesi',
  'IKDC', 'SF-12 PCS', 'SF-12 MCS', 'ACL-RSI (kısa)', 'Marx', 'IKDC Önceki İşlev', 'IKDC Şimdiki İşlev',
  'KOOS Ham', 'IKDC Ham', 'SF-12 Ham', 'ACL-RSI Ham', 'Marx Ham', 'Telefon'];
function saveAclFu_(d) {
  const sh = ensureSheet(ACL_FU_SHEET, ACL_FU_HEADERS, [[4, 160], [9, 200], [30, 220]]);
  const n = function (v) { return v !== undefined && v !== null && v !== '' ? Number(v) : ''; };
  const now = new Date();
  const row = [now, Utilities.formatDate(now, 'Europe/Istanbul', 'yyyy-MM-dd'), String(d.patientId || ''), d.name || '',
    d.side || '', d.surgery || '', n(d.daysPostOp), d.followup || '',
    d.rts || '', n(d.rtsMonths), d.rtsReason || '', d.graftRup || '', d.givingWay || '', d.reop || '', d.reopType || '', d.contra || '',
    n(d.tegnerNow), n(d.koosS), n(d.koosP), n(d.koosA), n(d.koosSP), n(d.koosQ),
    n(d.ikdc), n(d.sf12pcs), n(d.sf12mcs), n(d.rsi), n(d.marx), n(d.ikdcPrior), n(d.ikdcNow),
    d.koosRaw || '', d.ikdcRaw || '', d.sfRaw || '', d.rsiRaw || '', d.marxRaw || '', d.phone || ''];
  const last = sh.getLastRow();
  let hedef = last + 1;
  if (last >= 2 && protKey_(d.patientId)) {
    const v = sh.getRange(2, 1, last - 1, 8).getValues();
    for (let i = v.length - 1; i >= 0; i--)
      if (protKey_(v[i][2]) === protKey_(d.patientId) && String(v[i][7]) === String(d.followup || '')) { hedef = i + 2; break; }
  }
  sh.getRange(hedef, 1, 1, row.length).setValues([row]);
  sh.getRange(hedef, 3).setNumberFormat('@').setValue(String(d.patientId || ''));
  // Hasta yeni numara verdiyse ön değerlendirme satırındaki telefonu da güncelle
  if (d.phone && protKey_(d.patientId)) {
    const a = ensureSheet(ACL_SHEET, ACL_HEADERS);
    const al = a.getLastRow();
    if (al >= 2) {
      const ids = a.getRange(2, 3, al - 1, 1).getValues();
      for (let i = 0; i < ids.length; i++)
        if (protKey_(ids[i][0]) === protKey_(d.patientId)) a.getRange(i + 2, ACL_TEL_COL).setNumberFormat('@').setValue(String(d.phone));
    }
  }
}

function saveAclRev_(d) {
  const sheet = ensureSheet(ACL_SHEET, ACL_HEADERS, [[4, 150], [5, 150], [16, 150], [17, 180], [45, 240]]);
  const last = sheet.getLastRow();
  if (last < 2 || !protKey_(d.patientId)) return;
  const v = sheet.getRange(2, 1, last - 1, ACL_HEADERS.length).getValues();
  const i = bulSatir_(v, 2, 14, d.patientId, d.side);
  if (i < 0) return;
  sheet.getRange(i + 2, ACL_REV_HASTA_COL, 1, 6).setValues([aclRevHasta_(d)]);
}

// ─── Hekim girişi ────────────────────────────────────────────────────────────
// Hasta pre-op anketi doldurduğunda satır zaten açılmıştır. Hekim ameliyattan
// sonra müsait olduğunda aynı satırı Vaka No ile bulup kendi bölümünü yazar.
// Hasta hiç doldurmadıysa (vaka=='' ) hekim yeni bir satır açabilir.
function aclDocValues_(d) {
  const n = v => (v !== undefined && v !== null && v !== '') ? Number(v) : '';
  return [
    d.doctor || '', new Date(),
    d.extDeficit || '', n(d.flexion), d.effusion || '', d.lachman || '', d.pivot || '',
    n(d.atrophy), d.mcl || '', d.pcl || '', d.examNote || '',
    d.mmTear || '', d.mmSite || '', d.mmType || '',
    d.lmTear || '', d.lmSite || '', d.lmType || '',
    d.cartSite || '', d.cartIcrs || '', d.contusion || '', d.segond || '',
    d.otherLig || '', d.mrNote || '',
    d.surgDate || '', d.graft || '', n(d.graftDia),
    d.mmProc || '', d.lmProc || '', d.ramp || '', d.lateralProc || '', d.cartProc || '',
    d.opNote || '', d.complication || '', d.done ? 'Evet' : 'Hayır',
  ];
}

function saveAclDoctorRow(data) {
  data.patientId = String(data.patientId || '').trim().toUpperCase();
  const sheet = ensureSheet(ACL_SHEET, ACL_HEADERS, [[4, 150], [5, 150], [16, 150], [17, 180], [45, 240]]);
  const vals = aclDocValues_(data);
  let row = 0;
  const last = sheet.getLastRow();
  if (data.vaka && last >= 2) {
    const keys = sheet.getRange(2, ACL_VAKA_COL, last - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || '').trim() === String(data.vaka).trim()) { row = i + 2; break; }
    }
  }
  // Yeni vaka: önce aynı protokol + taraf aranır (hasta anketi önce gelmiş olabilir)
  if (!row && !data.yeniVaka && protKey_(data.patientId) && last >= 2) {
    const v = sheet.getRange(2, 1, last - 1, ACL_HEADERS.length).getValues();
    const i = bulSatir_(v, 2, 14, data.patientId, data.side);
    if (i > -1) {
      row = i + 2;
      if (!v[i][3] && data.name) sheet.getRange(row, 4).setValue(data.name);
      if (!v[i][14] && data.side) sheet.getRange(row, 15).setValue(data.side);
    }
  }
  if (!row) {
    // Hasta anketi yok — hekim vakayı kendisi açıyor. Kimlik alanları doldurulur,
    // hasta sonradan doldurursa panelden bu satıra bağlanır.
    const ts = new Date();
    const bos = new Array(ACL_HEADERS.length).fill('');
    bos[0] = ts;
    bos[1] = Utilities.formatDate(ts, 'Europe/Istanbul', 'yyyy-MM-dd');
    bos[2] = data.patientId || '';
    bos[3] = data.name || '';
    bos[4] = data.doctor || '';
    bos[14] = data.side || '';
    bos[ACL_VAKA_COL - 1] = data.vaka || newVakaNo_();
    sheet.appendRow(bos);
    row = sheet.getLastRow();
  }
  sheet.getRange(row, ACL_DOC_COL, 1, ACL_DOC_LEN).setValues([vals]);
  sheet.getRange(row, ACL_DOC_COL + ACL_DOC_LEN - 1)
       .setBackground(data.done ? '#dcfce7' : '#fef9c3');
  if ('phone' in data) sheet.getRange(row, ACL_TEL_COL).setNumberFormat('@').setValue(data.phone || '');
  if (data.surgeon !== undefined) sheet.getRange(row, ACL_CERRAH_COL).setValue(String(data.surgeon || ''));
  if (data._kaydeden) sheet.getRange(row, ACL_KAYDEDEN_COL).setValue(data._kaydeden);
  if (data.surgType !== undefined) sheet.getRange(row, ACL_TIP_COL).setValue(String(data.surgType || ''));
  if (data.surgType === 'Revizyon') {
    const n = v => (v !== undefined && v !== null && v !== '') ? Number(v) : '';
    sheet.getRange(row, ACL_REV_HEKIM_COL, 1, 11).setValues([[
      data.revOrder || '', data.prevGraft || '', data.prevFix || '', data.prevLat || '',
      data.femTunnel || '', data.tibTunnel || '', data.tunnelWiden || '', n(data.slope),
      data.failCause || '', data.revStage || '', data.osteotomy || '',
    ]]);
  }
  return String(sheet.getRange(row, ACL_VAKA_COL).getValue() || '');
}

// QR ile gelen hastanın adı eksik/yanlış olabiliyor, hasta no hiç olmuyor,
// yaralanma tarihini yanlış hatırlayabiliyor. Hekim bu alanları düzeltebilsin.
// VKİ, geçen gün ve maruziyet saatleri girdilerden yeniden hesaplanır.
function saveAclPatientEdit(data) {
  if ('patientId' in data) data.patientId = String(data.patientId || '').trim().toUpperCase();
  const sheet = ensureSheet(ACL_SHEET, ACL_HEADERS, [[4, 150], [5, 150], [16, 150], [17, 180], [45, 240]]);
  const last = sheet.getLastRow();
  if (last < 2) throw new Error('kayıt yok');
  let row = 0;
  const keys = sheet.getRange(2, ACL_VAKA_COL, last - 1, 1).getValues();
  for (let i = 0; i < keys.length; i++) {
    if (String(keys[i][0] || '').trim() === String(data.vaka || '').trim()) { row = i + 2; break; }
  }
  if (!row) throw new Error('vaka bulunamadı');

  const degisen = [];
  Object.keys(ACL_EDIT_COLS).forEach(function (k) {
    if (!(k in data)) return;                       // gönderilmeyen alana dokunma
    const col = ACL_EDIT_COLS[k];
    let v = data[k];
    if (ACL_EDIT_NUM.indexOf(k) >= 0) v = (v === '' || v === null) ? '' : Number(v);
    const eski = sheet.getRange(row, col).getValue();
    if (String(eski) !== String(v)) {
      sheet.getRange(row, col).setValue(v);
      degisen.push(ACL_HEADERS[col - 1]);
    }
  });

  const r = sheet.getRange(row, 1, 1, ACL_HEADERS.length).getValues()[0];
  const sayi = c => { const x = Number(r[c - 1]); return isNaN(x) ? 0 : x; };

  // VKİ
  const boy = sayi(8), kilo = sayi(9);
  if (boy > 0 && kilo > 0) sheet.getRange(row, 10).setValue(Math.round(kilo / Math.pow(boy / 100, 2) * 10) / 10);

  // Geçen gün: yaralanmadan anketin doldurulduğu güne
  const yar = r[12], anket = r[1];
  if (yar && anket) {
    const d1 = new Date(yar), d2 = new Date(anket);
    if (!isNaN(d1) && !isNaN(d2)) {
      const g = Math.round((d2 - d1) / 86400000);
      sheet.getRange(row, 14).setValue(g);
      colorGecenGun(sheet, row, 14, g);
    }
  }

  // Maruziyet: haftada kez × seans dk ÷ 60 ; toplam = haftalık × 4,33 × ay × yıl
  const kez = sayi(20), dk = sayi(21), ay = sayi(22), yil = sayi(23);
  if (kez > 0 && dk > 0) {
    const haftalik = Math.round(kez * dk / 60 * 10) / 10;
    sheet.getRange(row, 24).setValue(haftalik);
    if (ay > 0 && yil > 0) sheet.getRange(row, 25).setValue(Math.round(haftalik * 4.33 * ay * yil));
  }

  sheet.getRange(row, ACL_AUDIT_COL, 1, 3)
       .setValues([[data.editor || '', new Date(), degisen.join(', ')]]);
  return degisen;
}

// Telefonda hızlı açılsın diye tam getData yerine hafif vaka listesi.
// Vaka No'su olmayan eski satırlara bu sırada anahtar yazılır.
function aclCaseList() {
  const sheet = ensureSheet(ACL_SHEET, ACL_HEADERS, [[4, 150], [5, 150], [16, 150], [17, 180], [45, 240]]);
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const d = sheet.getRange(2, 1, last - 1, ACL_HEADERS.length).getValues();
  const out = [];
  for (let i = 0; i < d.length; i++) {
    const r = d[i];
    if (!String(r[2] || '').trim() && !String(r[3] || '').trim()) continue;
    let vaka = String(r[ACL_VAKA_COL - 1] || '').trim();
    if (!vaka) { vaka = newVakaNo_(); sheet.getRange(i + 2, ACL_VAKA_COL).setValue(vaka); }
    out.push({
      vaka: vaka,
      ad: String(r[3] || ''), id: String(r[2] || ''),
      tarih: r[1] instanceof Date ? Utilities.formatDate(r[1], 'Europe/Istanbul', 'yyyy-MM-dd') : String(r[1] || ''),
      yaralanma: r[12] instanceof Date ? Utilities.formatDate(r[12], 'Europe/Istanbul', 'yyyy-MM-dd') : String(r[12] || ''),
      gun: r[13] === '' ? null : Number(r[13]),
      taraf: String(r[14] || ''), spor: String(r[15] || ''),
      yas: r[5] === '' ? null : Number(r[5]),
      hastaDoldu: String(r[3] || '').trim() !== '' && r[38] !== '',
      hekim: String(r[ACL_DOC_COL - 1] || ''),
      amelTarih: r[ACL_DOC_COL + 22] instanceof Date
        ? Utilities.formatDate(r[ACL_DOC_COL + 22], 'Europe/Istanbul', 'yyyy-MM-dd')
        : String(r[ACL_DOC_COL + 22] || ''),
      tamam: String(r[ACL_DOC_COL + ACL_DOC_LEN - 2] || '') === 'Evet',
      tel: String(r[ACL_TEL_COL - 1] || ''),
      cerrah: String(r[ACL_CERRAH_COL - 1] || ''),
      tip: String(r[ACL_TIP_COL - 1] || ''),
    });
  }
  return out.reverse();   // en yeni başa
}

function aclCaseDetail(vaka) {
  const sheet = ensureSheet(ACL_SHEET, ACL_HEADERS, [[4, 150], [5, 150], [16, 150], [17, 180], [45, 240]]);
  const last = sheet.getLastRow();
  if (last < 2) return null;
  const keys = sheet.getRange(2, ACL_VAKA_COL, last - 1, 1).getValues();
  for (let i = 0; i < keys.length; i++) {
    if (String(keys[i][0] || '').trim() === String(vaka).trim()) {
      const r = sheet.getRange(i + 2, 1, 1, ACL_HEADERS.length).getValues()[0];
      const o = {};
      for (let c = 0; c < ACL_HEADERS.length; c++) {
        const v = r[c];
        o[ACL_HEADERS[c]] = v instanceof Date
          ? Utilities.formatDate(v, 'Europe/Istanbul', 'yyyy-MM-dd') : v;
      }
      return o;
    }
  }
  return null;
}

// ═══════════════════════════════════════════════════════════════════════════
// ROTATOR MANŞET — AMELİYAT ÖNCESİ DEĞERLENDİRME
// Ölçekler: ASES (0-100) + WORC (0-100), ikisi de yüksek = iyi.
// ACL ile aynı mimari: bir protokol no = bir vaka, satır Vaka No ile anahtarlanır.
// ═══════════════════════════════════════════════════════════════════════════
const RC_SHEET = 'PROM_RC_PreOp';
const RC_HEADERS = [
  'Zaman Damgası', 'Tarih', 'Hasta ID', 'Ad Soyad', 'Kaynak',
  'Yaş', 'Cinsiyet', 'Boy (cm)', 'Kilo (kg)', 'VKİ',
  'Dominant El', 'Taraf', 'Dominant Omuz mu', 'Sigara', 'Ek Hastalık',
  'Şikâyet Süresi (ay)', 'Başlangıç', 'Travma Tarihi', 'Travmadan Geçen Gün',
  'İş Kazası / Meslek Hastalığı', 'İş Yükü',
  'Gece Ağrısı', 'Ağrılı Omuz Üzerine Yatabiliyor', 'İstirahat Ağrısı', 'Haftada Kaç Gece',
  'Fizik Tedavi', 'Enjeksiyon Sayısı', 'Son Enjeksiyon',
  'Önceki Ameliyat (aynı omuz)', 'Karşı Omuz', 'Boyun Sorunu',
  'ASES Ağrı (0-10)', 'ASES',
  'WORC Belirti', 'WORC Spor', 'WORC İş', 'WORC Yaşam', 'WORC Duygu', 'WORC',
  'Beklenti', 'Beklenen Düzelme (%)',
  'ASES ham', 'WORC ham', 'Vaka No',
  // ─── Sigara ayrıntısı, spor ve uyku ───
  'Sigara (adet/gün)', 'Sigara (yıl)', 'Paket-Yıl', 'Bıraktı (yıl önce)',
  'Spor Yapıyor', 'Spor', 'Spor Düzeyi', 'Spor Haftada Kez', 'Spor Kaç Yıldır',
  'Baş Üstü Kol Kullanımı',
  'Uyku Pozisyonu', 'Pozisyon No', 'Pozisyon Tipi', 'Yattığı Kol',
  'Yatak Partneri', 'Yatağın Tarafı', 'Ağrı Saat Dilimi',
  'Meslek', 'Mesai Saatleri', 'Sabah Tutukluğu', 'Önceki Omuz Ağrısı',
  'İzinde Ağrı', 'Hafta Sonu Ağrı',
  // ─── Hekim bölümü — vakayı hekim açar, tanıyı hekim koyar ───
  'Hekim', 'Hekim Kayıt Zamanı', 'Tanı',
  'Yırtık Tipi', 'Tutulan Tendonlar', 'Yırtık Boyutu (mm)', 'Retraksiyon (Patte)',
  'Goutallier', 'Akromion Tipi', 'Biseps', 'AC Eklem', 'MR Not',
  'Ameliyat Tarihi', 'Teknik', 'Ankraj Sayısı', 'Ek İşlem', 'Tamir Derecesi',
  'İntra-op Not', 'Komplikasyon', 'Hekim Tamamlandı',
  'Telefon',
  'Cerrah',      // ameliyatı yapan (anketi toplayan araştırmacıdan farklı olabilir)
  'Kaydeden',    // hekim bölümünü son kaydeden araştırmacı (giriş kodundan)
  // ─── İnstabilite (Bankart) — hastanın yanıtları ───
  'Çıkık Sayısı', 'İlk Çıkık Yaşı', 'Son Çıkık', 'Yerine Oturma', 'Yarı Çıkık / Kayma', 'Uykuda / Günlük İşte Çıkma',
  'Oluş Mekanizması',   // travmatik (spor / spor dışı / nöbet) mı, travmasız mı
  // ─── İnstabilite (Bankart) — hekim ───
  'Çıkık Sayısı (hekim)', 'İnstabilite Yönü', 'Apprehension', 'Beighton (0-9)',
  'Labrum Lezyonu', 'Glenoid Kemik Kaybı (%)', 'Hill-Sachs', 'Track',
];
const RC_INST_HASTA_COL = 91, RC_INST_HEKIM_COL = 98;
const RC_TEL_COL = 88, RC_CERRAH_COL = 89, RC_KAYDEDEN_COL = 90;
const RC_DOC_COL = 68;   // 'Hekim' … 'Hekim Tamamlandı'
const RC_DOC_LEN = 20;
const RC_VAKA_COL = 44;

function saveRcRow(data) {
  data.patientId = String(data.patientId || '').trim().toUpperCase();
  const n = v => (v !== undefined && v !== null && v !== '') ? Number(v) : '';
  const sheet = ensureSheet(RC_SHEET, RC_HEADERS, [[4, 150], [5, 150], [15, 190], [17, 190], [43, 240], [44, 300]]);
  const ts = data.timestamp ? new Date(data.timestamp) : new Date();
  const hasta = [
    ts, Utilities.formatDate(ts, 'Europe/Istanbul', 'yyyy-MM-dd'),
    data.patientId || '', data.name || '', data.src || '',
    n(data.age), data.gender || '', n(data.height), n(data.weight), n(data.bmi),
    data.dominant || '', data.side || '', data.dominantSide || '',
    data.smoke || '', data.comorbid || '',
    n(data.durationMonths), data.onset || '',
    data.traumaDate || '', n(data.daysSinceTrauma),
    data.workComp || '', data.workLoad || '',
    data.nightPain || '', data.sideLie || '', data.restPain || '', n(data.nightsPerWeek),
    data.physio || '', data.injections || '', data.injectionTiming || '',
    data.prevSurgSame || '', data.prevOther || '', data.neckProb || '',
    n(data.asesPain), n(data.ases),
    n(data.worcS), n(data.worcSp), n(data.worcW), n(data.worcL), n(data.worcE), n(data.worc),
    data.expectGoal || '', n(data.expectPct),
    data.asesRaw || '', data.worcRaw || '',
  ];
  const ek = [
    n(data.smokePerDay), n(data.smokeYears), n(data.packYears), n(data.smokeQuitYears),
    data.sportYes || '', data.sport || '', data.sportLevel || '',
    n(data.sportWeek), n(data.sportYears), data.overheadSport || '',
    data.sleepPos || '', n(data.sleepPosNo), data.sleepPosBase || '',
    data.lieOnArm || '', data.partner || '', data.bedSide || '', data.painHour || '',
    data.job || '', data.shift || '', data.stiffness || '', data.priorPain || '',
    data.leavePain || '', data.weekendPain || '',
  ];

  // Bir protokol no + bir taraf = bir vaka. Aynı omuz için gelen ikinci anket
  // yeni satır açmaz, satırı yeniden yazar. Karşı omuz ayrı vakadır.
  let row = 0;
  const last = sheet.getLastRow();
  if (protKey_(data.patientId) && last >= 2) {
    const v = sheet.getRange(2, 1, last - 1, RC_HEADERS.length).getValues();
    const i = bulSatir_(v, 2, 11, data.patientId, data.side);
    if (i > -1) row = i + 2;
  }
  let yeniKayit = false;
  if (row) {
    hasta[2] = sheet.getRange(row, 3).getValue() || hasta[2];   // protokol ilk yazıldığı biçimde kalsın
    sheet.getRange(row, 1, 1, hasta.length).setValues([hasta]);
    sheet.getRange(row, hasta.length + 2, 1, ek.length).setValues([ek]);   // Vaka No atlanır
  } else {
    yeniKayit = true;
    sheet.appendRow(hasta
      .concat(['RC-' + Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase()])
      .concat(ek));
    row = sheet.getLastRow();
  }

  // Bu hastalar uyku çalışmasının tam da hedef kitlesi. Aynı yanıtlardan
  // uyku sayfasına da bir satır yazıyoruz ki çalışma bu kayıtlardan beslensin.
  // DİKKAT: akış hekimle başladığı için hasta anketi HER ZAMAN mevcut satıra
  // birleşir; eski "yalnız yeni satırda aynala" koşulu bu yüzden hiç çalışmıyordu.
  // Artık ölçüt uyku sayfasında o vakanın bulunup bulunmadığı — tekrar
  // gönderimde kayıt çoğalmaz, hekim vakayı önce açmışsa da kaybedilmez.
  if (data.sleepPos && !uykuVarMi_(data.patientId, data.side)) {
    try { aynalaUyku_(data); } catch (err) {}
  }

  // Çıkık öyküsü yalnız Bankart anketinde sorulur
  if (data.dislN !== undefined && data.dislN !== '')
    sheet.getRange(row, RC_INST_HASTA_COL, 1, 7).setValues([[n(data.dislN), n(data.dislAge),
      data.dislLast || '', data.dislReduce || '', data.sublux || '', data.dislEasy || '', data.instMech || '']]);

  // Hastanın verdiği telefon vakaya yazılır (boş gelirse hekimin girdiği kalır)
  if (data.phone) sheet.getRange(row, RC_TEL_COL).setNumberFormat('@').setValue(String(data.phone));
  colorSure(sheet, row, 16, data.durationMonths);
  colorEnj(sheet, row, 27, data.injections, data.injectionTiming);
  [33, 34, 35, 36, 37, 38, 39].forEach(function (c) { colorKoos(sheet, row, c); });   // ASES + 6 WORC
}

// ─── Omuz hekim girişi ───────────────────────────────────────────────────
// Akış hekimle başlar: vakayı açar, tanıyı koyar, kendi bölümünü doldurur,
// sonra hastaya o vakanın QR'ı gider. Anket geldiğinde aynı satıra yazılır.
function rcDocValues_(d) {
  const n = v => (v !== undefined && v !== null && v !== '') ? Number(v) : '';
  return [
    d.doctor || '', new Date(), d.diag || '',
    d.tearType || '', d.tendons || '', n(d.tearSize), d.patte || '',
    d.goutallier || '', d.acromion || '', d.biceps || '', d.acJoint || '', d.mrNote || '',
    d.surgDate || '', d.technique || '', n(d.anchors), d.extraProc || '',
    d.repairGrade || '', d.opNote || '', d.complication || '',
    d.done ? 'Evet' : 'Hayır',
  ];
}

function saveRcDoctorRow(data) {
  data.patientId = String(data.patientId || '').trim().toUpperCase();
  const sheet = ensureSheet(RC_SHEET, RC_HEADERS, [[4, 150], [5, 150], [15, 190], [17, 190], [43, 240], [44, 300]]);
  const vals = rcDocValues_(data);
  let row = 0;
  const last = sheet.getLastRow();
  if (data.vaka && last >= 2) {
    const keys = sheet.getRange(2, RC_VAKA_COL, last - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0] || '').trim() === String(data.vaka).trim()) { row = i + 2; break; }
    }
  }
  // Vaka numarası yoksa (yeni vaka) önce aynı protokol + taraf aranır: hasta anketi
  // önce gelmiş olabilir. Bulunursa yeni satır açılmaz, hekim bölümü oraya yazılır.
  if (!row && !data.yeniVaka && protKey_(data.patientId) && last >= 2) {
    const v = sheet.getRange(2, 1, last - 1, RC_HEADERS.length).getValues();
    const i = bulSatir_(v, 2, 11, data.patientId, data.side);
    if (i > -1) {
      row = i + 2;
      if (!v[i][3] && data.name) sheet.getRange(row, 4).setValue(data.name);
      if (!v[i][11] && data.side) sheet.getRange(row, 12).setValue(data.side);
    }
  }
  if (!row) {
    const ts = new Date();
    const bos = new Array(RC_HEADERS.length).fill('');
    bos[0] = ts;
    bos[1] = Utilities.formatDate(ts, 'Europe/Istanbul', 'yyyy-MM-dd');
    bos[2] = data.patientId || '';
    bos[3] = data.name || '';
    bos[4] = data.doctor || '';
    bos[11] = data.side || '';
    bos[RC_VAKA_COL - 1] = data.vaka || ('RC-' + Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase());
    sheet.appendRow(bos);
    row = sheet.getLastRow();
  }
  sheet.getRange(row, RC_DOC_COL, 1, RC_DOC_LEN).setValues([vals]);
  sheet.getRange(row, RC_DOC_COL + RC_DOC_LEN - 1).setBackground(data.done ? '#dcfce7' : '#fef9c3');
  // inst işaretini yalnız yeni sürüm yollar: eski açık kalmış uygulama bu alanları silmesin
  if (data.inst) {
    const s = v => (v !== undefined && v !== null && v !== '') ? Number(v) : '';
    sheet.getRange(row, RC_INST_HEKIM_COL, 1, 8).setValues([[s(data.dislDoc), data.instDir || '',
      data.appreh || '', s(data.beighton), data.labrum || '', s(data.glenLoss), data.hillSachs || '',
      data.hillSachs === 'Var' ? (data.track || '') : '']]);
  }
  if ('phone' in data) sheet.getRange(row, RC_TEL_COL).setNumberFormat('@').setValue(data.phone || '');
  if (data.surgeon !== undefined) sheet.getRange(row, RC_CERRAH_COL).setValue(String(data.surgeon || ''));
  if (data._kaydeden) sheet.getRange(row, RC_KAYDEDEN_COL).setValue(data._kaydeden);
  return String(sheet.getRange(row, RC_VAKA_COL).getValue() || '');
}

function rcCaseList() {
  const sheet = ensureSheet(RC_SHEET, RC_HEADERS, [[4, 150], [5, 150], [15, 190], [17, 190], [43, 240], [44, 300]]);
  const last = sheet.getLastRow();
  if (last < 2) return [];
  const d = sheet.getRange(2, 1, last - 1, RC_HEADERS.length).getValues();
  const out = [];
  for (let i = 0; i < d.length; i++) {
    const r = d[i];
    if (!String(r[2] || '').trim() && !String(r[3] || '').trim()) continue;
    let vaka = String(r[RC_VAKA_COL - 1] || '').trim();
    if (!vaka) {
      vaka = 'RC-' + Utilities.getUuid().replace(/-/g, '').slice(0, 8).toUpperCase();
      sheet.getRange(i + 2, RC_VAKA_COL).setValue(vaka);
    }
    out.push({
      vaka: vaka, ad: String(r[3] || ''), id: String(r[2] || ''),
      tarih: r[1] instanceof Date ? Utilities.formatDate(r[1], 'Europe/Istanbul', 'yyyy-MM-dd') : String(r[1] || ''),
      taraf: String(r[11] || ''), yas: r[5] === '' ? null : Number(r[5]),
      tani: String(r[RC_DOC_COL + 1] || ''),
      hekim: String(r[RC_DOC_COL - 1] || ''),
      hastaDoldu: r[32] !== '' && r[32] !== null,     // sütun 33 = ASES skoru
      ases: r[32] === '' || r[32] === null ? null : Number(r[32]),
      amelTarih: r[RC_DOC_COL + 11] instanceof Date
        ? Utilities.formatDate(r[RC_DOC_COL + 11], 'Europe/Istanbul', 'yyyy-MM-dd')
        : String(r[RC_DOC_COL + 11] || ''),
      tamam: String(r[RC_DOC_COL + RC_DOC_LEN - 2] || '') === 'Evet',
      tel: String(r[RC_TEL_COL - 1] || ''),
      cerrah: String(r[RC_CERRAH_COL - 1] || ''),
    });
  }
  return out.reverse();
}

function rcCaseDetail(vaka) {
  const sheet = ensureSheet(RC_SHEET, RC_HEADERS, [[4, 150], [5, 150], [15, 190], [17, 190], [43, 240], [44, 300]]);
  const last = sheet.getLastRow();
  if (last < 2) return null;
  const keys = sheet.getRange(2, RC_VAKA_COL, last - 1, 1).getValues();
  for (let i = 0; i < keys.length; i++) {
    if (String(keys[i][0] || '').trim() === String(vaka).trim()) {
      const r = sheet.getRange(i + 2, 1, 1, RC_HEADERS.length).getValues()[0];
      const o = {};
      for (let c = 0; c < RC_HEADERS.length; c++) {
        const v = r[c];
        o[RC_HEADERS[c]] = v instanceof Date
          ? Utilities.formatDate(v, 'Europe/Istanbul', 'yyyy-MM-dd') : v;
      }
      return o;
    }
  }
  return null;
}

// Omuz ilk değerlendirmesini uyku çalışmasının biçimine çevir
function uykuSure_(ay) {
  const a = Number(ay);
  if (!a && a !== 0) return '';
  return a < 1 ? '1 aydan az' : a < 3 ? '1 – 3 ay' : a < 6 ? '3 – 6 ay'
       : a < 12 ? '6 – 12 ay' : a < 24 ? '1 – 2 yıl' : '2 yıldan uzun';
}

// Uyku sayfasında bu vakanın ilk değerlendirme satırı var mı?
// Anahtar: protokol no + ağrılı omuz + kaynak. Karşı omuz ayrı vakadır.
function uykuVarMi_(prot, taraf) {
  if (!prot) return false;
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(UYKU_SHEET);
  if (!sh) return false;
  const last = sh.getLastRow();
  if (last < 2) return false;
  const v = sh.getRange(2, 1, last - 1, UYKU_HEADERS.length).getValues();
  const p = String(prot).trim().toUpperCase();
  const t = String(taraf || '').trim().toLowerCase();
  for (let i = 0; i < v.length; i++) {
    if (String(v[i][2] || '').trim().toUpperCase() !== p) continue;
    if (String(v[i][30] || '') !== 'Omuz ilk değerlendirme') continue;
    const rt = String(v[i][19] || '').trim().toLowerCase();
    if (rt && t && rt !== t) continue;
    return true;
  }
  return false;
}

function aynalaUyku_(d) {
  saveUykuRow({
    timestamp: d.timestamp, patientId: d.patientId, name: d.name, dx: 'Rotator manşet',
    gender: d.gender, age: d.age, height: d.height, weight: d.weight, bmi: d.bmi,
    job: d.job, shift: d.shift, dominant: d.dominant, comorbid: d.comorbid,
    sleepPos: d.sleepPos, sleepPosCode: d.sleepPosBase, sleepPosId: d.sleepPosNo,
    lieOnArm: d.lieOnArm, partner: d.partner, bedSide: d.bedSide,
    painSide: d.side, duration: uykuSure_(d.durationMonths),
    nightPain: d.nightPain, stiffness: d.stiffness, priorPain: d.priorPain,
    onset: String(d.onset || '').indexOf('Travma') === 0 ? 'Travma sonrası' : 'Kendiliğinden',
    load: String(d.workLoad || '') === 'Masa başı' ? 'Hayır' : 'Evet',
    leavePain: d.leavePain, weekendPain: d.weekendPain, painHours: d.painHour,
    src: 'Omuz ilk değerlendirme',
  });
}

// Şikâyet süresi uzadıkça onarım ve iyileşme şansı düşüyor
function colorSure(sheet, row, col, ay) {
  const a = Number(ay);
  if (!a && a !== 0) { sheet.getRange(row, col).setBackground(null); return; }
  sheet.getRange(row, col).setBackground(a <= 6 ? '#dcfce7' : a <= 12 ? '#fef9c3' : '#fee2e2');
}

// Çok sayıda veya son 6 ay içindeki kortikosteroid enjeksiyonu retear riskini artırıyor
function colorEnj(sheet, row, col, sayi, zaman) {
  const s = String(sayi || ''), z = String(zaman || '');
  if (!s || s === 'Hiç olmadım') { sheet.getRange(row, col).setBackground(null); return; }
  const cok = s === '2 kez' || s === '3 ve üzeri';
  const yakin = z === 'Son 3 ay içinde' || z === '3–6 ay önce';
  sheet.getRange(row, col).setBackground(cok && yakin ? '#fee2e2' : (cok || yakin) ? '#fef9c3' : null);
}

// Yaralanma-ameliyat arası süre: 6 ay üstü menisküs riski belirgin artıyor
function colorGecenGun(sheet, row, col, v) {
  const g = Number(v);
  if (!g && g !== 0) { sheet.getRange(row, col).setBackground(null); return; }
  sheet.getRange(row, col).setBackground(g <= 90 ? '#dcfce7' : g <= 180 ? '#fef9c3' : '#fee2e2');
}

function colorKoos(sheet, row, col) {
  const v = Number(sheet.getRange(row, col).getValue());
  if (!v && v !== 0) return;
  sheet.getRange(row, col).setBackground(v >= 75 ? '#dcfce7' : v >= 50 ? '#fef9c3' : '#fee2e2');
}
