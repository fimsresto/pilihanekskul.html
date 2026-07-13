/**
 * BACKEND PEMILIHAN EKSTRAKURIKULER PENDAMPING
 * ---------------------------------------------
 * Cara pasang:
 * 1. Buat Google Sheet baru (boleh kosong).
 * 2. Menu Extensions > Apps Script.
 * 3. Hapus isi default, tempel seluruh isi file ini.
 * 4. Ganti ADMIN_PASSWORD di bawah dengan kata sandi Anda sendiri.
 * 5. Deploy > New deployment > pilih tipe "Web app".
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 6. Salin URL Web App yang muncul, tempelkan ke file HTML (APPS_SCRIPT_URL).
 *
 * Sheet "Signups" akan dibuat otomatis saat pertama kali dipakai.
 */

// ====== KONFIGURASI — SILAKAN DIUBAH SESUAI KEBUTUHAN ======

// Ganti kata sandi admin ini. Ini disimpan di server (Apps Script), TIDAK terlihat
// oleh pengguna biasa yang membuka halaman web-nya.
const ADMIN_PASSWORD = 'admin0012026';

const SHEET_NAME = 'Signups';

const ACTIVITIES = [
  { id: 'tub-paskibra', name: 'TUB - BB/PASKIBRA', capacity: 70 },
  { id: 'pks', name: 'PKS', capacity: 30 },
  { id: 'pmr', name: 'PMR', capacity: 50 },
  { id: 'taekwondo', name: 'Taekwondo', capacity: 50 },
  { id: 'pencak-silat', name: 'Pencak Silat', capacity: 60 },
  { id: 'seni-tari', name: 'Seni Tari', capacity: 60 },
  { id: 'karawitan', name: 'Karawitan', capacity: 40 },
  { id: 'jurnalistik', name: 'Jurnalistik', capacity: 40 },
  { id: 'tahfidz', name: 'Tahfidz', capacity: 25 },
  { id: 'safety-riding', name: 'Safety Ridding', capacity: 30 },
  { id: 'bola-voly', name: 'Bola Voly', capacity: 60 },
  { id: 'futsal', name: 'Futsal', capacity: 70 },
  { id: 'hadroh', name: 'Hadroh', capacity: 30 },
  { id: 'musik', name: 'Musik', capacity: 30 },
  { id: 'badminton', name: 'Badminton', capacity: 50 },
  { id: 'rohani-islam', name: 'Rohani Islam', capacity: 40 },
  { id: 'tenis-meja', name: 'Tenis Meja', capacity: 35 },
  { id: 'drama-teater', name: 'Drama/Teater', capacity: 45 },
  { id: 'paduan-suara', name: 'Paduan Suara', capacity: 40 },
];

const PENDAMPING_LIST = [
  'Adan Bagus Arta Wibowo, S.Kom.',
  'Ady Gunawan Pamungkas, S.Kom.',
  'Afif Eko Saputra, S. Pd.',
  'Agus alfi Makarim, S. Pd',
  'Anik Masykuroh, S.Si.',
  'Ariyanto, S. T.',
  'Bambang Pujyanto, S. T.',
  'Dewi Indriyas Siwi Siswati, S.Pd.',
  'Dewi Indah Lestari, S.Pd.',
  'Dwi Erna Nurlistyawati, S.Pd',
  'Fani Hidayat, S. Pd.',
  'Hari Sukendar, S. Kom',
  'Heri Kristiyawan, S.Kom',
  'Hery Santono, S. Kom, M. Kom.',
  'Ika Feamitha, S. Pd.',
  'Imron Ahmadi, S. T.',
  'Ina Saptaningsih, S. Pd',
  'Indah Purwaningsih, S. Psi.,S.Pd.',
  'Intan Ajeng Pratiwi, S.Pd.',
  'Koptiyanida, S.Pd.',
  'Kusmiyati Maslihatul Umami, S.Pd.I.',
  'Lukman Ariyanto, ST',
  'Muhammad Andri Hamdani, S. Pd',
  'Mungayanah, S. Pd.',
  'Mutaqim, S.Pd.',
  'Nanang Nugroho, S.Pd.',
  'Nurul Hidayati, S. Ag',
  'Paryono, S. d.',
  'Purnomo, S.Pd.',
  'Rahayu Maksum, S.Pd.',
  "Rahmat Ma'ruf, S. T.",
  'Rita Dewi Kusuma Wati, S.Pd.',
  'Rosalina Evy Handayani S, S. T.',
  'Siwi Handayani, S.Pd',
  'Sri Jawarti, S. Pd',
  'Sri Lestari, S.Pd.',
  'Sri Rinaningsih, S.Pd',
  'Sugiyanto, S. Kom',
  'Sumar, S.Pd.',
  'Sunarno, S.T.',
  'Sutino, S.Pd.',
  'Syamsiyah, S.Kom.',
  'Tri Amini, S.Pd.',
  'Tri Joko Budiyono, S. T.',
  'Tutik Fahimah, S.Pd',
  'Tyas Utami, S.Pd',
  'Umi Sadiyah, S.Pd.Kom.',
  'Wakidah Heri Wahyuni, S.Pd',
  'Zuntatik, S.Pd',
];

// ====== INTI APLIKASI — TIDAK PERLU DIUBAH ======

function getSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['ActivityId', 'Name', 'Kelas', 'Timestamp']);
  }
  return sheet;
}

function readAllRows_() {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return [];
  return sheet.getRange(2, 1, lastRow - 1, 4).getValues();
}

function readSignups_() {
  const rows = readAllRows_();
  const signups = {};
  ACTIVITIES.forEach(a => { signups[a.id] = []; });
  rows.forEach(row => {
    const activityId = row[0];
    const name = row[1];
    const kelas = row[2];
    const ts = row[3];
    if (!activityId || !name) return;
    if (!signups[activityId]) signups[activityId] = [];
    signups[activityId].push({ name: String(name), kelas: kelas ? String(kelas) : '', ts: ts });
  });
  return signups;
}

function buildDataPayload_() {
  return {
    activities: ACTIVITIES,
    pendampingList: PENDAMPING_LIST,
    signups: readSignups_(),
  };
}

function jsonOutput_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function findActivity_(id) {
  for (let i = 0; i < ACTIVITIES.length; i++) {
    if (ACTIVITIES[i].id === id) return ACTIVITIES[i];
  }
  return null;
}

function normalize_(s) {
  return String(s || '').trim().toLowerCase();
}

function removeFromAll_(name) {
  const sheet = getSheet_();
  const lastRow = sheet.getLastRow();
  if (lastRow < 2) return;
  const values = sheet.getRange(2, 1, lastRow - 1, 4).getValues();
  const n = normalize_(name);
  for (let i = values.length - 1; i >= 0; i--) {
    if (normalize_(values[i][1]) === n) {
      sheet.deleteRow(i + 2); // +2 karena data mulai baris 2 dan index mulai 0
    }
  }
}

function findKelasFor_(name) {
  const rows = readAllRows_();
  const n = normalize_(name);
  for (let i = 0; i < rows.length; i++) {
    if (normalize_(rows[i][1]) === n) return rows[i][2] ? String(rows[i][2]) : '';
  }
  return '';
}

function countForActivity_(activityId) {
  const rows = readAllRows_();
  let count = 0;
  rows.forEach(row => { if (row[0] === activityId) count++; });
  return count;
}

function handlePick_(name, kelas, activityId) {
  if (!name || !activityId) return { ok: false, error: 'Data tidak lengkap.' };
  const act = findActivity_(activityId);
  if (!act) return { ok: false, error: 'Kegiatan tidak ditemukan.' };

  removeFromAll_(name); // setiap siswa hanya boleh 1 pilihan

  const count = countForActivity_(activityId);
  if (count >= act.capacity) {
    return { ok: false, error: 'Maaf, kuota "' + act.name + '" sudah penuh.', data: buildDataPayload_() };
  }

  getSheet_().appendRow([activityId, name, kelas || '', new Date()]);
  return { ok: true, data: buildDataPayload_() };
}

function handleCancel_(name) {
  removeFromAll_(name);
  return { ok: true, data: buildDataPayload_() };
}

function handleAdminMove_(name, toId) {
  const act = findActivity_(toId);
  if (!act) return { ok: false, error: 'Kegiatan tujuan tidak ditemukan.' };

  const count = countForActivity_(toId);
  if (count >= act.capacity) {
    return { ok: false, error: 'Kuota "' + act.name + '" sudah penuh.', data: buildDataPayload_() };
  }

  const kelas = findKelasFor_(name);
  removeFromAll_(name);
  getSheet_().appendRow([toId, name, kelas, new Date()]);
  return { ok: true, data: buildDataPayload_() };
}

function handleAdminRemove_(name) {
  removeFromAll_(name);
  return { ok: true, data: buildDataPayload_() };
}

function doGet(e) {
  return jsonOutput_({ ok: true, data: buildDataPayload_() });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const body = JSON.parse(e.postData.contents);
    const action = body.action;

    if (action === 'pick') {
      return jsonOutput_(handlePick_(body.name, body.kelas, body.activityId));
    }
    if (action === 'cancel') {
      return jsonOutput_(handleCancel_(body.name));
    }
    if (action === 'adminLogin') {
      return jsonOutput_({ ok: body.password === ADMIN_PASSWORD });
    }
    if (action === 'adminMove') {
      if (body.password !== ADMIN_PASSWORD) return jsonOutput_({ ok: false, error: 'Kata sandi admin salah.' });
      return jsonOutput_(handleAdminMove_(body.name, body.toId));
    }
    if (action === 'adminRemove') {
      if (body.password !== ADMIN_PASSWORD) return jsonOutput_({ ok: false, error: 'Kata sandi admin salah.' });
      return jsonOutput_(handleAdminRemove_(body.name));
    }

    return jsonOutput_({ ok: false, error: 'Aksi tidak dikenali: ' + action });
  } catch (err) {
    return jsonOutput_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
