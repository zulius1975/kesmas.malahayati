const SS = SpreadsheetApp.openById("1ugXSuJrKTLres25jXMAuRvTzJt9RON26GBie4XkaVvk");
const LOGO_FILE_ID = "13R2epUxEHVuW0Ca-PHVPv0SfTQl4Pj2m";
const EXAM_CATEGORIES = ['UTS', 'UAS', 'QUIZ', 'PENUGASAN'];
const QUESTION_FORMATS = ['PGS', 'PGK', 'PKKS', 'ESSAY'];
const GROUP_SHEET_NAME = 'KELOMPOK_TUGAS';
const ESSAY_SHEET_NAME = 'JAWABAN_ESSAY';
const SOAL_BLUEPRINT_SHEET_NAME = 'PENGATURAN_SOAL_UJIAN';
const ASSIGNMENT_UPLOAD_SHEET_NAME = 'UPLOAD_PENUGASAN';
const ASSIGNMENT_FOLDER_NAME = 'Hasil_Penugasan_CBT_Malahayati';

const ALLOWED_DOC_EXTENSIONS = [
  'pdf', 'doc', 'docx', 'xls', 'xlsx', 'ppt', 'pptx',
  'jpg', 'jpeg', 'png', 'gif', 'webp', 'zip', 'rar', 'txt', 'csv'
];

const MIME_MAP_BY_EXT = {
  pdf: 'application/pdf',
  doc: 'application/msword',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  xls: 'application/vnd.excel',
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  ppt: 'application/vnd.powerpoint',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  jpg: 'image/jpeg',
  jpeg: 'image/jpeg',
  png: 'image/png',
  gif: 'image/gif',
  webp: 'image/webp',
  zip: 'application/zip',
  rar: 'application/vnd.rar',
  txt: 'text/plain',
  csv: 'text/csv'
};

function doGet(e) {
  if (e && e.parameter && e.parameter.action) {
    const args = parseGetArgs_(e.parameter);
    return handleApiRequest(e.parameter.action, args);
  }
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('CBT Universitas Malahayati')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1, user-scalable=no');
}

function parseGetArgs_(params) {
  if (!params) return [];
  if (params.args) {
    try {
      const parsed = JSON.parse(params.args);
      if (Array.isArray(parsed)) return parsed;
    } catch (_e) {}
  }
  const argKeys = Object.keys(params)
    .filter(k => /^arg\d+$/i.test(k))
    .sort((a, b) => Number(a.replace(/\D/g, '')) - Number(b.replace(/\D/g, '')));
  if (argKeys.length > 0) {
    return argKeys.map(k => {
      const val = params[k];
      if (typeof val === 'string' && (val.trim().startsWith('{') || val.trim().startsWith('['))) {
        try { return JSON.parse(val); } catch (_e) { return val; }
      }
      return val;
    });
  }
  return [];
}

// Endpoint API JSON untuk GitHub Pages (fetch POST)
function doPost(e) {
  try {
    const rawBody = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(rawBody);
    const action = body.action || (e && e.parameter && e.parameter.action) || '';
    const args = Array.isArray(body.args) ? body.args : [];
    return handleApiRequest(action, args);
  } catch (err) {
    return createJsonResponse({ __error: 'Invalid JSON request: ' + (err.message || String(err)) });
  }
}

function createJsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function handleApiRequest(action, args) {
  const allowedFunctions = {
    getLogoSources: () => getLogoSources(),
    loginUser: (a) => loginUser(a[0], a[1]),
    saveStudentAssignmentGroup: (a) => saveStudentAssignmentGroup(a[0]),
    uploadAssignmentDocument: (a) => uploadAssignmentDocument(a[0]),
    getStudentAssignmentSubmissions: (a) => getStudentAssignmentSubmissions(a[0]),
    saveAssignmentSubmissionGrade: (a) => saveAssignmentSubmissionGrade(a[0]),
    deleteAssignmentSubmissionData: (a) => deleteAssignmentSubmissionData(a[0], a[1], a[2]),
    deleteStudentAssignmentSubmission: (a) => deleteStudentAssignmentSubmission(a[0], a[1]),
    validateExamAccess: (a) => validateExamAccess(a[0], a[1], a[2], a[3]),
    recordViolation: (a) => recordViolation(a[0], a[1], a[2], a[3], a[4], a[5], a[6]),
    getExamSoalBlueprints: () => getExamSoalBlueprints(),
    saveExamSoalBlueprint: (a) => saveExamSoalBlueprint(a[0]),
    submitExam: (a) => submitExam(a[0]),
    getAdminDashboardData: () => getAdminDashboardData(),
    saveEssayGradeByAdmin: (a) => saveEssayGradeByAdmin(a[0]),
    deleteEssayData: (a) => deleteEssayData(a[0], a[1]),
    deleteKelompokTugasData: (a) => deleteKelompokTugasData(a[0], a[1]),
    saveGroupAssignmentScore: (a) => saveGroupAssignmentScore(a[0]),
    addMahasiswa: (a) => addMahasiswa(a[0], a[1], a[2]),
    updateMahasiswa: (a) => updateMahasiswa(a[0], a[1], a[2], a[3]),
    importMahasiswaBatch: (a) => importMahasiswaBatch(a[0]),
    manageMahasiswaAction: (a) => manageMahasiswaAction(a[0], a[1]),
    resetBlokirMahasiswaByMk: (a) => resetBlokirMahasiswaByMk(a[0], a[1]),
    addMataKuliah: (a) => addMataKuliah(a[0], a[1], a[2]),
    updateMataKuliah: (a) => updateMataKuliah(a[0], a[1], a[2], a[3]),
    importMataKuliahBatch: (a) => importMataKuliahBatch(a[0]),
    deleteMataKuliah: (a) => deleteMataKuliah(a[0], a[1]),
    addSoal: (a) => addSoal(a[0]),
    importSoalBatch: (a) => importSoalBatch(a[0]),
    updateSoal: (a) => updateSoal(a[0], a[1]),
    manageSoal: (a) => manageSoal(a[0], a[1], a[2], a[3]),
    saveJadwal: (a) => saveJadwal(a[0], a[1], a[2], a[3], a[4], a[5]),
    updateJadwal: (a) => updateJadwal(a[0], a[1], a[2], a[3], a[4], a[5], a[6]),
    deleteJadwal: (a) => deleteJadwal(a[0]),
    deleteHasil: (a) => deleteHasil(a[0], a[1], a[2], a[3]),
    clearPelanggaran: () => clearPelanggaran(),
    updatePengaturan: (a) => updatePengaturan(a[0], a[1], a[2], a[3], a[4], a[5])
  };

  if (!allowedFunctions[action]) {
    return createJsonResponse({ __error: 'Endpoint tidak dikenal: ' + action });
  }

  try {
    const result = allowedFunctions[action](Array.isArray(args) ? args : []);
    return createJsonResponse(result);
  } catch (err) {
    return createJsonResponse({ __error: err.message || String(err) });
  }
}

function getFileExtLower_(fileName) {
  const parts = String(fileName || '').toLowerCase().split('.');
  if (parts.length < 2) return '';
  return parts.pop().trim();
}

function resolveDocMimeType_(fileName, rawMime) {
  const ext = getFileExtLower_(fileName);
  if (ext && MIME_MAP_BY_EXT[ext]) {
    return MIME_MAP_BY_EXT[ext];
  }
  const cleanMime = String(rawMime || '').trim();
  if (cleanMime && cleanMime !== 'application/octet-stream') {
    return cleanMime;
  }
  return 'application/pdf';
}

function decodeBase64ToBytes_(base64Input) {
  let raw = String(base64Input || '').trim();
  if (!raw) return [];
  if (raw.indexOf(',') !== -1) {
    raw = raw.split(',')[1];
  }
  raw = raw.replace(/[^A-Za-z0-9+/=]/g, '');
  const mod = raw.length % 4;
  if (mod === 2) {
    raw += '==';
  } else if (mod === 3) {
    raw += '=';
  }
  return Utilities.base64Decode(raw);
}

// Endpoint: Mengambil logo dari Google Drive untuk ditampilkan di halaman login
function getLogoSources() {
  let base64Uri = '';
  try {
    const file = DriveApp.getFileById(LOGO_FILE_ID);
    const blob = file.getBlob();
    const mimeType = blob.getContentType() || 'image/png';
    const b64 = Utilities.base64Encode(blob.getBytes()).replace(/[\r\n]+/g, '');
    base64Uri = `data:${mimeType};base64,${b64}`;
  } catch (err) {
    base64Uri = '';
  }

  return {
    base64Uri: base64Uri,
    directUrls: [
      `https://lh3.googleusercontent.com/d/${LOGO_FILE_ID}`,
      `https://drive.google.com/uc?export=view&id=${LOGO_FILE_ID}`,
      `https://drive.google.com/thumbnail?id=${LOGO_FILE_ID}&sz=w600`
    ]
  };
}

// Helper: Menemukan baris header secara otomatis (mendukung header di baris 1 maupun baris 4)
function getHeaderRowIndex(data) {
  const knownHeaders = ['NPM', 'KODE_MK', 'ID_SOAL', 'ID_JADWAL', 'TIMESTAMP', 'KEY', 'NAMA_KELOMPOK', 'BLUEPRINT_KEY', 'ID_UPLOAD'];
  for (let i = 0; i < Math.min(data.length, 10); i++) {
    const rowStr = data[i].map(cell => String(cell).trim().toUpperCase());
    if (knownHeaders.some(h => rowStr.includes(h))) {
      return i;
    }
  }
  return 0;
}

// Helper: Mengambil batas pelanggaran per unit blokir dari sheet PENGATURAN (default 5: 5 pelanggaran = 1 blokir)
function getBatasPelanggaranSetting(settingsList) {
  const settings = settingsList || getSheetData('PENGATURAN');
  const rawVal = settings.find(s => {
    const k = String(s.KEY || '').trim().toUpperCase();
    return k === 'BATAS_PELANGGARAN' || k === 'PELANGGARAN_PER_BLOKIR';
  })?.VALUE;
  const parsed = Number(rawVal);
  return (!Number.isNaN(parsed) && parsed >= 1) ? Math.floor(parsed) : 5;
}

// Helper: Mengambil batas maksimal jumlah blokir dari sheet PENGATURAN (default 5)
function getMaxBlokirSetting(settingsList) {
  const settings = settingsList || getSheetData('PENGATURAN');
  const rawVal = settings.find(s => String(s.KEY || '').trim().toUpperCase() === 'MAX_BLOKIR')?.VALUE;
  const parsed = Number(rawVal);
  return (!Number.isNaN(parsed) && parsed >= 0) ? Math.floor(parsed) : 5;
}

// Helper: Menghitung jumlah pelanggaran, akumulasi blokir, & status blokir mahasiswa per mata kuliah
// Aturan: batasPelanggaran (default 5) kali pelanggaran dihitung sebagai 1 blokir; blokir terjadi jika blockCount > maxBlokir
function getSubjectViolationStatus(npm, kodeMk, maxBlokirOverride, pelanggaranList, batasPelanggaranOverride) {
  const cleanNpm = String(npm || '').trim();
  const cleanMk = String(kodeMk || '').trim().toUpperCase();
  const settings = (!maxBlokirOverride && maxBlokirOverride !== 0) || (!batasPelanggaranOverride && batasPelanggaranOverride !== 0)
    ? getSheetData('PENGATURAN')
    : null;

  const batasPelanggaran = (batasPelanggaranOverride !== undefined && batasPelanggaranOverride !== null && !Number.isNaN(Number(batasPelanggaranOverride)) && Number(batasPelanggaranOverride) >= 1)
    ? Math.floor(Number(batasPelanggaranOverride))
    : getBatasPelanggaranSetting(settings);

  const maxBlokir = (maxBlokirOverride !== undefined && maxBlokirOverride !== null && !Number.isNaN(Number(maxBlokirOverride)) && Number(maxBlokirOverride) >= 0)
    ? Math.floor(Number(maxBlokirOverride))
    : getMaxBlokirSetting(settings);

  const list = pelanggaranList || getSheetData('PELANGGARAN');

  const count = list.filter(p => {
    const pNpm = String(p.NPM || '').trim();
    const pMk = parseMkAndCategory(p.KODE_MK, '').kodeMk;
    return pNpm === cleanNpm && pMk === cleanMk;
  }).length;

  const blockCount = Math.floor(count / batasPelanggaran);
  const currentCycleViolations = count % batasPelanggaran;
  const violationsToNextBlock = currentCycleViolations === 0 ? batasPelanggaran : (batasPelanggaran - currentCycleViolations);
  const isBlocked = blockCount > maxBlokir;
  const remainingBlocks = Math.max(0, maxBlokir - blockCount);
  const remainingChances = Math.max(0, ((maxBlokir + 1) * batasPelanggaran) - count);

  return {
    count: count,
    batasPelanggaran: batasPelanggaran,
    blockCount: blockCount,
    currentCycleViolations: currentCycleViolations,
    violationsToNextBlock: violationsToNextBlock,
    maxBlokir: maxBlokir,
    isBlocked: isBlocked,
    remainingBlocks: remainingBlocks,
    remainingChances: remainingChances
  };
}

// Helper: Normalisasi string waktu menjadi HH:mm
function normalizeTimeHHmm(val, tz) {
  if (val instanceof Date) {
    return Utilities.formatDate(val, tz, 'HH:mm');
  }
  const str = String(val || '').trim();
  const match = str.match(/^(\d{1,2}):(\d{2})/);
  if (match) {
    return `${String(match[1]).padStart(2, '0')}:${match[2]}`;
  }
  return str;
}

// Helper: Memisahkan kategori evaluasi (UTS/UAS/QUIZ/PENUGASAN) & format butir soal (PGS/PGK/PKKS/ESSAY)
function parseJenisSoalValue(rawVal, explicitKategori) {
  const raw = String(rawVal || 'PGS').trim().toUpperCase();
  const exp = String(explicitKategori || '').trim().toUpperCase();
  let kategori = EXAM_CATEGORIES.includes(exp) ? exp : '';
  let formatSoal = 'PGS';

  if (raw.includes(':')) {
    const parts = raw.split(':');
    const p0 = (parts[0] || '').trim();
    const p1 = (parts[1] || '').trim();
    if (!kategori && EXAM_CATEGORIES.includes(p0)) kategori = p0;
    if (QUESTION_FORMATS.includes(p1)) formatSoal = p1;
  } else if (EXAM_CATEGORIES.includes(raw)) {
    if (!kategori) kategori = raw;
    formatSoal = 'PGS';
  } else if (QUESTION_FORMATS.includes(raw)) {
    formatSoal = raw;
  }

  if (!kategori) kategori = 'UTS';
  return {
    kategori: kategori,
    formatSoal: formatSoal,
    storedValue: `${kategori}:${formatSoal}`
  };
}

// Helper: Memisahkan Kode MK & Kategori pada sheet HASIL / JADWAL
function parseMkAndCategory(rawMk, explicitJenis) {
  const str = String(rawMk || '').trim().toUpperCase();
  const exp = String(explicitJenis || '').trim().toUpperCase();
  let kodeMk = str;
  let kategori = EXAM_CATEGORIES.includes(exp) ? exp : '';

  const bracketMatch = str.match(/^(.+?)\s*\[(UTS|UAS|QUIZ|PENUGASAN)\]$/);
  if (bracketMatch) {
    kodeMk = bracketMatch[1].trim();
    if (!kategori) kategori = bracketMatch[2].trim();
  }
  return { kodeMk, kategori };
}

// Helper: Menghapus nilai penugasan di sheet HASIL untuk daftar NPM & Kode MK tertentu
function deleteAssignmentScoresFromHasil_(kodeMk, targetNpms) {
  const cleanMk = String(kodeMk || '').trim().toUpperCase();
  const npms = Array.isArray(targetNpms)
    ? [...new Set(targetNpms.map(x => String(x || '').trim()).filter(Boolean))]
    : [];
  if (!cleanMk || npms.length === 0) return;

  const sheetHasil = SS.getSheetByName('HASIL');
  if (!sheetHasil) return;

  const hData = sheetHasil.getDataRange().getValues();
  const hHeaderIdx = getHeaderRowIndex(hData);
  const mkLabel = `${cleanMk} [PENUGASAN]`;

  for (let r = hData.length - 1; r >= hHeaderIdx + 1; r--) {
    const rNpm = String(hData[r][1] || '').trim();
    const rMk = String(hData[r][4] || '').trim().toUpperCase();
    if (npms.includes(rNpm) && rMk === mkLabel) {
      sheetHasil.deleteRow(r + 1);
    }
  }
}

// Helper: Memastikan sheet KELOMPOK_TUGAS tersedia
function getOrCreateGroupSheet() {
  let sheet = SS.getSheetByName(GROUP_SHEET_NAME);
  if (!sheet) {
    sheet = SS.insertSheet(GROUP_SHEET_NAME);
    sheet.appendRow([
      'TIMESTAMP', 'KODE_MK', 'KELAS', 'NAMA_KELOMPOK',
      'KETUA_NPM', 'KETUA_NAMA', 'ANGGOTA_NPM', 'ANGGOTA_NAMA'
    ]);
  }
  return sheet;
}

// Helper: Memastikan sheet JAWABAN_ESSAY tersedia
function getOrCreateEssaySheet() {
  let sheet = SS.getSheetByName(ESSAY_SHEET_NAME);
  if (!sheet) {
    sheet = SS.insertSheet(ESSAY_SHEET_NAME);
    sheet.appendRow([
      'TIMESTAMP', 'NPM', 'NAMA', 'KELAS', 'KODE_MK', 'JENIS_UJIAN',
      'ID_SOAL', 'PERTANYAAN', 'JAWABAN_ESSAY', 'NILAI_ADMIN', 'STATUS_PENILAIAN'
    ]);
  }
  return sheet;
}

// Helper: Memastikan sheet PENGATURAN_SOAL_UJIAN tersedia
function getOrCreateSoalBlueprintSheet() {
  let sheet = SS.getSheetByName(SOAL_BLUEPRINT_SHEET_NAME);
  if (!sheet) {
    sheet = SS.insertSheet(SOAL_BLUEPRINT_SHEET_NAME);
    sheet.appendRow([
      'BLUEPRINT_KEY', 'KODE_MK', 'JENIS_UJIAN', 'MODE', 'JUMLAH_SOAL', 'SELECTED_IDS', 'UPDATED_AT'
    ]);
  }
  return sheet;
}

// Helper: Memastikan sheet UPLOAD_PENUGASAN tersedia untuk penyimpanan dokumen hasil tugas
function getOrCreateAssignmentUploadSheet() {
  let sheet = SS.getSheetByName(ASSIGNMENT_UPLOAD_SHEET_NAME);
  if (!sheet) {
    sheet = SS.insertSheet(ASSIGNMENT_UPLOAD_SHEET_NAME);
    sheet.appendRow([
      'ID_UPLOAD', 'TIMESTAMP', 'TIPE_TUGAS', 'KODE_MK', 'KELAS',
      'NAMA_KELOMPOK', 'NPM_PENGUNGGAH', 'NAMA_PENGUNGGAH',
      'TARGET_NPM', 'TARGET_NAMA', 'NAMA_FILE', 'MIME_TYPE',
      'DRIVE_FILE_ID', 'LINK_DOKUMEN', 'CATATAN_MAHASISWA',
      'NILAI_ADMIN', 'CATATAN_ADMIN', 'STATUS_PENILAIAN'
    ]);
  }
  return sheet;
}

// Helper: Mendapatkan atau membuat folder Google Drive khusus dokumen penugasan
function getOrCreateAssignmentFolder(kodeMk) {
  const settings = getSheetData('PENGATURAN');
  const configuredFolderId = String(settings.find(s => String(s.KEY || '').trim().toUpperCase() === 'FOLDER_PENUGASAN_ID')?.VALUE || '').trim();
  let rootFolder = null;

  if (configuredFolderId) {
    try {
      rootFolder = DriveApp.getFolderById(configuredFolderId);
    } catch (_e) {
      rootFolder = null;
    }
  }

  if (!rootFolder) {
    const folders = DriveApp.getFoldersByName(ASSIGNMENT_FOLDER_NAME);
    rootFolder = folders.hasNext() ? folders.next() : DriveApp.createFolder(ASSIGNMENT_FOLDER_NAME);
  }

  const cleanMk = String(kodeMk || '').trim().toUpperCase();
  if (!cleanMk) return rootFolder;

  const subFolders = rootFolder.getFoldersByName(cleanMk);
  return subFolders.hasNext() ? subFolders.next() : rootFolder.createFolder(cleanMk);
}

// Helper: Mengatur izin akses file Google Drive agar dapat dibuka/ditampilkan tanpa blokir
function ensureFileReadable_(driveFile) {
  if (!driveFile) return '';
  try {
    driveFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  } catch (_e) {
    // Jika domain membatasi sharing publik, tetap kembalikan URL file
  }
  return `https://drive.google.com/file/d/${driveFile.getId()}/view?usp=sharing`;
}

// Endpoint: Mahasiswa mengunggah dokumen hasil penugasan (Pribadi / Kelompok) ke Google Drive tanpa batasan waktu
function uploadAssignmentDocument(payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);

  try {
    const {
      tipeTugas, jenisTugas, kodeMk, kelas, namaKelompok,
      npm, nama, memberNpms,
      fileName, mimeType, base64Data, catatanMahasiswa
    } = payload || {};

    const rawTipe = String(tipeTugas || jenisTugas || 'PRIBADI').trim().toUpperCase();
    const cleanTipe = rawTipe === 'KELOMPOK' ? 'KELOMPOK' : 'PRIBADI';
    const cleanMk = String(kodeMk || '').trim().toUpperCase();
    const cleanKelas = String(kelas || '-').trim().toUpperCase();
    const cleanGroup = cleanTipe === 'KELOMPOK' ? String(namaKelompok || '').trim().toUpperCase() : '';
    const cleanNpm = String(npm || '').trim();
    const cleanNama = String(nama || '').trim();

    if (!cleanMk || !cleanNpm) {
      return { status: 'error', message: 'Kode mata kuliah dan identitas mahasiswa pengunggah wajib diisi.' };
    }
    if (cleanTipe === 'KELOMPOK' && !cleanGroup) {
      return { status: 'error', message: 'Nama/nomor kelompok wajib dipilih untuk penugasan kelompok.' };
    }
    if (!base64Data || !fileName) {
      return { status: 'error', message: 'File dokumen penugasan belum dipilih.' };
    }

    const ext = getFileExtLower_(fileName);
    if (!ext || ALLOWED_DOC_EXTENSIONS.indexOf(ext) === -1) {
      return {
        status: 'error',
        message: 'Format file .' + (ext || 'tidak diketahui') + ' tidak didukung. Gunakan: ' + ALLOWED_DOC_EXTENSIONS.join(', ').toUpperCase()
      };
    }

    const mhsList = getSheetData('MAHASISWA');
    const groupList = getSheetData(GROUP_SHEET_NAME);
    let targetNpms = [];

    if (cleanTipe === 'KELOMPOK') {
      if (Array.isArray(memberNpms) && memberNpms.length > 0) {
        targetNpms = memberNpms.map(x => String(x).trim()).filter(Boolean);
      } else {
        const grpObj = groupList.find(g =>
          String(g.KODE_MK || '').trim().toUpperCase() === cleanMk &&
          String(g.NAMA_KELOMPOK || '').trim().toUpperCase() === cleanGroup &&
          (!cleanKelas || cleanKelas === '-' || String(g.KELAS || '').trim().toUpperCase() === cleanKelas)
        );
        if (grpObj && grpObj.ANGGOTA_NPM) {
          targetNpms = String(grpObj.ANGGOTA_NPM).split(',').map(x => x.trim()).filter(Boolean);
        }
      }
      if (!targetNpms.includes(cleanNpm)) {
        targetNpms.unshift(cleanNpm);
      }
    } else {
      targetNpms = [cleanNpm];
    }

    targetNpms = [...new Set(targetNpms)];
    const targetNamas = targetNpms.map(tNpm => {
      const found = mhsList.find(m => String(m.NPM).trim() === tNpm);
      return found ? String(found.NAMA).trim() : (tNpm === cleanNpm ? (cleanNama || tNpm) : tNpm);
    });

    const bytes = decodeBase64ToBytes_(base64Data);
    const maxBytes = 15 * 1024 * 1024;
    if (!bytes || bytes.length === 0) {
      return { status: 'error', message: 'Konten file kosong atau gagal dibaca.' };
    }
    if (bytes.length > maxBytes) {
      return { status: 'error', message: 'Ukuran file melebihi batas maksimal 15 MB.' };
    }

    const safeOriginalName = String(fileName).replace(/[\\/:*?"<>|]+/g, '_').trim();
    const ownerTag = cleanTipe === 'KELOMPOK' ? cleanGroup : `${cleanNpm}_${cleanNama || 'MHS'}`;
    const storedFileName = `[${cleanMk}][${cleanTipe}][${ownerTag}]_${safeOriginalName}`;
    const contentType = resolveDocMimeType_(safeOriginalName, mimeType);

    const folder = getOrCreateAssignmentFolder(cleanMk);
    const blob = Utilities.newBlob(bytes, contentType, storedFileName);
    const driveFile = folder.createFile(blob);
    const fileId = driveFile.getId();
    const fileUrl = ensureFileReadable_(driveFile);

    const tz = SS.getSpreadsheetTimeZone() || 'Asia/Jakarta';
    const timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
    const uploadId = 'TGS-' + new Date().getTime();

    const sheet = getOrCreateAssignmentUploadSheet();
    const data = sheet.getDataRange().getValues();
    const headerIdx = getHeaderRowIndex(data);
    const headers = data[headerIdx].map(h => String(h).trim().toUpperCase());

    const tipeCol = headers.indexOf('TIPE_TUGAS');
    const mkCol = headers.indexOf('KODE_MK');
    const klsCol = headers.indexOf('KELAS');
    const grpCol = headers.indexOf('NAMA_KELOMPOK');
    const npmCol = headers.indexOf('NPM_PENGUNGGAH');
    const targetCol = headers.indexOf('TARGET_NPM');
    const oldFileIdCol = headers.indexOf('DRIVE_FILE_ID');

    let matchedRow = -1;
    for (let r = headerIdx + 1; r < data.length; r++) {
      const rTipe = tipeCol >= 0 ? String(data[r][tipeCol] || '').trim().toUpperCase() : '';
      const rMk = mkCol >= 0 ? String(data[r][mkCol] || '').trim().toUpperCase() : '';
      const rKls = klsCol >= 0 ? String(data[r][klsCol] || '').trim().toUpperCase() : '';
      const rGrp = grpCol >= 0 ? String(data[r][grpCol] || '').trim().toUpperCase() : '';
      const rNpm = npmCol >= 0 ? String(data[r][npmCol] || '').trim() : '';
      const rTargets = targetCol >= 0
        ? String(data[r][targetCol] || '').split(',').map(x => x.trim()).filter(Boolean)
        : [];

      if (rMk !== cleanMk || rTipe !== cleanTipe) continue;
      if (cleanTipe === 'KELOMPOK') {
        if (rGrp === cleanGroup && (!cleanKelas || rKls === cleanKelas)) {
          matchedRow = r + 1;
          break;
        }
      } else {
        if (rNpm === cleanNpm || rTargets.includes(cleanNpm)) {
          matchedRow = r + 1;
          break;
        }
      }
    }

    if (matchedRow > 0 && oldFileIdCol >= 0) {
      const oldDriveId = String(data[matchedRow - 1][oldFileIdCol] || '').trim();
      if (oldDriveId && oldDriveId !== fileId) {
        try {
          DriveApp.getFileById(oldDriveId).setTrashed(true);
        } catch (_e) {}
      }
    }

    const rowValues = [
      uploadId,
      timestamp,
      cleanTipe,
      cleanMk,
      cleanKelas,
      cleanGroup,
      cleanNpm,
      cleanNama,
      targetNpms.join(', '),
      targetNamas.join(', '),
      safeOriginalName,
      contentType,
      fileId,
      fileUrl,
      String(catatanMahasiswa || '').trim(),
      '',
      '',
      'MENUNGGU_PENILAIAN'
    ];

    if (matchedRow > 0) {
      sheet.getRange(matchedRow, 1, 1, rowValues.length).setValues([rowValues]);
    } else {
      sheet.appendRow(rowValues);
    }

    return {
      status: 'success',
      message: 'Dokumen penugasan berhasil diunggah.',
      submission: {
        ID_UPLOAD: uploadId,
        TIMESTAMP: timestamp,
        TIPE_TUGAS: cleanTipe,
        KODE_MK: cleanMk,
        KELAS: cleanKelas,
        NAMA_KELOMPOK: cleanGroup,
        NPM_PENGUNGGAH: cleanNpm,
        NAMA_PENGUNGGAH: cleanNama,
        TARGET_NPM: targetNpms.join(', '),
        TARGET_NAMA: targetNamas.join(', '),
        NAMA_FILE: safeOriginalName,
        MIME_TYPE: contentType,
        DRIVE_FILE_ID: fileId,
        LINK_DOKUMEN: fileUrl,
        CATATAN_MAHASISWA: String(catatanMahasiswa || '').trim(),
        STATUS_PENILAIAN: 'MENUNGGU_PENILAIAN'
      },
      submissions: getStudentAssignmentSubmissions(cleanNpm)
    };
  } finally {
    try {
      lock.releaseLock();
    } catch (_e) {}
  }
}

// Endpoint: Mengambil riwayat dokumen penugasan yang terkait dengan mahasiswa (pribadi maupun kelompoknya)
function getStudentAssignmentSubmissions(npm) {
  const cleanNpm = String(npm || '').trim();
  if (!cleanNpm) return [];
  const allRows = getSheetData(ASSIGNMENT_UPLOAD_SHEET_NAME);
  return allRows.filter(row => {
    const uploader = String(row.NPM_PENGUNGGAH || '').trim();
    const targets = String(row.TARGET_NPM || '').split(',').map(x => x.trim()).filter(Boolean);
    return uploader === cleanNpm || targets.includes(cleanNpm);
  }).map(row => {
    const fId = String(row.DRIVE_FILE_ID || '').trim();
    const normalizedLink = fId
      ? `https://drive.google.com/file/d/${fId}/view?usp=sharing`
      : String(row.LINK_DOKUMEN || '').trim();
    return Object.assign({}, row, { LINK_DOKUMEN: normalizedLink });
  });
}

// Endpoint: Mahasiswa menghapus dokumen upload penugasan miliknya/kelompoknya termasuk nilai penugasannya
function deleteStudentAssignmentSubmission(npm, idUpload) {
  const cleanNpm = String(npm || '').trim();
  const cleanId = String(idUpload || '').trim();
  if (!cleanNpm || !cleanId) {
    return { status: 'error', message: 'Identitas mahasiswa dan ID upload wajib diisi.' };
  }

  const sheet = getOrCreateAssignmentUploadSheet();
  const data = sheet.getDataRange().getValues();
  const headerIdx = getHeaderRowIndex(data);
  const headers = data[headerIdx].map(h => String(h).trim().toUpperCase());

  const idCol = headers.indexOf('ID_UPLOAD');
  const mkCol = headers.indexOf('KODE_MK');
  const uploaderCol = headers.indexOf('NPM_PENGUNGGAH');
  const targetCol = headers.indexOf('TARGET_NPM');
  const fileIdCol = headers.indexOf('DRIVE_FILE_ID');

  let matchedRow = -1;
  for (let r = headerIdx + 1; r < data.length; r++) {
    const rId = idCol >= 0 ? String(data[r][idCol] || '').trim() : '';
    if (rId !== cleanId) continue;

    const rUploader = uploaderCol >= 0 ? String(data[r][uploaderCol] || '').trim() : '';
    const rTargets = targetCol >= 0
      ? String(data[r][targetCol] || '').split(',').map(x => x.trim()).filter(Boolean)
      : [];

    if (rUploader === cleanNpm || rTargets.includes(cleanNpm)) {
      matchedRow = r + 1;
      break;
    }
  }

  if (matchedRow < 0) {
    return { status: 'error', message: 'Dokumen penugasan tidak ditemukan atau bukan milik Anda.' };
  }

  const rowCells = data[matchedRow - 1];
  const cleanMk = mkCol >= 0 ? String(rowCells[mkCol] || '').trim().toUpperCase() : '';
  const targetNpms = targetCol >= 0
    ? String(rowCells[targetCol] || '').split(',').map(x => x.trim()).filter(Boolean)
    : [];
  const uploaderNpm = uploaderCol >= 0 ? String(rowCells[uploaderCol] || '').trim() : '';
  const scoreTargets = [...new Set([...targetNpms, uploaderNpm, cleanNpm].filter(Boolean))];

  if (fileIdCol >= 0) {
    const fId = String(rowCells[fileIdCol] || '').trim();
    if (fId) {
      try { DriveApp.getFileById(fId).setTrashed(true); } catch (_e) {}
    }
  }

  deleteAssignmentScoresFromHasil_(cleanMk, scoreTargets);
  sheet.deleteRow(matchedRow);

  return {
    status: 'success',
    message: 'Dokumen penugasan beserta nilainya berhasil dihapus.',
    submissions: getStudentAssignmentSubmissions(cleanNpm)
  };
}

// Endpoint: Admin menilai dokumen penugasan (dapat berlaku untuk pribadi, satu kelompok rata, maupun nilai per anggota)
function saveAssignmentSubmissionGrade(payload) {
  const {
    idUpload, rowIndex, kodeMk, kelas, namaKelompok,
    nilai, catatanAdmin, memberScores
  } = payload || {};

  const sheet = getOrCreateAssignmentUploadSheet();
  const data = sheet.getDataRange().getValues();
  const headerIdx = getHeaderRowIndex(data);
  const headers = data[headerIdx].map(h => String(h).trim().toUpperCase());

  const idCol = headers.indexOf('ID_UPLOAD');
  const mkCol = headers.indexOf('KODE_MK');
  const klsCol = headers.indexOf('KELAS');
  const grpCol = headers.indexOf('NAMA_KELOMPOK');
  const targetCol = headers.indexOf('TARGET_NPM');
  const nilaiCol = headers.indexOf('NILAI_ADMIN');
  const catatanCol = headers.indexOf('CATATAN_ADMIN');
  const statusCol = headers.indexOf('STATUS_PENILAIAN');

  let matchedRow = (Number(rowIndex) >= headerIdx + 2) ? Number(rowIndex) : -1;
  if (matchedRow < 0 && idUpload && idCol >= 0) {
    for (let r = headerIdx + 1; r < data.length; r++) {
      if (String(data[r][idCol] || '').trim() === String(idUpload).trim()) {
        matchedRow = r + 1;
        break;
      }
    }
  }

  const rowObj = matchedRow > 0 ? data[matchedRow - 1] : null;
  const cleanMk = String(kodeMk || (rowObj && mkCol >= 0 ? rowObj[mkCol] : '') || '').trim().toUpperCase();
  const cleanKelas = String(kelas || (rowObj && klsCol >= 0 ? rowObj[klsCol] : '') || '').trim().toUpperCase();
  const cleanGroup = String(namaKelompok || (rowObj && grpCol >= 0 ? rowObj[grpCol] : '') || '').trim().toUpperCase();

  if (!cleanMk) {
    throw new Error('Kode mata kuliah penugasan tidak ditemukan.');
  }

  let targetNpms = [];
  if (rowObj && targetCol >= 0 && rowObj[targetCol]) {
    targetNpms = String(rowObj[targetCol]).split(',').map(x => x.trim()).filter(Boolean);
  }
  if (targetNpms.length === 0 && cleanGroup) {
    const grpObj = getSheetData(GROUP_SHEET_NAME).find(g =>
      String(g.KODE_MK || '').trim().toUpperCase() === cleanMk &&
      String(g.NAMA_KELOMPOK || '').trim().toUpperCase() === cleanGroup &&
      (!cleanKelas || cleanKelas === '-' || String(g.KELAS || '').trim().toUpperCase() === cleanKelas)
    );
    if (grpObj && grpObj.ANGGOTA_NPM) {
      targetNpms = String(grpObj.ANGGOTA_NPM).split(',').map(x => x.trim()).filter(Boolean);
    }
  }

  const customScoreMap = {};
  if (Array.isArray(memberScores)) {
    memberScores.forEach(item => {
      const mNpm = String(item && item.npm || '').trim();
      const mVal = Number(item && item.nilai);
      if (mNpm && !Number.isNaN(mVal)) {
        customScoreMap[mNpm] = Math.max(0, Math.min(100, Math.round(mVal)));
        if (!targetNpms.includes(mNpm)) targetNpms.push(mNpm);
      }
    });
  }

  targetNpms = [...new Set(targetNpms)];
  const baseScoreNum = Number(nilai);
  const hasBaseScore = nilai !== '' && nilai !== null && nilai !== undefined && !Number.isNaN(baseScoreNum);
  const safeBaseScore = hasBaseScore ? Math.max(0, Math.min(100, Math.round(baseScoreNum))) : null;

  if (targetNpms.length === 0) {
    throw new Error('Mahasiswa penerima nilai penugasan tidak ditemukan.');
  }
  if (safeBaseScore === null && Object.keys(customScoreMap).length === 0) {
    throw new Error('Nilai penugasan wajib diisi dengan angka valid (0 - 100).');
  }

  const settings = getSheetData('PENGATURAN');
  const kkm = Number(settings.find(s => s.KEY === 'KKM')?.VALUE || 70);
  const mhsList = getSheetData('MAHASISWA');
  const sheetHasil = SS.getSheetByName('HASIL');
  const sheetMhs = SS.getSheetByName('MAHASISWA');
  const tz = SS.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  const timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  const mkLabel = `${cleanMk} [PENUGASAN]`;

  const appliedScores = [];

  targetNpms.forEach(npm => {
    const memberScore = Object.prototype.hasOwnProperty.call(customScoreMap, npm)
      ? customScoreMap[npm]
      : safeBaseScore;
    if (memberScore === null || memberScore === undefined) return;

    appliedScores.push(memberScore);
    const statusLulus = memberScore >= kkm ? 'LULUS' : 'REMEDIAL';
    const mhs = mhsList.find(m => String(m.NPM).trim() === npm);
    const namaMhs = mhs ? String(mhs.NAMA).trim() : npm;
    const kelasMhs = mhs ? String(mhs.KELAS || cleanKelas || '-').trim().toUpperCase() : (cleanKelas || '-');
    const pelCount = getSubjectViolationStatus(npm, cleanMk).count;

    const hData = sheetHasil.getDataRange().getValues();
    const hHeaderIdx = getHeaderRowIndex(hData);
    let existingRow = -1;
    for (let r = hHeaderIdx + 1; r < hData.length; r++) {
      const rNpm = String(hData[r][1] || '').trim();
      const rMk = String(hData[r][4] || '').trim().toUpperCase();
      if (rNpm === npm && rMk === mkLabel) {
        existingRow = r + 1;
        break;
      }
    }

    if (existingRow > 0) {
      sheetHasil.getRange(existingRow, 1, 1, 8).setValues([[
        timestamp, npm, namaMhs, kelasMhs, mkLabel, memberScore, statusLulus, pelCount
      ]]);
    } else {
      sheetHasil.appendRow([
        timestamp, npm, namaMhs, kelasMhs, mkLabel, memberScore, statusLulus, pelCount
      ]);
    }

    if (mhs && mhs._rowIndex) {
      sheetMhs.getRange(mhs._rowIndex, 4).setValue('SUDAH UJIAN');
    }
  });

  if (matchedRow > 0) {
    const summaryScore = safeBaseScore !== null
      ? safeBaseScore
      : (appliedScores.length > 0 ? Math.round(appliedScores.reduce((a, b) => a + b, 0) / appliedScores.length) : '');
    if (nilaiCol >= 0) sheet.getRange(matchedRow, nilaiCol + 1).setValue(summaryScore);
    if (catatanCol >= 0) sheet.getRange(matchedRow, catatanCol + 1).setValue(String(catatanAdmin || '').trim());
    if (statusCol >= 0) sheet.getRange(matchedRow, statusCol + 1).setValue('DINILAI_ADMIN');
  }

  return getAdminDashboardData();
}

// Endpoint: Menghapus data upload penugasan termasuk nilainya (sekaligus memindahkan file Drive ke trash)
function deleteAssignmentSubmissionData(mode, rowIndex, includeScores) {
  const shouldDeleteScores = includeScores === undefined ? true : Boolean(includeScores);
  const sheet = getOrCreateAssignmentUploadSheet();
  const data = sheet.getDataRange().getValues();
  const headerIdx = getHeaderRowIndex(data);
  const startDataRow = headerIdx + 2;
  const headers = data[headerIdx].map(h => String(h).trim().toUpperCase());
  const mkCol = headers.indexOf('KODE_MK');
  const uploaderCol = headers.indexOf('NPM_PENGUNGGAH');
  const targetCol = headers.indexOf('TARGET_NPM');
  const fileIdCol = headers.indexOf('DRIVE_FILE_ID');
  const lastRow = sheet.getLastRow();
  const numRows = lastRow - startDataRow + 1;

  if (mode === 'one' && rowIndex >= startDataRow && rowIndex <= lastRow) {
    const rowCells = data[rowIndex - 1];
    if (shouldDeleteScores) {
      const cleanMk = mkCol >= 0 ? String(rowCells[mkCol] || '').trim().toUpperCase() : '';
      const uploaderNpm = uploaderCol >= 0 ? String(rowCells[uploaderCol] || '').trim() : '';
      const targetNpms = targetCol >= 0
        ? String(rowCells[targetCol] || '').split(',').map(x => x.trim()).filter(Boolean)
        : [];
      deleteAssignmentScoresFromHasil_(cleanMk, [...targetNpms, uploaderNpm]);
    }
    if (fileIdCol >= 0) {
      const fId = String(rowCells[fileIdCol] || '').trim();
      if (fId) {
        try { DriveApp.getFileById(fId).setTrashed(true); } catch (_e) {}
      }
    }
    sheet.deleteRow(rowIndex);
  } else if (mode === 'all' && numRows > 0) {
    for (let r = headerIdx + 1; r < data.length; r++) {
      const rowCells = data[r];
      if (shouldDeleteScores) {
        const cleanMk = mkCol >= 0 ? String(rowCells[mkCol] || '').trim().toUpperCase() : '';
        const uploaderNpm = uploaderCol >= 0 ? String(rowCells[uploaderCol] || '').trim() : '';
        const targetNpms = targetCol >= 0
          ? String(rowCells[targetCol] || '').split(',').map(x => x.trim()).filter(Boolean)
          : [];
        deleteAssignmentScoresFromHasil_(cleanMk, [...targetNpms, uploaderNpm]);
      }
      if (fileIdCol >= 0) {
        const fId = String(rowCells[fileIdCol] || '').trim();
        if (fId) {
          try { DriveApp.getFileById(fId).setTrashed(true); } catch (_e) {}
        }
      }
    }
    sheet.deleteRows(startDataRow, numRows);
  }

  return getAdminDashboardData();
}

function getExamSoalBlueprints() {
  const rows = getSheetData(SOAL_BLUEPRINT_SHEET_NAME);
  const mapObj = {};
  rows.forEach(r => {
    const mk = String(r.KODE_MK || '').trim().toUpperCase();
    const jns = String(r.JENIS_UJIAN || '').trim().toUpperCase();
    const key = String(r.BLUEPRINT_KEY || '').trim().toUpperCase() || (mk && jns ? `${mk}__${jns}` : '');
    if (!key) return;
    let selectedIds = [];
    try {
      const parsed = JSON.parse(String(r.SELECTED_IDS || '[]'));
      if (Array.isArray(parsed)) selectedIds = parsed.map(x => String(x).trim()).filter(Boolean);
    } catch (_e) {
      selectedIds = String(r.SELECTED_IDS || '').split(',').map(x => x.trim()).filter(Boolean);
    }
    const rawMode = String(r.MODE || 'ALL').trim().toUpperCase();
    const mode = ['ALL', 'SELECTED', 'RANDOM_N'].includes(rawMode) ? rawMode : 'ALL';
    mapObj[key] = {
      mode: mode,
      count: Math.max(0, Number(r.JUMLAH_SOAL) || 0),
      selectedIds: selectedIds
    };
  });
  return mapObj;
}

function saveExamSoalBlueprint(payload) {
  const { kodeMk, jenisUjian, mode, count, selectedIds } = payload || {};
  const cleanMk = String(kodeMk || '').trim().toUpperCase();
  const cleanJenis = EXAM_CATEGORIES.includes(String(jenisUjian || '').trim().toUpperCase())
    ? String(jenisUjian).trim().toUpperCase()
    : 'UTS';
  if (!cleanMk) {
    throw new Error('Kode mata kuliah wajib diisi.');
  }

  const rawMode = String(mode || 'ALL').trim().toUpperCase();
  const safeMode = ['ALL', 'SELECTED', 'RANDOM_N'].includes(rawMode) ? rawMode : 'ALL';
  const safeCount = Math.max(0, Math.floor(Number(count) || 0));
  const safeIds = Array.isArray(selectedIds) ? [...new Set(selectedIds.map(x => String(x).trim()).filter(Boolean))] : [];
  const bpKey = `${cleanMk}__${cleanJenis}`;

  const sheet = getOrCreateSoalBlueprintSheet();
  const data = sheet.getDataRange().getValues();
  const headerIdx = getHeaderRowIndex(data);
  const tz = SS.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  const updatedAt = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  const rowValues = [bpKey, cleanMk, cleanJenis, safeMode, safeCount, JSON.stringify(safeIds), updatedAt];

  let matchedRow = -1;
  for (let r = headerIdx + 1; r < data.length; r++) {
    const rKey = String(data[r][0] || '').trim().toUpperCase();
    const rMk = String(data[r][1] || '').trim().toUpperCase();
    const rJns = String(data[r][2] || '').trim().toUpperCase();
    if (rKey === bpKey || (rMk === cleanMk && rJns === cleanJenis)) {
      matchedRow = r + 1;
      break;
    }
  }

  if (matchedRow > 0) {
    sheet.getRange(matchedRow, 1, 1, rowValues.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }

  return {
    status: 'success',
    blueprints: getExamSoalBlueprints()
  };
}

function applySoalBlueprintServer(soalList, kodeMk, jenisUjian) {
  const cleanMk = String(kodeMk || '').trim().toUpperCase();
  const cleanJenis = String(jenisUjian || '').trim().toUpperCase();
  const blueprints = getExamSoalBlueprints();
  const bp = blueprints[`${cleanMk}__${cleanJenis}`];
  if (!bp || bp.mode === 'ALL') return soalList;

  if (bp.mode === 'SELECTED' && Array.isArray(bp.selectedIds) && bp.selectedIds.length > 0) {
    const idSet = new Set(bp.selectedIds.map(id => String(id).trim()));
    const picked = soalList.filter(q => idSet.has(String(q.ID_SOAL || '').trim()));
    return picked.length > 0 ? picked : soalList;
  }

  if (bp.mode === 'RANDOM_N' && Number(bp.count) > 0) {
    const n = Math.min(soalList.length, Math.max(1, Number(bp.count)));
    return shuffleArray(soalList).slice(0, n);
  }

  return soalList;
}

// Helper: Membaca sheet menjadi array of objects yang aman diserialisasi ke HTML/JSON
function getSheetData(sheetName) {
  const sheet = SS.getSheetByName(sheetName);
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length === 0) return [];

  const headerIdx = getHeaderRowIndex(data);
  if (data.length <= headerIdx + 1) return [];

  const headers = data[headerIdx].map(h => String(h).trim());
  const tz = SS.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  const results = [];

  for (let r = headerIdx + 1; r < data.length; r++) {
    const row = data[r];
    const isEmpty = row.every(cell => cell === '' || cell === null || cell === undefined);
    if (isEmpty) continue;

    let obj = { _rowIndex: r + 1 };
    headers.forEach((h, c) => {
      if (!h) return;
      let val = row[c];
      if (val instanceof Date) {
        if (h === 'TANGGAL') {
          val = Utilities.formatDate(val, tz, 'yyyy-MM-dd');
        } else if (h === 'WAKTU_MULAI' || h === 'WAKTU_SELESAI') {
          val = Utilities.formatDate(val, tz, 'HH:mm');
        } else {
          val = Utilities.formatDate(val, tz, 'yyyy-MM-dd HH:mm:ss');
        }
      } else if (h === 'WAKTU_MULAI' || h === 'WAKTU_SELESAI') {
        val = normalizeTimeHHmm(val, tz);
      }
      obj[h] = val;
    });

    if (sheetName === 'SOAL') {
      const meta = parseJenisSoalValue(obj.JENIS_SOAL, obj.KATEGORI_UJIAN);
      obj.KATEGORI_UJIAN = meta.kategori;
      obj.JENIS_SOAL = meta.formatSoal;
    }

    results.push(obj);
  }
  return results;
}

// 1. AUTENTIKASI LOGIN
function loginUser(username, password) {
  const settings = getSheetData('PENGATURAN');
  const adminUser = String(settings.find(s => s.KEY === 'ADMIN_USER')?.VALUE || 'admin').trim();
  const adminPass = String(settings.find(s => s.KEY === 'ADMIN_PASS')?.VALUE || 'Alf@ndi1975').trim();
  const batasPelanggaran = getBatasPelanggaranSetting(settings);
  const maxBlokir = getMaxBlokirSetting(settings);

  if (String(username || '').trim() === adminUser && String(password || '').trim() === adminPass) {
    return { status: 'success', role: 'admin' };
  }

  const mhsList = getSheetData('MAHASISWA');
  const mhs = mhsList.find(m =>
    String(m.NAMA).trim().toLowerCase() === String(username || '').trim().toLowerCase() &&
    String(m.NPM).trim() === String(password || '').trim()
  );

  if (!mhs) {
    return { status: 'error', message: 'Username (Nama) atau Password (NPM) tidak terdaftar!' };
  }

  const mkList = getSheetData('MATA_KULIAH').filter(mk => String(mk.KODE_MK).trim().toUpperCase() !== 'TOTAL');
  const pelanggaranList = getSheetData('PELANGGARAN');

  const subjectViolations = {};
  const blockedSubjects = [];
  mkList.forEach(mk => {
    const cleanMk = String(mk.KODE_MK || '').trim().toUpperCase();
    const st = getSubjectViolationStatus(mhs.NPM, cleanMk, maxBlokir, pelanggaranList, batasPelanggaran);
    subjectViolations[cleanMk] = st;
    if (st.isBlocked) {
      blockedSubjects.push(cleanMk);
    }
  });

  const peersInClass = mhsList.filter(p =>
    String(p.KELAS || '').trim().toUpperCase() === String(mhs.KELAS || '').trim().toUpperCase()
  );
  const existingGroups = getSheetData(GROUP_SHEET_NAME);
  const assignmentSubmissions = getStudentAssignmentSubmissions(mhs.NPM);

  return {
    status: 'success',
    role: 'student',
    student: mhs,
    mataKuliah: mkList,
    classPeers: peersInClass,
    existingGroups: existingGroups,
    assignmentSubmissions: assignmentSubmissions,
    batasPelanggaran: batasPelanggaran,
    maxBlokir: maxBlokir,
    subjectViolations: subjectViolations,
    blockedSubjects: blockedSubjects
  };
}

// Endpoint: Menyimpan pilihan kelompok & anggota penugasan mahasiswa tanpa batasan waktu
function saveStudentAssignmentGroup(payload) {
  const { kodeMk, kelas, namaKelompok, ketuaNpm, ketuaNama, members } = payload || {};
  const cleanMk = String(kodeMk || '').trim().toUpperCase();
  const cleanKelas = String(kelas || '').trim().toUpperCase();
  const cleanGroup = String(namaKelompok || '').trim().toUpperCase();

  if (!cleanMk || !cleanGroup) {
    return { status: 'error', message: 'Mata kuliah dan nama/nomor kelompok wajib diisi.' };
  }

  const mhsList = getSheetData('MAHASISWA');
  const memberNpmsRaw = Array.isArray(members) ? members.map(x => String(x).trim()) : [];
  if (ketuaNpm && !memberNpmsRaw.includes(String(ketuaNpm).trim())) {
    memberNpmsRaw.unshift(String(ketuaNpm).trim());
  }
  const uniqueNpms = [...new Set(memberNpmsRaw.filter(Boolean))];

  const resolvedMembers = uniqueNpms.map(npm => {
    const found = mhsList.find(m => String(m.NPM).trim() === npm);
    return {
      NPM: npm,
      NAMA: found ? String(found.NAMA).trim() : (npm === String(ketuaNpm).trim() ? String(ketuaNama || npm).trim() : npm)
    };
  });

  const sheet = getOrCreateGroupSheet();
  const tz = SS.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  const timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  const anggotaNpmStr = resolvedMembers.map(x => x.NPM).join(', ');
  const anggotaNamaStr = resolvedMembers.map(x => x.NAMA).join(', ');

  const groupData = sheet.getDataRange().getValues();
  const headerIdx = getHeaderRowIndex(groupData);
  const headers = groupData[headerIdx].map(h => String(h).trim().toUpperCase());
  const mkCol = headers.indexOf('KODE_MK');
  const klsCol = headers.indexOf('KELAS');
  const grpCol = headers.indexOf('NAMA_KELOMPOK');

  let matchedRow = -1;
  for (let r = headerIdx + 1; r < groupData.length; r++) {
    const rMk = mkCol >= 0 ? String(groupData[r][mkCol] || '').trim().toUpperCase() : '';
    const rKls = klsCol >= 0 ? String(groupData[r][klsCol] || '').trim().toUpperCase() : '';
    const rGrp = grpCol >= 0 ? String(groupData[r][grpCol] || '').trim().toUpperCase() : '';
    if (rMk === cleanMk && rKls === cleanKelas && rGrp === cleanGroup) {
      matchedRow = r + 1;
      break;
    }
  }

  const rowValues = [
    timestamp, cleanMk, cleanKelas, cleanGroup,
    String(ketuaNpm || '').trim(), String(ketuaNama || '').trim(),
    anggotaNpmStr, anggotaNamaStr
  ];

  if (matchedRow > 0) {
    sheet.getRange(matchedRow, 1, 1, rowValues.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }

  return {
    status: 'success',
    group: {
      KODE_MK: cleanMk,
      KELAS: cleanKelas,
      NAMA_KELOMPOK: cleanGroup,
      ANGGOTA_NPM: anggotaNpmStr,
      ANGGOTA_NAMA: anggotaNamaStr,
      members: resolvedMembers
    },
    existingGroups: getSheetData(GROUP_SHEET_NAME)
  };
}

// 2. VALIDASI TOKEN, BLOKIR PER MATA KULIAH, RIWAYAT UJIAN & JADWAL WAKTU
// Catatan: Bila disetting blokir 5 kali (maxBlokir = 5), mahasiswa diizinkan mengikuti ujian yang sama kembali
// dan nilai yang dipakai di sheet HASIL adalah nilai yang terakhir (diperbarui/ditimpa).
function validateExamAccess(npm, kodeMk, tokenInput, jenisUjianInput) {
  const settings = getSheetData('PENGATURAN');
  const validToken = String(settings.find(s => s.KEY === 'TOKEN_UJIAN')?.VALUE || '').trim();
  const batasPelanggaran = getBatasPelanggaranSetting(settings);
  const maxBlokir = getMaxBlokirSetting(settings);
  const cleanMk = String(kodeMk || '').trim().toUpperCase();
  const cleanJenis = EXAM_CATEGORIES.includes(String(jenisUjianInput || '').trim().toUpperCase())
    ? String(jenisUjianInput).trim().toUpperCase()
    : '';
  const bypassTimeLimit = cleanJenis === 'PENUGASAN';

  if (!bypassTimeLimit && String(tokenInput || '').trim().toUpperCase() !== validToken.toUpperCase()) {
    return { status: 'error', message: 'Kode Token Ujian tidak valid!' };
  }

  const violationStatus = getSubjectViolationStatus(npm, cleanMk, maxBlokir, null, batasPelanggaran);
  if (!bypassTimeLimit && violationStatus.isBlocked) {
    return {
      status: 'blocked',
      message: `Akses ujian mata kuliah ${cleanMk} diblokir karena akumulasi blokir Anda (${violationStatus.blockCount} blokir dari ${violationStatus.count} pelanggaran; ${batasPelanggaran} pelanggaran = 1 blokir) telah melebihi batas maksimal blokir (${maxBlokir} kali). Anda tetap dapat mengikuti ujian pada mata kuliah lain.`
    };
  }

  // Jika maxBlokir >= 5, mahasiswa diperbolehkan mengikuti ujian yang sama kembali dan nilai yang dipakai adalah nilai terakhir
  const allowRetakeWhenMaxBlock5 = maxBlokir >= 5;
  if (!allowRetakeWhenMaxBlock5) {
    const hasilList = getSheetData('HASIL');
    const sudahUjian = hasilList.some(h => {
      if (String(h.NPM).trim() !== String(npm).trim()) return false;
      const parsed = parseMkAndCategory(h.KODE_MK, h.JENIS_UJIAN);
      if (parsed.kodeMk !== cleanMk) return false;
      if (!cleanJenis) return true;
      const histCat = parsed.kategori || 'UTS';
      return histCat === cleanJenis;
    });

    if (sudahUjian) {
      return {
        status: 'already_taken',
        message: `Anda Tidak Diperkenankan Mengikuti ${cleanJenis || 'Ujian'} pada Mata Kuliah yang sama Dua Kali.`
      };
    }
  }

  const mhs = getSheetData('MAHASISWA').find(m => String(m.NPM).trim() === String(npm).trim());
  if (!mhs) {
    return { status: 'error', message: 'Data mahasiswa tidak ditemukan.' };
  }

  const allJadwal = getSheetData('JADWAL').filter(j => {
    const parsed = parseMkAndCategory(j.KODE_MK, j.JENIS_UJIAN);
    const kelasMatch = String(j.KELAS).trim().toUpperCase() === String(mhs.KELAS).trim().toUpperCase() ||
      String(j.KELAS).trim().toUpperCase() === 'SEMUA';
    return parsed.kodeMk === cleanMk && kelasMatch;
  });

  const specificJadwal = cleanJenis
    ? allJadwal.filter(j => parseMkAndCategory(j.KODE_MK, j.JENIS_UJIAN).kategori === cleanJenis)
    : [];
  const jadwalList = specificJadwal.length > 0 ? specificJadwal : allJadwal;

  if (!bypassTimeLimit && jadwalList.length === 0) {
    return { status: 'error', message: 'Jadwal ujian untuk mata kuliah dan kelas Anda belum diatur oleh Admin.' };
  }

  const tz = SS.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  let infoWaktu = 'Tanpa Batasan Waktu';
  let remainingSeconds = 86400;

  if (!bypassTimeLimit && jadwalList.length > 0) {
    const jadwal = jadwalList[0];
    const tglStr = String(jadwal.TANGGAL).trim().slice(0, 10);
    const mulaiStr = normalizeTimeHHmm(jadwal.WAKTU_MULAI, tz);
    const selesaiStr = normalizeTimeHHmm(jadwal.WAKTU_SELESAI, tz);

    const now = new Date();
    const startTime = new Date(`${tglStr}T${mulaiStr}:00+07:00`);
    const endTime = new Date(`${tglStr}T${selesaiStr}:00+07:00`);
    infoWaktu = `${tglStr} Pukul ${mulaiStr} - ${selesaiStr} WIB`;

    if (now < startTime) {
      return {
        status: 'before_time',
        message: `Ujian baru akan dilaksanakan sesuai jadwal (${infoWaktu}).`
      };
    }

    if (now > endTime) {
      return {
        status: 'after_time',
        message: `Waktu ujian telah berakhir (${infoWaktu}).`
      };
    }

    remainingSeconds = Math.max(60, Math.floor((endTime.getTime() - now.getTime()) / 1000));
  }

  const allSoalMk = getSheetData('SOAL').filter(s => String(s.KODE_MK).trim().toUpperCase() === cleanMk);
  if (allSoalMk.length === 0) {
    return { status: 'error', message: 'Bank soal untuk mata kuliah ini masih kosong.' };
  }

  const specificSoal = cleanJenis
    ? allSoalMk.filter(s => String(s.KATEGORI_UJIAN || 'UTS').trim().toUpperCase() === cleanJenis)
    : allSoalMk;
  const soalCategoryFiltered = specificSoal.length > 0 ? specificSoal : allSoalMk;
  const soalRaw = applySoalBlueprintServer(soalCategoryFiltered, cleanMk, cleanJenis || 'UTS');

  const shuffledSoal = shuffleArray(soalRaw).map(s => {
    const jenisUpper = String(s.JENIS_SOAL).trim().toUpperCase();
    let options = [
      { key: 'A', text: s.OPSI_A },
      { key: 'B', text: s.OPSI_B },
      { key: 'C', text: s.OPSI_C },
      { key: 'D', text: s.OPSI_D },
      { key: 'E', text: s.OPSI_E }
    ].filter(o => o.text !== '' && o.text !== null && o.text !== undefined);

    if (jenisUpper !== 'PKKS' && jenisUpper !== 'ESSAY') {
      options = shuffleArray(options);
    }

    return {
      ID_SOAL: s.ID_SOAL,
      KATEGORI_UJIAN: s.KATEGORI_UJIAN || 'UTS',
      JENIS_SOAL: jenisUpper,
      PERTANYAAN: s.PERTANYAAN,
      GAMBAR_SOAL: s.GAMBAR_SOAL || '',
      OPTIONS: options
    };
  });

  return {
    status: 'ready',
    soal: shuffledSoal,
    remainingSeconds: remainingSeconds,
    infoWaktu: infoWaktu,
    currentViolationCount: violationStatus.count,
    currentBlockCount: violationStatus.blockCount,
    batasPelanggaran: batasPelanggaran,
    maxBlokir: maxBlokir,
    allowRetake: allowRetakeWhenMaxBlock5
  };
}

function shuffleArray(array) {
  let arr = array.slice();
  for (let i = arr.length - 1; i > 0; i--) {
    const j = Math.floor(Math.random() * (i + 1));
    [arr[i], arr[j]] = [arr[j], arr[i]];
  }
  return arr;
}

// 3. CATAT PELANGGARAN (BATAS PELANGGARAN = 1 BLOKIR) & BLOKIR OTOMATIS PER MATA KULIAH
function recordViolation(npm, nama, kelas, kodeMk, jenisPelanggaran, maxBlokirOverride, batasPelanggaranOverride) {
  const sheetPel = SS.getSheetByName('PELANGGARAN');
  const sheetMhs = SS.getSheetByName('MAHASISWA');
  const mhsData = getSheetData('MAHASISWA');
  const mhs = mhsData.find(m => String(m.NPM).trim() === String(npm).trim());

  const cleanMk = parseMkAndCategory(kodeMk, '').kodeMk;
  const settings = getSheetData('PENGATURAN');

  const batasPelanggaran = (batasPelanggaranOverride !== undefined && batasPelanggaranOverride !== null && !Number.isNaN(Number(batasPelanggaranOverride)) && Number(batasPelanggaranOverride) >= 1)
    ? Math.floor(Number(batasPelanggaranOverride))
    : getBatasPelanggaranSetting(settings);

  const maxBlokir = (maxBlokirOverride !== undefined && maxBlokirOverride !== null && !Number.isNaN(Number(maxBlokirOverride)) && Number(maxBlokirOverride) >= 0)
    ? Math.floor(Number(maxBlokirOverride))
    : getMaxBlokirSetting(settings);

  const prevStatus = getSubjectViolationStatus(npm, cleanMk, maxBlokir, null, batasPelanggaran);
  const count = prevStatus.count + 1;
  const blockCount = Math.floor(count / batasPelanggaran);
  const isBlocked = blockCount > maxBlokir;

  const tz = SS.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  const timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');

  sheetPel.appendRow([timestamp, npm, nama, kelas, cleanMk, jenisPelanggaran, count]);

  if (mhs) {
    const totalPelanggaranAllMk = (Number(mhs.JML_PELANGGARAN) || 0) + 1;
    sheetMhs.getRange(mhs._rowIndex, 6).setValue(totalPelanggaranAllMk);
  }

  return {
    count: count,
    batasPelanggaran: batasPelanggaran,
    blockCount: blockCount,
    maxBlokir: maxBlokir,
    blocked: isBlocked,
    kodeMk: cleanMk
  };
}

// 4. SUBMIT JAWABAN & HITUNG SKOR OTOMATIS (TANPA BATASAN WAKTU PENGIRIMAN)
// Bila maxBlokir >= 5, nilai yang dipakai pada sheet HASIL adalah nilai terakhir (memperbarui baris hasil sebelumnya jika ada)
function submitExam(payload) {
  const { npm, nama, kelas, kodeMk, jenisUjian, answers, pelanggaranCount, isBlocked } = payload || {};
  const cleanMk = String(kodeMk || '').trim().toUpperCase();
  const cleanJenis = EXAM_CATEGORIES.includes(String(jenisUjian || '').trim().toUpperCase())
    ? String(jenisUjian).trim().toUpperCase()
    : '';

  const allSoalMk = getSheetData('SOAL').filter(s => String(s.KODE_MK).trim().toUpperCase() === cleanMk);
  const specificSoal = cleanJenis
    ? allSoalMk.filter(s => String(s.KATEGORI_UJIAN || 'UTS').trim().toUpperCase() === cleanJenis)
    : allSoalMk;
  const soalList = specificSoal.length > 0 ? specificSoal : allSoalMk;

  const settings = getSheetData('PENGATURAN');
  const kkm = Number(settings.find(s => s.KEY === 'KKM')?.VALUE || 70);
  const batasPelanggaran = getBatasPelanggaranSetting(settings);
  const maxBlokir = getMaxBlokirSetting(settings);

  let totalScore = 0;
  let maxPossibleScore = 0;
  const essayItems = [];

  soalList.forEach(soal => {
    const jenis = String(soal.JENIS_SOAL).trim().toUpperCase();
    const userAns = answers ? answers[soal.ID_SOAL] : undefined;

    if (jenis === 'ESSAY') {
      essayItems.push({
        idSoal: soal.ID_SOAL,
        pertanyaan: soal.PERTANYAAN,
        jawaban: userAns !== undefined && userAns !== null ? String(userAns).trim() : ''
      });
      return;
    }

    const bobot = Number(soal.SKOR) || 2;
    maxPossibleScore += bobot;
    if (!userAns) return;

    const kunci = String(soal.KUNCI_JAWABAN).trim().toUpperCase();

    if (jenis === 'PGS') {
      if (String(userAns).trim().toUpperCase() === kunci) {
        totalScore += bobot;
      }
    } else if (jenis === 'PGK') {
      const kArr = kunci.split(',').map(x => x.trim()).sort().join(',');
      const uArr = Array.isArray(userAns) ? userAns.map(x => String(x).trim().toUpperCase()).sort().join(',') : '';
      if (kArr === uArr) totalScore += bobot;
    } else if (jenis === 'PKKS') {
      const kArr = kunci.split(',').map(x => x.trim());
      const uArr = Array.isArray(userAns) ? userAns.map(x => String(x).trim().toUpperCase()) : [];
      if (kArr.length === uArr.length && kArr.every((val, idx) => val === uArr[idx])) {
        totalScore += bobot;
      }
    }
  });

  const tz = SS.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  const timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  const mkLabelHasil = cleanJenis ? `${cleanMk} [${cleanJenis}]` : cleanMk;

  if (essayItems.length > 0) {
    const essaySheet = getOrCreateEssaySheet();
    const eData = essaySheet.getDataRange().getValues();
    const eHeaderIdx = getHeaderRowIndex(eData);
    const eHeaders = eData[eHeaderIdx].map(h => String(h).trim().toUpperCase());
    const eNpmCol = eHeaders.indexOf('NPM');
    const eMkCol = eHeaders.indexOf('KODE_MK');
    const eJnsCol = eHeaders.indexOf('JENIS_UJIAN');
    const targetJns = cleanJenis || 'UTS';

    if (maxBlokir >= 5) {
      for (let r = eData.length - 1; r >= eHeaderIdx + 1; r--) {
        const rNpm = eNpmCol >= 0 ? String(eData[r][eNpmCol] || '').trim() : '';
        const rMk = eMkCol >= 0 ? String(eData[r][eMkCol] || '').trim().toUpperCase() : '';
        const rJns = eJnsCol >= 0 ? String(eData[r][eJnsCol] || '').trim().toUpperCase() : 'UTS';
        if (rNpm === String(npm).trim() && rMk === cleanMk && rJns === targetJns) {
          essaySheet.deleteRow(r + 1);
        }
      }
    }

    essayItems.forEach(item => {
      essaySheet.appendRow([
        timestamp, npm, nama, kelas, cleanMk, targetJns,
        item.idSoal, item.pertanyaan, item.jawaban, '', 'MENUNGGU_NILAI_ADMIN'
      ]);
    });
  }

  const subjectStatus = getSubjectViolationStatus(npm, cleanMk, maxBlokir, null, batasPelanggaran);
  const actualPelanggaranMk = Math.max(Number(pelanggaranCount) || 0, subjectStatus.count);
  const actualBlockCount = Math.floor(actualPelanggaranMk / batasPelanggaran);
  const blockedOnSubject = Boolean(isBlocked) || (actualBlockCount > maxBlokir);

  const hasObjective = maxPossibleScore > 0;
  const finalNilai = hasObjective ? Math.round((totalScore / maxPossibleScore) * 100) : 0;
  const statusLulus = essayItems.length > 0 && !hasObjective
    ? 'MENUNGGU_ESSAY'
    : (finalNilai >= kkm ? 'LULUS' : 'REMEDIAL');

  const sheetHasil = SS.getSheetByName('HASIL');
  const hasilRowValues = [
    timestamp, npm, nama, kelas, mkLabelHasil, finalNilai, statusLulus, actualPelanggaranMk
  ];

  // Bila batas blokir disetting 5 kali (maxBlokir >= 5), nilai yang dipakai adalah nilai yang terakhir
  if (maxBlokir >= 5 && sheetHasil) {
    const hData = sheetHasil.getDataRange().getValues();
    const hHeaderIdx = getHeaderRowIndex(hData);
    let existingRow = -1;
    for (let r = hData.length - 1; r >= hHeaderIdx + 1; r--) {
      const rNpm = String(hData[r][1] || '').trim();
      const parsedRowMk = parseMkAndCategory(hData[r][4], '');
      const rMk = String(hData[r][4] || '').trim().toUpperCase();
      const sameSubject = parsedRowMk.kodeMk === cleanMk || rMk === cleanMk;
      const sameCategory = !cleanJenis || (parsedRowMk.kategori || 'UTS') === cleanJenis;
      if (rNpm === String(npm).trim() && sameSubject && sameCategory) {
        existingRow = r + 1;
        break;
      }
    }

    if (existingRow > 0) {
      sheetHasil.getRange(existingRow, 1, 1, 8).setValues([hasilRowValues]);
    } else {
      sheetHasil.appendRow(hasilRowValues);
    }
  } else {
    sheetHasil.appendRow(hasilRowValues);
  }

  const mhs = getSheetData('MAHASISWA').find(m => String(m.NPM).trim() === String(npm).trim());
  if (mhs) {
    const sheetMhs = SS.getSheetByName('MAHASISWA');
    sheetMhs.getRange(mhs._rowIndex, 4).setValue('SUDAH UJIAN');
  }

  return {
    status: 'success',
    nilai: finalNilai,
    statusLulus: statusLulus,
    kkm: kkm,
    hasPendingEssay: essayItems.length > 0,
    blockedOnSubject: blockedOnSubject,
    pelanggaranCount: actualPelanggaranMk,
    blockCount: actualBlockCount,
    batasPelanggaran: batasPelanggaran,
    maxBlokir: maxBlokir,
    usedLatestScore: maxBlokir >= 5
  };
}

// ================= ADMIN CRUD ENDPOINTS =================

function getAdminDashboardData() {
  const uploads = getSheetData(ASSIGNMENT_UPLOAD_SHEET_NAME).map(row => {
    const fId = String(row.DRIVE_FILE_ID || '').trim();
    const normalizedLink = fId
      ? `https://drive.google.com/file/d/${fId}/view?usp=sharing`
      : String(row.LINK_DOKUMEN || '').trim();
    return Object.assign({}, row, { LINK_DOKUMEN: normalizedLink });
  });

  return {
    mahasiswa: getSheetData('MAHASISWA'),
    mataKuliah: getSheetData('MATA_KULIAH'),
    soal: getSheetData('SOAL'),
    jadwal: getSheetData('JADWAL'),
    hasil: getSheetData('HASIL'),
    pelanggaran: getSheetData('PELANGGARAN'),
    pengaturan: getSheetData('PENGATURAN'),
    kelompokTugas: getSheetData(GROUP_SHEET_NAME),
    jawabanEssay: getSheetData(ESSAY_SHEET_NAME),
    soalBlueprints: getExamSoalBlueprints(),
    uploadPenugasan: uploads
  };
}

function saveEssayGradeByAdmin(payload) {
  const { npm, kodeMk, jenisUjian, nilaiEssay, itemGrades } = payload || {};
  const cleanNpm = String(npm || '').trim();
  const cleanMk = String(kodeMk || '').trim().toUpperCase();
  const cleanJenis = EXAM_CATEGORIES.includes(String(jenisUjian || '').trim().toUpperCase())
    ? String(jenisUjian).trim().toUpperCase()
    : 'UTS';

  const essaySheet = getOrCreateEssaySheet();
  const eData = essaySheet.getDataRange().getValues();
  const eHeaderIdx = getHeaderRowIndex(eData);
  const eHeaders = eData[eHeaderIdx].map(h => String(h).trim().toUpperCase());
  const npmCol = eHeaders.indexOf('NPM');
  const mkCol = eHeaders.indexOf('KODE_MK');
  const jnsCol = eHeaders.indexOf('JENIS_UJIAN');
  const nilaiCol = eHeaders.indexOf('NILAI_ADMIN');
  const statusCol = eHeaders.indexOf('STATUS_PENILAIAN');

  let computedScore = Number(nilaiEssay);

  if (Array.isArray(itemGrades) && itemGrades.length > 0) {
    let sum = 0;
    let cnt = 0;
    itemGrades.forEach(ig => {
      const sc = Math.max(0, Math.min(100, Number(ig.nilai) || 0));
      sum += sc;
      cnt++;
      if (ig._rowIndex && nilaiCol >= 0) {
        essaySheet.getRange(ig._rowIndex, nilaiCol + 1).setValue(sc);
        if (statusCol >= 0) essaySheet.getRange(ig._rowIndex, statusCol + 1).setValue('DINILAI_ADMIN');
      }
    });
    if (cnt > 0 && Number.isNaN(computedScore)) {
      computedScore = Math.round(sum / cnt);
    }
  } else {
    const finalSingle = Math.max(0, Math.min(100, Math.round(Number(nilaiEssay) || 0)));
    computedScore = finalSingle;
    for (let r = eHeaderIdx + 1; r < eData.length; r++) {
      const rNpm = npmCol >= 0 ? String(eData[r][npmCol] || '').trim() : '';
      const rMk = mkCol >= 0 ? String(eData[r][mkCol] || '').trim().toUpperCase() : '';
      const rJns = jnsCol >= 0 ? String(eData[r][jnsCol] || '').trim().toUpperCase() : 'UTS';
      if (rNpm === cleanNpm && rMk === cleanMk && (!cleanJenis || rJns === cleanJenis)) {
        if (nilaiCol >= 0) essaySheet.getRange(r + 1, nilaiCol + 1).setValue(finalSingle);
        if (statusCol >= 0) essaySheet.getRange(r + 1, statusCol + 1).setValue('DINILAI_ADMIN');
      }
    }
  }

  const finalScore = Math.max(0, Math.min(100, Math.round(Number(computedScore) || 0)));
  const settings = getSheetData('PENGATURAN');
  const kkm = Number(settings.find(s => s.KEY === 'KKM')?.VALUE || 70);
  const statusLulus = finalScore >= kkm ? 'LULUS' : 'REMEDIAL';

  const sheetHasil = SS.getSheetByName('HASIL');
  const hData = sheetHasil.getDataRange().getValues();
  const hHeaderIdx = getHeaderRowIndex(hData);
  const tz = SS.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  const timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  const mkLabel = `${cleanMk} [${cleanJenis}]`;

  let matchedHasilRow = -1;
  for (let r = hHeaderIdx + 1; r < hData.length; r++) {
    const rNpm = String(hData[r][1] || '').trim();
    const rMk = String(hData[r][4] || '').trim().toUpperCase();
    if (rNpm === cleanNpm && (rMk === mkLabel || rMk === cleanMk)) {
      matchedHasilRow = r + 1;
    }
  }

  if (matchedHasilRow > 0) {
    sheetHasil.getRange(matchedHasilRow, 1).setValue(timestamp);
    sheetHasil.getRange(matchedHasilRow, 6).setValue(finalScore);
    sheetHasil.getRange(matchedHasilRow, 7).setValue(statusLulus);
  }

  return getAdminDashboardData();
}

function deleteEssayData(mode, rowIndex) {
  const sheet = getOrCreateEssaySheet();
  const data = sheet.getDataRange().getValues();
  const startDataRow = getHeaderRowIndex(data) + 2;
  const lastRow = sheet.getLastRow();
  const numRows = lastRow - startDataRow + 1;

  if (mode === 'one' && rowIndex >= startDataRow) {
    sheet.deleteRow(rowIndex);
  } else if (mode === 'all' && numRows > 0) {
    sheet.deleteRows(startDataRow, numRows);
  }
  return getAdminDashboardData();
}

function deleteKelompokTugasData(mode, rowIndex) {
  const sheet = getOrCreateGroupSheet();
  const data = sheet.getDataRange().getValues();
  const startDataRow = getHeaderRowIndex(data) + 2;
  const lastRow = sheet.getLastRow();
  const numRows = lastRow - startDataRow + 1;

  if (mode === 'one' && rowIndex >= startDataRow) {
    sheet.deleteRow(rowIndex);
  } else if (mode === 'all' && numRows > 0) {
    sheet.deleteRows(startDataRow, numRows);
  }
  return getAdminDashboardData();
}

function saveGroupAssignmentScore(payload) {
  const { kodeMk, kelas, namaKelompok, memberNpms, nilai } = payload || {};
  const cleanMk = String(kodeMk || '').trim().toUpperCase();
  const cleanKelas = String(kelas || '').trim().toUpperCase();
  const cleanGroup = String(namaKelompok || '').trim().toUpperCase();
  const scoreVal = Number(nilai);

  if (!cleanMk || Number.isNaN(scoreVal)) {
    throw new Error('Mata kuliah dan nilai penugasan wajib diisi dengan angka valid.');
  }

  const finalScore = Math.max(0, Math.min(100, Math.round(scoreVal)));
  const settings = getSheetData('PENGATURAN');
  const kkm = Number(settings.find(s => s.KEY === 'KKM')?.VALUE || 70);
  const statusLulus = finalScore >= kkm ? 'LULUS' : 'REMEDIAL';

  const mhsList = getSheetData('MAHASISWA');
  const groupList = getSheetData(GROUP_SHEET_NAME);

  let targetNpms = Array.isArray(memberNpms) ? memberNpms.map(x => String(x).trim()).filter(Boolean) : [];
  if (targetNpms.length === 0 && cleanGroup) {
    const grpObj = groupList.find(g =>
      String(g.KODE_MK || '').trim().toUpperCase() === cleanMk &&
      String(g.NAMA_KELOMPOK || '').trim().toUpperCase() === cleanGroup &&
      (!cleanKelas || String(g.KELAS || '').trim().toUpperCase() === cleanKelas)
    );
    if (grpObj && grpObj.ANGGOTA_NPM) {
      targetNpms = String(grpObj.ANGGOTA_NPM).split(',').map(x => x.trim()).filter(Boolean);
    }
  }

  targetNpms = [...new Set(targetNpms)];
  if (targetNpms.length === 0) {
    throw new Error('Tidak ada anggota kelompok yang dipilih untuk dinilai.');
  }

  const sheetHasil = SS.getSheetByName('HASIL');
  const sheetMhs = SS.getSheetByName('MAHASISWA');
  const tz = SS.getSpreadsheetTimeZone() || 'Asia/Jakarta';
  const timestamp = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd HH:mm:ss');
  const mkLabel = `${cleanMk} [PENUGASAN]`;

  targetNpms.forEach(npm => {
    const mhs = mhsList.find(m => String(m.NPM).trim() === npm);
    const namaMhs = mhs ? String(mhs.NAMA).trim() : npm;
    const kelasMhs = mhs ? String(mhs.KELAS || cleanKelas || '-').trim().toUpperCase() : (cleanKelas || '-');
    const pelCount = getSubjectViolationStatus(npm, cleanMk).count;

    const hData = sheetHasil.getDataRange().getValues();
    const hHeaderIdx = getHeaderRowIndex(hData);
    let existingRow = -1;
    for (let r = hHeaderIdx + 1; r < hData.length; r++) {
      const rNpm = String(hData[r][1] || '').trim();
      const rMk = String(hData[r][4] || '').trim().toUpperCase();
      if (rNpm === npm && rMk === mkLabel) {
        existingRow = r + 1;
        break;
      }
    }

    if (existingRow > 0) {
      sheetHasil.getRange(existingRow, 1, 1, 8).setValues([[
        timestamp, npm, namaMhs, kelasMhs, mkLabel, finalScore, statusLulus, pelCount
      ]]);
    } else {
      sheetHasil.appendRow([
        timestamp, npm, namaMhs, kelasMhs, mkLabel, finalScore, statusLulus, pelCount
      ]);
    }

    if (mhs && mhs._rowIndex) {
      sheetMhs.getRange(mhs._rowIndex, 4).setValue('SUDAH UJIAN');
    }
  });

  return getAdminDashboardData();
}

// CRUD Mahasiswa
function addMahasiswa(npm, nama, kelas) {
  SS.getSheetByName('MAHASISWA').appendRow([String(npm).trim(), String(nama).trim(), String(kelas).trim().toUpperCase(), 'BELUM UJIAN', 'AKTIF', 0]);
  return getAdminDashboardData();
}

function updateMahasiswa(rowIndex, npm, nama, kelas) {
  const sheet = SS.getSheetByName('MAHASISWA');
  const startDataRow = getHeaderRowIndex(sheet.getDataRange().getValues()) + 2;
  if (rowIndex >= startDataRow) {
    sheet.getRange(rowIndex, 1).setValue(String(npm).trim());
    sheet.getRange(rowIndex, 2).setValue(String(nama).trim());
    sheet.getRange(rowIndex, 3).setValue(String(kelas).trim().toUpperCase());
  }
  return getAdminDashboardData();
}

function importMahasiswaBatch(rows) {
  const sheet = SS.getSheetByName('MAHASISWA');
  rows.forEach(r => {
    if (r.NPM && r.NAMA) {
      sheet.appendRow([String(r.NPM).trim(), String(r.NAMA).trim(), String(r.KELAS || '-').trim().toUpperCase(), 'BELUM UJIAN', 'AKTIF', 0]);
    }
  });
  return getAdminDashboardData();
}

function manageMahasiswaAction(action, rowIndex) {
  const sheet = SS.getSheetByName('MAHASISWA');
  const data = sheet.getDataRange().getValues();
  const headerIdx = getHeaderRowIndex(data);
  const startDataRow = headerIdx + 2;
  const lastRow = sheet.getLastRow();
  const numRows = lastRow - startDataRow + 1;

  if (action === 'delete_one' && rowIndex >= startDataRow) sheet.deleteRow(rowIndex);
  if (action === 'delete_all' && numRows > 0) sheet.deleteRows(startDataRow, numRows);
  if (action === 'reset_ujian_one' && rowIndex >= startDataRow) sheet.getRange(rowIndex, 4).setValue('BELUM UJIAN');
  if (action === 'reset_ujian_all' && numRows > 0) sheet.getRange(startDataRow, 4, numRows, 1).setValue('BELUM UJIAN');

  if (action === 'reset_blokir_one' && rowIndex >= startDataRow) {
    const targetNpm = String(sheet.getRange(rowIndex, 1).getValue() || '').trim();
    sheet.getRange(rowIndex, 5).setValue('AKTIF');
    sheet.getRange(rowIndex, 6).setValue(0);
    if (targetNpm) {
      deletePelanggaranByNpm(targetNpm);
    }
  }
  if (action === 'reset_blokir_all' && numRows > 0) {
    sheet.getRange(startDataRow, 5, numRows, 1).setValue('AKTIF');
    sheet.getRange(startDataRow, 6, numRows, 1).setValue(0);
    clearPelanggaranRowsOnly();
  }
  return getAdminDashboardData();
}

function deletePelanggaranByNpm(npm, kodeMk) {
  const sheetPel = SS.getSheetByName('PELANGGARAN');
  if (!sheetPel) return;
  const pData = sheetPel.getDataRange().getValues();
  const pHeaderIdx = getHeaderRowIndex(pData);
  const cleanNpm = String(npm || '').trim();
  const cleanMk = kodeMk ? parseMkAndCategory(kodeMk, '').kodeMk : '';

  for (let r = pData.length - 1; r >= pHeaderIdx + 1; r--) {
    const rNpm = String(pData[r][1] || '').trim();
    const rMk = parseMkAndCategory(pData[r][4], '').kodeMk;
    if (rNpm === cleanNpm && (!cleanMk || rMk === cleanMk)) {
      sheetPel.deleteRow(r + 1);
    }
  }
}

function clearPelanggaranRowsOnly() {
  const sheet = SS.getSheetByName('PELANGGARAN');
  if (!sheet) return;
  const data = sheet.getDataRange().getValues();
  const startDataRow = getHeaderRowIndex(data) + 2;
  const lastRow = sheet.getLastRow();
  const numRows = lastRow - startDataRow + 1;
  if (numRows > 0) {
    sheet.deleteRows(startDataRow, numRows);
  }
}

function resetBlokirMahasiswaByMk(npm, kodeMk) {
  const cleanNpm = String(npm || '').trim();
  const cleanMk = parseMkAndCategory(kodeMk, '').kodeMk;
  if (cleanNpm && cleanMk) {
    deletePelanggaranByNpm(cleanNpm, cleanMk);

    const sheetMhs = SS.getSheetByName('MAHASISWA');
    const mhsData = getSheetData('MAHASISWA');
    const mhs = mhsData.find(m => String(m.NPM).trim() === cleanNpm);
    if (mhs) {
      const remainingTotal = getSheetData('PELANGGARAN').filter(p => String(p.NPM).trim() === cleanNpm).length;
      sheetMhs.getRange(mhs._rowIndex, 5).setValue('AKTIF');
      sheetMhs.getRange(mhs._rowIndex, 6).setValue(remainingTotal);
    }
  }
  return getAdminDashboardData();
}

// CRUD Mata Kuliah
function addMataKuliah(kode, nama, sks) {
  SS.getSheetByName('MATA_KULIAH').appendRow([String(kode).trim().toUpperCase(), String(nama).trim(), Number(sks) || 2]);
  return getAdminDashboardData();
}

function updateMataKuliah(rowIndex, kode, nama, sks) {
  const sheet = SS.getSheetByName('MATA_KULIAH');
  const startDataRow = getHeaderRowIndex(sheet.getDataRange().getValues()) + 2;
  if (rowIndex >= startDataRow) {
    sheet.getRange(rowIndex, 1).setValue(String(kode).trim().toUpperCase());
    sheet.getRange(rowIndex, 2).setValue(String(nama).trim());
    sheet.getRange(rowIndex, 3).setValue(Number(sks) || 2);
  }
  return getAdminDashboardData();
}

function importMataKuliahBatch(rows) {
  const sheet = SS.getSheetByName('MATA_KULIAH');
  rows.forEach(r => {
    if (r.KODE_MK && r.NAMA_MK) {
      sheet.appendRow([String(r.KODE_MK).trim().toUpperCase(), String(r.NAMA_MK).trim(), Number(r.SKS) || 2]);
    }
  });
  return getAdminDashboardData();
}

function deleteMataKuliah(mode, rowIndex) {
  const sheet = SS.getSheetByName('MATA_KULIAH');
  const data = sheet.getDataRange().getValues();
  const startDataRow = getHeaderRowIndex(data) + 2;
  const lastRow = sheet.getLastRow();
  const numRows = lastRow - startDataRow + 1;

  if (mode === 'one' && rowIndex >= startDataRow) sheet.deleteRow(rowIndex);
  if (mode === 'all' && numRows > 0) sheet.deleteRows(startDataRow, numRows);
  return getAdminDashboardData();
}

// CRUD Soal
function addSoal(data) {
  const id = 'SOAL-' + new Date().getTime();
  const meta = parseJenisSoalValue(data.jenis, data.kategoriUjian);
  const kunciVal = meta.formatSoal === 'ESSAY' ? 'MANUAL_ADMIN' : String(data.kunci || '').trim().toUpperCase();
  SS.getSheetByName('SOAL').appendRow([
    id, String(data.kodeMk).trim().toUpperCase(), meta.storedValue, data.pertanyaan, data.gambar || '',
    data.opsiA || '', data.opsiB || '', data.opsiC || '', data.opsiD || '', data.opsiE || '',
    kunciVal, Number(data.skor) || 2
  ]);
  return getAdminDashboardData();
}

function importSoalBatch(rows) {
  const sheet = SS.getSheetByName('SOAL');
  const baseTs = new Date().getTime();
  const newRows = [];

  (rows || []).forEach((data, idx) => {
    if (!data || !data.pertanyaan) return;
    const meta = parseJenisSoalValue(data.jenis, data.kategoriUjian);
    const kunciStr = meta.formatSoal === 'ESSAY'
      ? (String(data.kunci || '').trim().toUpperCase() || 'MANUAL_ADMIN')
      : String(data.kunci || '').trim().toUpperCase();
    if (!kunciStr) return;

    const id = 'SOAL-' + (baseTs + idx);
    newRows.push([
      id,
      String(data.kodeMk || '').trim().toUpperCase(),
      meta.storedValue,
      data.pertanyaan,
      data.gambar || '',
      data.opsiA || '',
      data.opsiB || '',
      data.opsiC || '',
      data.opsiD || '',
      data.opsiE || '',
      kunciStr,
      Number(data.skor) || 2
    ]);
  });

  if (newRows.length > 0) {
    const startRow = sheet.getLastRow() + 1;
    sheet.getRange(startRow, 1, newRows.length, 12).setValues(newRows);
  }
  return getAdminDashboardData();
}

function updateSoal(rowIndex, data) {
  const sheet = SS.getSheetByName('SOAL');
  const startDataRow = getHeaderRowIndex(sheet.getDataRange().getValues()) + 2;
  if (rowIndex >= startDataRow) {
    const meta = parseJenisSoalValue(data.jenis, data.kategoriUjian);
    const kunciVal = meta.formatSoal === 'ESSAY' ? 'MANUAL_ADMIN' : String(data.kunci || '').trim().toUpperCase();
    sheet.getRange(rowIndex, 2, 1, 11).setValues([[
      String(data.kodeMk || '').trim().toUpperCase(),
      meta.storedValue,
      data.pertanyaan || '',
      data.gambar || '',
      data.opsiA || '',
      data.opsiB || '',
      data.opsiC || '',
      data.opsiD || '',
      data.opsiE || '',
      kunciVal,
      Number(data.skor) || 2
    ]]);
  }
  return getAdminDashboardData();
}

function manageSoal(action, rowIndex, kodeMk, skorVal) {
  const sheet = SS.getSheetByName('SOAL');
  const data = sheet.getDataRange().getValues();
  const headerIdx = getHeaderRowIndex(data);
  const startDataRow = headerIdx + 2;

  if (action === 'delete_one' && rowIndex >= startDataRow) {
    sheet.deleteRow(rowIndex);
  } else if (action === 'update_score_one' && rowIndex >= startDataRow) {
    sheet.getRange(rowIndex, 12).setValue(Number(skorVal) || 2);
  } else if (action === 'score_by_mk' && kodeMk) {
    const targetMk = String(kodeMk).trim().toUpperCase();
    for (let r = data.length - 1; r >= headerIdx + 1; r--) {
      if (String(data[r][1] || '').trim().toUpperCase() === targetMk) {
        sheet.getRange(r + 1, 12).setValue(Number(skorVal) || 2);
      }
    }
  } else if (action === 'delete_by_mk' && kodeMk) {
    const targetMk = String(kodeMk).trim().toUpperCase();
    for (let r = data.length - 1; r >= headerIdx + 1; r--) {
      if (String(data[r][1] || '').trim().toUpperCase() === targetMk) {
        sheet.deleteRow(r + 1);
      }
    }
  }
  return getAdminDashboardData();
}

// CRUD Jadwal
function saveJadwal(kodeMk, kelas, tanggal, waktuMulai, waktuSelesai, jenisUjian) {
  const sheet = SS.getSheetByName('JADWAL');
  const id = 'JDW-' + new Date().getTime();
  const cleanMk = String(kodeMk || '').trim().toUpperCase();
  const cleanJenis = EXAM_CATEGORIES.includes(String(jenisUjian || '').trim().toUpperCase())
    ? String(jenisUjian).trim().toUpperCase()
    : 'UTS';
  const mkLabel = `${cleanMk} [${cleanJenis}]`;
  const cleanTgl = String(tanggal || '').trim();
  const cleanMulai = normalizeTimeHHmm(waktuMulai, 'Asia/Jakarta');
  const cleanSelesai = normalizeTimeHHmm(waktuSelesai, 'Asia/Jakarta');
  sheet.appendRow([
    id,
    mkLabel,
    String(kelas || 'SEMUA').trim().toUpperCase(),
    cleanTgl ? `'${cleanTgl}` : '',
    cleanMulai ? `'${cleanMulai}` : '',
    cleanSelesai ? `'${cleanSelesai}` : ''
  ]);
  return getAdminDashboardData();
}

function updateJadwal(rowIndex, kodeMk, kelas, tanggal, waktuMulai, waktuSelesai, jenisUjian) {
  const sheet = SS.getSheetByName('JADWAL');
  const startDataRow = getHeaderRowIndex(sheet.getDataRange().getValues()) + 2;
  if (rowIndex >= startDataRow) {
    const cleanMk = String(kodeMk || '').trim().toUpperCase();
    const cleanJenis = EXAM_CATEGORIES.includes(String(jenisUjian || '').trim().toUpperCase())
      ? String(jenisUjian).trim().toUpperCase()
      : 'UTS';
    const mkLabel = `${cleanMk} [${cleanJenis}]`;
    const cleanTgl = String(tanggal || '').trim();
    const cleanMulai = normalizeTimeHHmm(waktuMulai, 'Asia/Jakarta');
    const cleanSelesai = normalizeTimeHHmm(waktuSelesai, 'Asia/Jakarta');
    sheet.getRange(rowIndex, 2, 1, 5).setValues([[
      mkLabel,
      String(kelas || 'SEMUA').trim().toUpperCase(),
      cleanTgl ? `'${cleanTgl}` : '',
      cleanMulai ? `'${cleanMulai}` : '',
      cleanSelesai ? `'${cleanSelesai}` : ''
    ]]);
  }
  return getAdminDashboardData();
}

function deleteJadwal(rowIndex) {
  const sheet = SS.getSheetByName('JADWAL');
  const startDataRow = getHeaderRowIndex(sheet.getDataRange().getValues()) + 2;
  if (rowIndex >= startDataRow) {
    sheet.deleteRow(rowIndex);
  }
  return getAdminDashboardData();
}

// CRUD Hasil (mendukung hapus per baris, per mata kuliah, atau per kategori ujian: UTS/UAS/QUIZ/PENUGASAN)
function deleteHasil(mode, rowIndex, kodeMk, jenisUjian) {
  const sheet = SS.getSheetByName('HASIL');
  const data = sheet.getDataRange().getValues();
  const headerIdx = getHeaderRowIndex(data);
  const startDataRow = headerIdx + 2;
  const cleanJenis = EXAM_CATEGORIES.includes(String(jenisUjian || '').trim().toUpperCase())
    ? String(jenisUjian).trim().toUpperCase()
    : '';

  if (mode === 'one' && rowIndex >= startDataRow) {
    sheet.deleteRow(rowIndex);
  } else if (mode === 'by_mk' && kodeMk) {
    const targetMk = String(kodeMk).trim().toUpperCase();
    for (let r = data.length - 1; r >= headerIdx + 1; r--) {
      const parsed = parseMkAndCategory(data[r][4], '');
      const mkMatch = parsed.kodeMk === targetMk;
      const catMatch = !cleanJenis || (parsed.kategori || 'UTS') === cleanJenis;
      if (mkMatch && catMatch) {
        sheet.deleteRow(r + 1);
      }
    }
  } else if (mode === 'by_category' && cleanJenis) {
    for (let r = data.length - 1; r >= headerIdx + 1; r--) {
      const parsed = parseMkAndCategory(data[r][4], '');
      if ((parsed.kategori || 'UTS') === cleanJenis) {
        sheet.deleteRow(r + 1);
      }
    }
  }
  return getAdminDashboardData();
}

// CRUD Pelanggaran
function clearPelanggaran() {
  clearPelanggaranRowsOnly();
  const sheetMhs = SS.getSheetByName('MAHASISWA');
  if (sheetMhs) {
    const data = sheetMhs.getDataRange().getValues();
    const startDataRow = getHeaderRowIndex(data) + 2;
    const lastRow = sheetMhs.getLastRow();
    const numRows = lastRow - startDataRow + 1;
    if (numRows > 0) {
      sheetMhs.getRange(startDataRow, 5, numRows, 1).setValue('AKTIF');
      sheetMhs.getRange(startDataRow, 6, numRows, 1).setValue(0);
    }
  }
  return getAdminDashboardData();
}

// CRUD Pengaturan (mendukung BATAS_PELANGGARAN terpisah dari MAX_BLOKIR)
function updatePengaturan(adminUser, adminPass, tokenUjian, kkm, maxBlokir, batasPelanggaran) {
  const sheet = SS.getSheetByName('PENGATURAN');
  const data = sheet.getDataRange().getValues();
  const headerIdx = getHeaderRowIndex(data);
  const currentSettings = getSheetData('PENGATURAN');

  const parsedMaxBlokir = (maxBlokir !== undefined && maxBlokir !== null && maxBlokir !== '' && !Number.isNaN(Number(maxBlokir)))
    ? Math.max(0, Math.floor(Number(maxBlokir)))
    : getMaxBlokirSetting(currentSettings);

  const parsedBatasPelanggaran = (batasPelanggaran !== undefined && batasPelanggaran !== null && batasPelanggaran !== '' && !Number.isNaN(Number(batasPelanggaran)))
    ? Math.max(1, Math.floor(Number(batasPelanggaran)))
    : getBatasPelanggaranSetting(currentSettings);

  const updates = {
    ADMIN_USER: String(adminUser || '').trim(),
    ADMIN_PASS: String(adminPass || '').trim(),
    TOKEN_UJIAN: String(tokenUjian || '').trim().toUpperCase(),
    KKM: Number(kkm) || 70,
    MAX_BLOKIR: parsedMaxBlokir,
    BATAS_PELANGGARAN: parsedBatasPelanggaran
  };

  const foundKeys = {};
  for (let r = headerIdx + 1; r < data.length; r++) {
    const k = String(data[r][0] || '').trim().toUpperCase();
    if (Object.prototype.hasOwnProperty.call(updates, k)) {
      sheet.getRange(r + 1, 2).setValue(updates[k]);
      foundKeys[k] = true;
    }
  }

  if (!foundKeys.MAX_BLOKIR) {
    sheet.appendRow(['MAX_BLOKIR', updates.MAX_BLOKIR]);
  }
  if (!foundKeys.BATAS_PELANGGARAN) {
    sheet.appendRow(['BATAS_PELANGGARAN', updates.BATAS_PELANGGARAN]);
  }

  return getAdminDashboardData();
}
