/* =====================================================================
 * PORTAL UJIAN SMA NUGRAHA BANDUNG — Backend Google Apps Script (Code.gs)
 * =====================================================================
 * Struktur sheet sesuai Google Sheets Anda:
 * 1. Siswa            : Nama Sekolah | Nama siswa | Nomor peserta | Kelas | Password
 * 2. Admin            : username | password | nama | sekolah (isi * untuk semua sekolah)
 * 3. Pengaturan Ujian : id | school | kelas | name | link | max | duration | status
 * 4. Sesi             : id | examId | examName | school | nomor | nama | kelas | status | violations | max | start | end | last | note | lockCount | unlockAt
 * 5. Log Pelanggaran  : id | sessionId | time | school | nomor | nama | type | detail | n
 * ===================================================================== */

const SHEET_SISWA = 'Siswa';
const SHEET_ADMIN = 'Admin';
const SHEET_EXAM  = 'Pengaturan Ujian';
const SHEET_SESI  = 'Sesi';
const SHEET_LOG   = 'Log Pelanggaran';

const SESI_HEADERS = [
  'id', 'examId', 'examName', 'school', 'nomor', 'nama', 'kelas',
  'status', 'violations', 'max', 'start', 'end', 'last', 'note',
  'lockCount', 'unlockAt'
];

function doGet() {
  return jsonOut({ ok: true, message: 'API Portal Ujian aktif.' });
}

function doPost(e) {
  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);
    const action = String(data.action || '').trim();

    switch (action) {
      // Publik / Auth
      case 'getSchools':        return jsonOut(getSchools());
      case 'getClasses':        return jsonOut(getClasses(data));
      case 'loginSiswa':        return jsonOut(loginSiswa(data));
      case 'loginAdmin':        return jsonOut(loginAdmin(data));

      // Siswa & Ujian
      case 'getExams':          return jsonOut(getExams(data));
      case 'startExam':         return jsonOut(startExam(data));
      case 'heartbeat':         return jsonOut(heartbeat(data));
      case 'logViolation':      return jsonOut(logViolation(data));
      case 'finishExam':        return jsonOut(finishExam(data));

      // Admin — Ujian & Monitoring
      case 'saveExam':          return jsonOut(saveExam(data));
      case 'deleteExam':        return jsonOut(deleteExam(data));
      case 'getMonitor':        return jsonOut(getMonitor(data));
      case 'resetSession':      return jsonOut(resetSession(data));
      case 'getLogs':           return jsonOut(getLogs(data));

      // Admin — Hapus Permanen Monitoring & Log
      case 'deleteSession':     return jsonOut(deleteSession(data));
      case 'deleteAllSessions': return jsonOut(deleteAllSessions(data));
      case 'deleteLog':         return jsonOut(deleteLog(data));
      case 'deleteAllLogs':     return jsonOut(deleteAllLogs(data));

      default:
        throw new Error('Action tidak dikenal: ' + action);
    }
  } catch (err) {
    return jsonOut({ ok: false, error: err.message || String(err) });
  }
}

/* ==================== HELPER ==================== */

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getSheet_(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    if (headers && headers.length) sh.appendRow(headers);
  }
  return sh;
}

function toMs_(val) {
  if (!val) return 0;
  if (val instanceof Date) return val.getTime();
  const n = Number(val);
  return isNaN(n) ? 0 : n;
}

// Hitung durasi kunci otomatis (menit): ke-1=5m, ke-2=15m, ke-3=25m, dst. (+10m kelipatan)
function calcLockMinutes_(lockCount) {
  const n = Math.max(1, Number(lockCount) || 1);
  return 5 + (n - 1) * 10;
}

function makeToken_(user) {
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('tok_' + token, JSON.stringify(user), 21600); // 6 jam
  return token;
}

function auth_(token, requireRole) {
  if (!token) throw new Error('Sesi tidak valid. Silakan login kembali.');
  const raw = CacheService.getScriptCache().get('tok_' + token);
  if (!raw) throw new Error('Sesi berakhir. Silakan login kembali.');
  const user = JSON.parse(raw);
  if (requireRole && user.role !== requireRole) throw new Error('Akses ditolak.');
  return user;
}

function extractFormUrl_(raw) {
  const s = String(raw || '').trim();
  const m = s.match(/src=["']([^"']+)["']/i);
  return m ? m[1] : s;
}

/* ==================== AUTH & DATA MASTER ==================== */

function getSchools() {
  const sh = getSheet_(SHEET_SISWA, ['Nama Sekolah', 'Nama siswa', 'Nomor peserta', 'Kelas', 'Password']);
  const rows = sh.getDataRange().getDisplayValues();
  const set = new Set();
  for (let i = 1; i < rows.length; i++) {
    const s = String(rows[i][0] || '').trim();
    if (s) set.add(s);
  }
  return { ok: true, schools: Array.from(set).sort() };
}

function getClasses(data) {
  const school = String(data.school || '').trim();
  const sh = getSheet_(SHEET_SISWA, ['Nama Sekolah', 'Nama siswa', 'Nomor peserta', 'Kelas', 'Password']);
  const rows = sh.getDataRange().getDisplayValues();
  const set = new Set();
  for (let i = 1; i < rows.length; i++) {
    const rSchool = String(rows[i][0] || '').trim();
    const rKelas  = String(rows[i][3] || '').trim();
    if (!rKelas) continue;
    if (!school || rSchool === school) set.add(rKelas);
  }
  return { ok: true, classes: Array.from(set).sort() };
}

function loginSiswa(data) {
  const school = String(data.school || '').trim();
  const nomor  = String(data.nomor || '').trim();
  const pass   = String(data.password || '').trim();
  if (!school || !nomor || !pass) throw new Error('Sekolah, nomor peserta, dan password wajib diisi.');

  const sh = getSheet_(SHEET_SISWA, ['Nama Sekolah', 'Nama siswa', 'Nomor peserta', 'Kelas', 'Password']);
  const rows = sh.getDataRange().getDisplayValues();
  const norm = v => String(v || '').trim().toLowerCase();

  for (let i = 1; i < rows.length; i++) {
    // Sesuai urutan kolom sheet: A=Sekolah, B=Nama, C=Nomor Peserta, D=Kelas, E=Password
    const rSchool = String(rows[i][0] || '').trim();
    const rNama   = String(rows[i][1] || '').trim();
    const rNomor  = String(rows[i][2] || '').trim();
    const rKelas  = String(rows[i][3] || '').trim();
    const rPass   = String(rows[i][4] || '').trim();

    if (
      norm(rSchool) === norm(school) &&
      norm(rNomor) === norm(nomor) &&
      rPass === pass
    ) {
      const user = { role: 'siswa', school: rSchool, nomor: rNomor, nama: rNama, kelas: rKelas };
      const token = makeToken_(user);
      const exams = listExamsForUser_(user, rKelas);
      return { ok: true, token: token, user: user, exams: exams };
    }
  }
  throw new Error('Nomor peserta, sekolah, atau password salah.');
}

function loginAdmin(data) {
  const username = String(data.username || '').trim();
  const pass     = String(data.password || '').trim();
  if (!username || !pass) throw new Error('Username dan password wajib diisi.');

  const sh = getSheet_(SHEET_ADMIN, ['username', 'password', 'nama', 'sekolah']);
  const rows = sh.getDataRange().getDisplayValues();
  const norm = v => String(v || '').trim().toLowerCase();

  for (let i = 1; i < rows.length; i++) {
    const rUser   = String(rows[i][0] || '').trim();
    const rPass   = String(rows[i][1] || '').trim();
    const rNama   = String(rows[i][2] || '').trim();
    const rSchool = String(rows[i][3] || '').trim();
    if (norm(rUser) === norm(username) && rPass === pass) {
      const wildcard = (rSchool === '*' || rSchool === '' || rSchool.toLowerCase() === 'semua');
      const user = { role: 'admin', username: rUser, nama: rNama, school: wildcard ? 'Semua Sekolah' : rSchool, wildcard: wildcard };
      const token = makeToken_(user);
      const exams = listExamsForUser_(user, '');
      const schools = getSchools().schools;
      return { ok: true, token: token, user: user, exams: exams, schools: schools };
    }
  }
  throw new Error('Username atau password admin salah.');
}

/* ==================== PENGATURAN UJIAN ==================== */

function listExamsForUser_(user, kelasFilter) {
  const sh = getSheet_(SHEET_EXAM, ['id', 'school', 'kelas', 'name', 'link', 'max', 'duration', 'status']);
  const rows = sh.getDataRange().getValues();

  const myStatusMap = {};
  if (user.role === 'siswa') {
    const sSh = getSheet_(SHEET_SESI, SESI_HEADERS);
    const sRows = sSh.getDataRange().getValues();
    for (let i = 1; i < sRows.length; i++) {
      if (String(sRows[i][3]).trim() === user.school && String(sRows[i][4]).trim() === user.nomor) {
        myStatusMap[String(sRows[i][1]).trim()] = String(sRows[i][7]).trim();
      }
    }
  }

  const out = [];
  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    const id = String(r[0] || '').trim();
    if (!id) continue;
    const school   = String(r[1] || '').trim();
    const kelas    = String(r[2] || 'Semua').trim();
    const name     = String(r[3] || '').trim();
    const link     = String(r[4] || '').trim();
    const max      = Number(r[5]) || 3;
    const duration = Number(r[6]) || 90;
    const status   = String(r[7] || 'Aktif').trim();

    if (user.role === 'admin') {
      if (!user.wildcard && school !== user.school) continue;
      out.push({ id, school, kelas, name, link, max, duration, status });
    } else {
      if (status !== 'Aktif') continue;
      if (school !== user.school) continue;
      const targetK = kelasFilter || user.kelas;
      if (kelas && kelas.toLowerCase() !== 'semua') {
        const list = kelas.split(',').map(x => x.trim().toLowerCase());
        if (!list.includes(targetK.toLowerCase())) continue;
      }
      out.push({ id, school, kelas, name, max, duration, status, myStatus: myStatusMap[id] || '' });
    }
  }
  return out;
}

function getExams(data) {
  const user = auth_(data.token);
  const exams = listExamsForUser_(user, String(data.kelas || '').trim());
  return { ok: true, exams: exams };
}

function saveExam(data) {
  const user = auth_(data.token, 'admin');
  const ex = data.exam || {};
  const id       = String(ex.id || '').trim() || ('EX-' + Date.now());
  const school   = user.wildcard ? String(ex.school || '').trim() : user.school;
  const kelas    = String(ex.kelas || 'Semua').trim() || 'Semua';
  const name     = String(ex.name || '').trim();
  const link     = extractFormUrl_(ex.link);
  const max      = Math.max(1, Number(ex.max) || 3);
  const duration = Math.max(1, Number(ex.duration) || 90);
  const status   = String(ex.status || 'Aktif').trim();

  if (!school || !name || !link) throw new Error('Sekolah, nama ujian, dan link Google Form wajib diisi.');

  const sh = getSheet_(SHEET_EXAM, ['id', 'school', 'kelas', 'name', 'link', 'max', 'duration', 'status']);
  const rows = sh.getDataRange().getValues();
  let found = -1;
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === id) { found = i + 1; break; }
  }
  const rowData = [id, school, kelas, name, link, max, duration, status];
  if (found > 0) sh.getRange(found, 1, 1, rowData.length).setValues([rowData]);
  else sh.appendRow(rowData);

  return { ok: true, exams: listExamsForUser_(user, '') };
}

function deleteExam(data) {
  const user = auth_(data.token, 'admin');
  const id = String(data.id || '').trim();
  if (!id) throw new Error('ID ujian tidak valid.');

  const sh = getSheet_(SHEET_EXAM, ['id', 'school', 'kelas', 'name', 'link', 'max', 'duration', 'status']);
  const rows = sh.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]).trim() === id) {
      if (!user.wildcard && String(rows[i][1]).trim() !== user.school) throw new Error('Tidak punya izin.');
      sh.deleteRow(i + 1);
      break;
    }
  }
  return { ok: true, exams: listExamsForUser_(user, '') };
}

/* ==================== SESI UJIAN SISWA ==================== */

function findExam_(examId) {
  const sh = getSheet_(SHEET_EXAM, ['id', 'school', 'kelas', 'name', 'link', 'max', 'duration', 'status']);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === examId) {
      return {
        id: String(rows[i][0]).trim(),
        school: String(rows[i][1]).trim(),
        kelas: String(rows[i][2] || 'Semua').trim(),
        name: String(rows[i][3]).trim(),
        link: String(rows[i][4]).trim(),
        max: Number(rows[i][5]) || 3,
        duration: Number(rows[i][6]) || 90,
        status: String(rows[i][7] || 'Aktif').trim()
      };
    }
  }
  return null;
}

function startExam(data) {
  const user = auth_(data.token, 'siswa');
  const exam = findExam_(String(data.examId || '').trim());
  if (!exam || exam.status !== 'Aktif') throw new Error('Ujian tidak ditemukan atau tidak aktif.');

  const sh = getSheet_(SHEET_SESI, SESI_HEADERS);
  const rows = sh.getDataRange().getValues();
  const now = Date.now();

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (String(r[1]).trim() === exam.id && String(r[3]).trim() === user.school && String(r[4]).trim() === user.nomor) {
      // Cek jika sudah waktunya terbuka otomatis
      const unlockAt = toMs_(r[15]);
      if (String(r[7]) === 'Terkunci' && unlockAt > 0 && now >= unlockAt) {
        sh.getRange(i + 1, 8).setValue('Sedang Mengerjakan');
        sh.getRange(i + 1, 13, 1, 2).setValues([[now, 'Terbuka otomatis']]);
        sh.getRange(i + 1, 16).setValue(0);
        r[7] = 'Sedang Mengerjakan'; r[12] = now; r[13] = 'Terbuka otomatis'; r[15] = 0;
      }
      const ses = rowToSession_(r, now);
      return { ok: true, session: ses, exam: exam };
    }
  }

  const sid = 'SES-' + Utilities.getUuid().slice(0, 8);
  const end = now + exam.duration * 60 * 1000;
  const newRow = [sid, exam.id, exam.name, user.school, user.nomor, user.nama, user.kelas, 'Sedang Mengerjakan', 0, exam.max, now, end, now, '', 0, 0];
  sh.appendRow(newRow);

  return { ok: true, session: rowToSession_(newRow, now), exam: exam };
}

function rowToSession_(r, now) {
  return {
    id: String(r[0]),
    examId: String(r[1]),
    examName: String(r[2]),
    school: String(r[3]),
    nomor: String(r[4]),
    nama: String(r[5]),
    kelas: String(r[6]),
    status: String(r[7]),
    violations: Number(r[8]) || 0,
    max: Number(r[9]) || 3,
    start: toMs_(r[10]),
    end: toMs_(r[11]),
    endsAt: toMs_(r[11]),
    last: toMs_(r[12]),
    note: String(r[13] || ''),
    lockCount: Number(r[14]) || 0,
    unlockAt: toMs_(r[15]),
    serverNow: now || Date.now()
  };
}

function heartbeat(data) {
  auth_(data.token);
  const sid = String(data.sessionId || '').trim();
  const sh = getSheet_(SHEET_SESI, SESI_HEADERS);
  const rows = sh.getDataRange().getValues();
  const now = Date.now();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === sid) {
      const unlockAt = toMs_(rows[i][15]);
      // Pembukaan kunci otomatis jika waktu tunggu sudah habis
      if (String(rows[i][7]) === 'Terkunci' && unlockAt > 0 && now >= unlockAt) {
        sh.getRange(i + 1, 8).setValue('Sedang Mengerjakan');
        sh.getRange(i + 1, 13, 1, 2).setValues([[now, 'Terbuka otomatis']]);
        sh.getRange(i + 1, 16).setValue(0);
        rows[i][7] = 'Sedang Mengerjakan';
        rows[i][12] = now;
        rows[i][13] = 'Terbuka otomatis';
        rows[i][15] = 0;
      } else {
        sh.getRange(i + 1, 13).setValue(now);
        rows[i][12] = now;
      }
      const ses = rowToSession_(rows[i], now);
      const out = { ok: true, session: ses };
      if (data.wantLink && ses.status === 'Sedang Mengerjakan') {
        const ex = findExam_(ses.examId);
        if (ex) out.link = ex.link;
      }
      return out;
    }
  }
  throw new Error('Sesi tidak ditemukan.');
}

function logViolation(data) {
  auth_(data.token);
  const sid = String(data.sessionId || '').trim();
  const type = String(data.type || 'pelanggaran').trim();
  const detail = String(data.detail || '').trim();
  const now = Date.now();

  const sh = getSheet_(SHEET_SESI, SESI_HEADERS);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === sid) {
      const status = String(rows[i][7]);
      if (status !== 'Sedang Mengerjakan') return { ok: true, session: rowToSession_(rows[i], now) };
      const v = (Number(rows[i][8]) || 0) + 1;
      const max = Number(rows[i][9]) || 3;
      let newStatus = status;
      let note = String(rows[i][13] || '');
      let lockCount = Number(rows[i][14]) || 0;
      let unlockAt = toMs_(rows[i][15]);

      if (v >= max) {
        lockCount += 1;
        const waitMin = calcLockMinutes_(lockCount);
        unlockAt = now + waitMin * 60 * 1000;
        newStatus = 'Terkunci';
        note = `Terkunci ke-${lockCount} — terbuka otomatis dalam ${waitMin} menit`;
      }

      sh.getRange(i + 1, 8, 1, 2).setValues([[newStatus, v]]);
      sh.getRange(i + 1, 13, 1, 4).setValues([[now, note, lockCount, unlockAt]]);
      rows[i][7] = newStatus; rows[i][8] = v; rows[i][12] = now; rows[i][13] = note;
      rows[i][14] = lockCount; rows[i][15] = unlockAt;

      const lSh = getSheet_(SHEET_LOG, ['id', 'sessionId', 'time', 'school', 'nomor', 'nama', 'type', 'detail', 'n']);
      lSh.appendRow(['LOG-' + Utilities.getUuid().slice(0, 8), sid, now, rows[i][3], rows[i][4], rows[i][5], type, detail, v]);

      return { ok: true, session: rowToSession_(rows[i], now) };
    }
  }
  throw new Error('Sesi tidak ditemukan.');
}

function finishExam(data) {
  auth_(data.token);
  const sid = String(data.sessionId || '').trim();
  const reason = String(data.reason || 'student').trim();
  const now = Date.now();

  const sh = getSheet_(SHEET_SESI, SESI_HEADERS);
  const rows = sh.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === sid) {
      const note = reason === 'timeout' ? 'Selesai otomatis (waktu habis)' : 'Selesai oleh siswa';
      sh.getRange(i + 1, 8).setValue('Selesai');
      sh.getRange(i + 1, 13, 1, 2).setValues([[now, note]]);
      sh.getRange(i + 1, 16).setValue(0);
      return { ok: true };
    }
  }
  throw new Error('Sesi tidak ditemukan.');
}

/* ==================== MONITORING & LOG ADMIN ==================== */

function getMonitor(data) {
  const user = auth_(data.token, 'admin');
  const examId = String(data.examId || '').trim();
  const sh = getSheet_(SHEET_SESI, SESI_HEADERS);
  const rows = sh.getDataRange().getValues();
  const now = Date.now();
  const sessions = [];

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!String(r[0] || '').trim()) continue;
    if (!user.wildcard && String(r[3]).trim() !== user.school) continue;
    if (examId && String(r[1]).trim() !== examId) continue;

    // Auto-unlock saat admin memonitor
    const unlockAt = toMs_(r[15]);
    if (String(r[7]) === 'Terkunci' && unlockAt > 0 && now >= unlockAt) {
      sh.getRange(i + 1, 8).setValue('Sedang Mengerjakan');
      sh.getRange(i + 1, 14).setValue('Terbuka otomatis');
      sh.getRange(i + 1, 16).setValue(0);
      r[7] = 'Sedang Mengerjakan';
      r[13] = 'Terbuka otomatis';
      r[15] = 0;
    }

    const ses = rowToSession_(r, now);
    ses.online = (now - ses.last) < 60000;
    sessions.push(ses);
  }
  return { ok: true, sessions: sessions.reverse(), serverNow: now };
}

function resetSession(data) {
  const user = auth_(data.token, 'admin');
  const op = String(data.op || '').trim();
  const extraMin = Math.max(0, Number(data.extraMinutes) || 0);
  const resetViol = Boolean(data.resetViolations);
  const now = Date.now();

  const sh = getSheet_(SHEET_SESI, SESI_HEADERS);
  const rows = sh.getDataRange().getValues();

  if (op === 'unlockAll') {
    const examId = String(data.examId || '').trim();
    let unlocked = 0, skipped = 0;
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i];
      if (!user.wildcard && String(r[3]).trim() !== user.school) continue;
      if (examId && String(r[1]).trim() !== examId) continue;
      if (String(r[7]) !== 'Terkunci') { skipped++; continue; }
      const newEnd = Math.max(toMs_(r[11]), now) + extraMin * 60 * 1000;
      const newViol = resetViol ? 0 : (Number(r[8]) || 0);
      sh.getRange(i + 1, 8, 1, 2).setValues([['Sedang Mengerjakan', newViol]]);
      sh.getRange(i + 1, 12, 1, 3).setValues([[newEnd, now, 'Dibuka oleh admin']]);
      sh.getRange(i + 1, 16).setValue(0);
      unlocked++;
    }
    return { ok: true, unlocked: unlocked, skipped: skipped };
  }

  const sid = String(data.sessionId || '').trim();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() !== sid) continue;
    if (!user.wildcard && String(rows[i][3]).trim() !== user.school) throw new Error('Tidak punya izin.');

    if (op === 'unlock') {
      const newEnd = Math.max(toMs_(rows[i][11]), now) + extraMin * 60 * 1000;
      const newViol = resetViol ? 0 : (Number(rows[i][8]) || 0);
      sh.getRange(i + 1, 8, 1, 2).setValues([['Sedang Mengerjakan', newViol]]);
      sh.getRange(i + 1, 12, 1, 3).setValues([[newEnd, now, 'Dibuka oleh admin']]);
      sh.getRange(i + 1, 16).setValue(0);
    } else if (op === 'lock') {
      const lockCount = (Number(rows[i][14]) || 0) + 1;
      const waitMin = calcLockMinutes_(lockCount);
      const unlockAt = now + waitMin * 60 * 1000;
      sh.getRange(i + 1, 8).setValue('Terkunci');
      sh.getRange(i + 1, 14, 1, 3).setValues([[`Dikunci manual ke-${lockCount} (${waitMin} menit)`, lockCount, unlockAt]]);
    } else if (op === 'finish') {
      sh.getRange(i + 1, 8).setValue('Selesai');
      sh.getRange(i + 1, 14).setValue('Diselesaikan oleh admin');
      sh.getRange(i + 1, 16).setValue(0);
    }
    return { ok: true };
  }
  throw new Error('Sesi tidak ditemukan.');
}

function getLogs(data) {
  const user = auth_(data.token, 'admin');
  const sid = String(data.sessionId || '').trim();
  const sh = getSheet_(SHEET_LOG, ['id', 'sessionId', 'time', 'school', 'nomor', 'nama', 'type', 'detail', 'n']);
  const rows = sh.getDataRange().getValues();
  const logs = [];

  for (let i = 1; i < rows.length; i++) {
    const r = rows[i];
    if (!String(r[0] || '').trim()) continue;
    if (!user.wildcard && String(r[3]).trim() !== user.school) continue;
    if (sid && String(r[1]).trim() !== sid) continue;
    logs.push({
      id: String(r[0]),
      sessionId: String(r[1]),
      time: toMs_(r[2]),
      school: String(r[3]),
      nomor: String(r[4]),
      nama: String(r[5]),
      type: String(r[6]),
      detail: String(r[7]),
      n: Number(r[8]) || 0
    });
  }
  return { ok: true, logs: logs.reverse() };
}

/* ==================== HAPUS PERMANEN MONITORING & LOG ==================== */

function deleteSession(data) {
  const user = auth_(data.token, 'admin');
  const sid = String(data.sessionId || '').trim();
  if (!sid) throw new Error('ID sesi tidak valid.');

  const sh = getSheet_(SHEET_SESI, SESI_HEADERS);
  const rows = sh.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]).trim() === sid) {
      if (!user.wildcard && String(rows[i][3]).trim() !== user.school) throw new Error('Tidak punya izin.');
      sh.deleteRow(i + 1);
      return { ok: true, deleted: 1 };
    }
  }
  return { ok: true, deleted: 0 };
}

function deleteAllSessions(data) {
  const user = auth_(data.token, 'admin');
  const examId = String(data.examId || '').trim();

  const sh = getSheet_(SHEET_SESI, SESI_HEADERS);
  const rows = sh.getDataRange().getValues();
  let deleted = 0;

  if (!examId && user.wildcard) {
    if (rows.length > 1) {
      deleted = rows.length - 1;
      sh.deleteRows(2, deleted);
    }
    return { ok: true, deleted: deleted };
  }

  for (let i = rows.length - 1; i >= 1; i--) {
    if (!user.wildcard && String(rows[i][3]).trim() !== user.school) continue;
    if (examId && String(rows[i][1]).trim() !== examId) continue;
    sh.deleteRow(i + 1);
    deleted++;
  }
  return { ok: true, deleted: deleted };
}

function deleteLog(data) {
  const user  = auth_(data.token, 'admin');
  const logId = String(data.logId || '').trim();
  const sid   = String(data.sessionId || '').trim();
  const time  = data.time ? Number(data.time) : 0;
  const type  = String(data.type || '').trim();

  const sh = getSheet_(SHEET_LOG, ['id', 'sessionId', 'time', 'school', 'nomor', 'nama', 'type', 'detail', 'n']);
  const rows = sh.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (!user.wildcard && String(rows[i][3]).trim() !== user.school) continue;
    const rId   = String(rows[i][0] || '').trim();
    const rSid  = String(rows[i][1] || '').trim();
    const rTime = toMs_(rows[i][2]);
    const rType = String(rows[i][6] || '').trim();

    if ((logId && rId === logId) || (sid && rSid === sid && (!time || rTime === time) && (!type || rType === type))) {
      sh.deleteRow(i + 1);
      return { ok: true, deleted: 1 };
    }
  }
  return { ok: true, deleted: 0 };
}

function deleteAllLogs(data) {
  const user = auth_(data.token, 'admin');
  const sid  = String(data.sessionId || '').trim();

  const sh = getSheet_(SHEET_LOG, ['id', 'sessionId', 'time', 'school', 'nomor', 'nama', 'type', 'detail', 'n']);
  const rows = sh.getDataRange().getValues();
  let deleted = 0;

  if (!sid && user.wildcard) {
    if (rows.length > 1) {
      deleted = rows.length - 1;
      sh.deleteRows(2, deleted);
    }
    return { ok: true, deleted: deleted };
  }

  for (let i = rows.length - 1; i >= 1; i--) {
    if (!user.wildcard && String(rows[i][3]).trim() !== user.school) continue;
    if (sid && String(rows[i][1]).trim() !== sid) continue;
    sh.deleteRow(i + 1);
    deleted++;
  }
  return { ok: true, deleted: deleted };
}