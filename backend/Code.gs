// ==========================================
// FUNGSI SETUP OTORISASI GOOGLE DRIVE (PANCINGAN IZIN)
// ==========================================
function setupPermissions() {
  DriveApp.getRootFolder();
  DriveApp.createFile("dummy", "dummy"); // Memancing izin penuh untuk membuat file di Drive
  SpreadsheetApp.getActiveSpreadsheet();
  GmailApp.getInboxUnreadCount();
  DocumentApp.create("dummy"); // Memancing izin untuk Document API
  ScriptApp.getProjectTriggers(); // Memancing izin untuk fitur Auto-Delete (Penghancuran Otomatis)
}

// ==========================================
// FUNGSI UTAMA & KONFIGURASI TAMPILAN
// ==========================================
function doGet() {
  return HtmlService.createHtmlOutputFromFile('public/index')
    .setTitle('Komite Keperawatan')
    .setFaviconUrl('https://komperrsudsubang.web.app/favicon.png')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// ==========================================
// FUNGSI HELPER REAL-TIME STATUS BACKEND
// ==========================================
function calculateRealtimeStatusServer(masaBerlaku, originalStatus) {
  if (!masaBerlaku || masaBerlaku === "-" || String(masaBerlaku).trim() === "") return originalStatus || "-";
  if (String(masaBerlaku).trim() === "Seumur Hidup") return "Aktif";
  
  var d = new Date(masaBerlaku);
  if (isNaN(d.getTime())) return originalStatus || "-";
  
  var today = new Date();
  d.setHours(0,0,0,0);
  today.setHours(0,0,0,0);
  
  if (d >= today) {
    return "Aktif";
  } else {
    return "Habis Masa Berlaku";
  }
}

function calculateKredensialStatusServer(tanggalKredensial) {
  if (!tanggalKredensial || tanggalKredensial === "-" || String(tanggalKredensial).trim() === "") return "-";
  
  var d = new Date(tanggalKredensial);
  if (isNaN(d.getTime())) return "-";
  
  d.setFullYear(d.getFullYear() + 5); // Kredensial berlaku 5 tahun
  var today = new Date();
  
  d.setHours(0,0,0,0);
  today.setHours(0,0,0,0);
  
  if (today >= d) {
    return "Habis Masa Berlaku";
  } else {
    return "Aktif";
  }
}

// ==========================================
// FUNGSI HELPER OTORISASI & ROLE BACKEND (FASE 3)
// ==========================================
function _getUserRole(nip) {
  if (!nip) return "USER";
  try {
    const ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
    const sheet = ss.getSheetByName("DATA KOMPER");
    if (!sheet) return "USER";
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return "USER";
    const headers = data[0].map(function(h) { return String(h).trim().toUpperCase(); });
    const idxNip = headers.indexOf("NIP");
    const idxRole = headers.indexOf("ROLE");
    if (idxNip === -1 || idxRole === -1) return "USER";
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][idxNip]).trim() === String(nip).trim()) {
        return String(data[i][idxRole] || "").trim().toUpperCase();
      }
    }
    return "USER";
  } catch(e) {
    return "USER";
  }
}

function _isAdminOrSuperAdmin(nip) {
  const role = _getUserRole(nip);
  return role === "ADMIN" || role === "SUPER ADMIN";
}

function _isSuperAdmin(nip) {
  const role = _getUserRole(nip);
  return role === "SUPER ADMIN";
}

function _canEditNip(targetNip, actorNip) {
  if (!targetNip) return false;
  if (!actorNip) return false;
  if (String(targetNip).trim() === String(actorNip).trim()) return true;
  return _isAdminOrSuperAdmin(actorNip);
}

// ==========================================
// FUNGSI LOGIN & LUPA PASSWORD
// ==========================================
function prosesLogin(nip, password, options) {
  try {
    const isReadOnly = Boolean(options && options.readOnly);
    const sheet = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA").getSheetByName("DATA KOMPER");
    if(!sheet) return { success: false, message: "Sheet DATA KOMPER tidak ditemukan." };
    
    const data = sheet.getDataRange().getValues();
    const headersRaw = data[0];
    const headers = headersRaw.map(function(h) { return String(h).trim().toUpperCase(); });
    
    const nipIdx = headers.indexOf("NIP");
    const passIdx = headers.indexOf("PASSWORD");
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][nipIdx]).trim() === String(nip).trim() && String(data[i][passIdx]) === String(password)) {
        let userObj = {};
        for (let j = 0; j < headers.length; j++) {
          let val = data[i][j];
          if (val instanceof Date) {
            val = val.toString();
          }
          userObj[headers[j]] = val !== undefined ? val : "";
        }
      
      let calculatedKredensialStatus = calculateKredensialStatusServer(userObj["TANGGAL KREDENSIAL"]);
      if (calculatedKredensialStatus !== "-" && calculatedKredensialStatus !== userObj["STATUS KREDENSIAL"]) {
          userObj["STATUS KREDENSIAL"] = calculatedKredensialStatus;
          let statusKredIdx = headers.indexOf("STATUS KREDENSIAL");
          if (statusKredIdx !== -1 && !isReadOnly) {
              sheet.getRange(i + 1, statusKredIdx + 1).setValue(calculatedKredensialStatus);
          }
      }
      
      let calculatedStrStatus = calculateRealtimeStatusServer(userObj["MASA BERLAKU STR AKTIF"], userObj["STATUS STR"]);
      if (calculatedStrStatus !== "-" && calculatedStrStatus !== userObj["STATUS STR"]) {
          userObj["STATUS STR"] = calculatedStrStatus;
          let statusStrIdx = headers.indexOf("STATUS STR");
          if (statusStrIdx !== -1 && !isReadOnly) {
              sheet.getRange(i + 1, statusStrIdx + 1).setValue(calculatedStrStatus);
          }
      }
      
      let calculatedSippStatus = calculateRealtimeStatusServer(userObj["MASA BERLAKU SIPP SIPB AKTIF"], userObj["STATUS SIPP SIPB"]);
      if (calculatedSippStatus !== "-" && calculatedSippStatus !== userObj["STATUS SIPP SIPB"]) {
          userObj["STATUS SIPP SIPB"] = calculatedSippStatus;
          let statusSippIdx = headers.indexOf("STATUS SIPP SIPB");
          if (statusSippIdx !== -1 && !isReadOnly) {
              sheet.getRange(i + 1, statusSippIdx + 1).setValue(calculatedSippStatus);
          }
      }
      
      let calculatedBtclsStatus = calculateRealtimeStatusServer(userObj["MASA BERLAKU BTCLS"], userObj["STATUS BTCLS"]);
      if (calculatedBtclsStatus !== "-" && calculatedBtclsStatus !== userObj["STATUS BTCLS"]) {
          userObj["STATUS BTCLS"] = calculatedBtclsStatus;
          let statusBtclsIdx = headers.indexOf("STATUS BTCLS");
          if (statusBtclsIdx !== -1 && !isReadOnly) {
              sheet.getRange(i + 1, statusBtclsIdx + 1).setValue(calculatedBtclsStatus);
          }
      }
      
        let calculatedMuStatus = calculateRealtimeStatusServer(userObj["MASA BERLAKU PELATIHAN MIDWIFE UPDATE"], userObj["STATUS PELATIHAN MU"]);
        if (calculatedMuStatus !== "-" && calculatedMuStatus !== userObj["STATUS PELATIHAN MU"]) {
            userObj["STATUS PELATIHAN MU"] = calculatedMuStatus;
            let statusMuIdx = headers.indexOf("STATUS PELATIHAN MU");
            if (statusMuIdx !== -1 && !isReadOnly) {
                sheet.getRange(i + 1, statusMuIdx + 1).setValue(calculatedMuStatus);
            }
        }
        
        // Ambil otorisasi menu
        let userAccess = getUserAccess(userObj["NIP"]);
        
        return {
          success: true,
          data: {
          nip: userObj["NIP"],
          password: userObj["PASSWORD"],
          nama: userObj["NAMA"],
          role: userObj["ROLE"],
          foto: userObj["FOTO"],
          ktp: userObj["NOMOR KTP"],
          tempat_lahir: userObj["TEMPAT LAHIR"],
          tanggal_lahir: userObj["TANGGAL LAHIR"],
          jk: userObj["JENIS KELAMIN"],
          agama: userObj["AGAMA"],
          alamat: userObj["ALAMAT"],
          rt: userObj["RT"],
          rw: userObj["RW"],
          provinsi: userObj["PROVINSI"],
          kabupaten: userObj["KABUPATEN"],
          kecamatan: userObj["KECAMATAN"],
          kelurahan: userObj["KELURAHAN"],
          hp: userObj["NOMOR HANDPHONE"],
          email: userObj["ALAMAT EMAIL"],
          npwp: (function(val) {
            if (!val) return "";
            var s = String(val).trim();
            return s.indexOf("'") === 0 ? s.substring(1) : s;
          })(userObj["NOMOR NPWP"]),
          link_ktp: userObj["LINK KTP"],
          
          status_kepegawaian: userObj["STATUS KEPEGAWAIAN"],
          nomor_karpeg: userObj["NOMOR KARPEG"],
          golongan_terakhir: userObj["GOLONGAN TERAKHIR"],
          tmt_golongan_terakhir: userObj["TMT GOLONGAN TERAKHIR"],
          masa_kerja_sesuai_sk: userObj["MASA KERJA SESUAI SK"],
          gaji_pokok: userObj["GAJI POKOK"],
          link_sk_terakhir: userObj["LINK SK TERAKHIR"],
          jabatan_fungsional: userObj["JABATAN FUNGSIONAL"],
          tmt_jabatan_fungsional: userObj["TMT JABATAN FUNGSIONAL"],
          link_jabatan_fungsional: userObj["LINK JABATAN FUNGSIONAL"],
          sk_kgb: userObj["SK KGB"],
          tmt_sk_kgb: userObj["TMT SK KGB"],
          gaji_pokok_kgb: userObj["GAJI POKOK KGB"],
          link_sk_kgb: userObj["LINK SK KGB"],
          
          ruangan_unit: userObj["RUANGAN UNIT"],
          kelompok: userObj["KELOMPOK"],
          jabatan: userObj["JABATAN"],
          jenjang_karir: userObj["JENJANG KARIR"],
          tanggal_kredensial: userObj["TANGGAL KREDENSIAL"],
          link_sertifikat_jenjang_karir: userObj["LINK SERTIFIKAT JENJANG KARIR"],
          link_spk_rkk: userObj["LINK SPK & RKK"],
          status_kredensial: userObj["STATUS KREDENSIAL"],
          
          institusi_pendidikan_terakhir: userObj["INSTITUSI PENDIDIKAN TERAKHIR"],
          jurusan: userObj["JURUSAN"],
          tahun_lulus_pendidikan_terakhir: userObj["TAHUN LULUS PENDIDIKAN TERAKHIR"],
          jenjang_pendidikan_terakhir: userObj["JENJANG PENDIDIKAN TERAKHIR"],
          link_ijazah: userObj["LINK IJAZAH"],
          
          nomor_str_aktif: userObj["NOMOR STR AKTIF"],
          tanggal_terbit_str_aktif: userObj["TANGGAL TERBIT STR AKTIF"],
          masa_berlaku_str_aktif: userObj["MASA BERLAKU STR AKTIF"],
          link_str: userObj["LINK STR"],
          status_str: calculateRealtimeStatusServer(userObj["MASA BERLAKU STR AKTIF"], userObj["STATUS STR"]),
          
          nomor_sipp_sipb_aktif: userObj["NOMOR SIPP SIPB AKTIF"],
          tanggal_terbit_sipp_sipb_aktif: userObj["TANGGAL TERBIT SIPP SIPB AKTIF"],
          masa_berlaku_sipp_sipb_aktif: userObj["MASA BERLAKU SIPP SIPB AKTIF"],
          link_sipp_sipb: userObj["LINK SIPP SIPB"],
          status_sipp_sipb: calculateRealtimeStatusServer(userObj["MASA BERLAKU SIPP SIPB AKTIF"], userObj["STATUS SIPP SIPB"]),
          
          nomor_btcls: userObj["NOMOR BTCLS"],
          tanggal_terbit_btcls: userObj["TANGGAL TERBIT BTCLS"],
          masa_berlaku_btcls: userObj["MASA BERLAKU BTCLS"],
          link_btcls: userObj["LINK BTCLS"],
          status_btcls: calculateRealtimeStatusServer(userObj["MASA BERLAKU BTCLS"], userObj["STATUS BTCLS"]),
          
          nomor_pelatihan_kamar_operasi: userObj["NOMOR PELATIHAN KAMAR OPERASI"],
          tanggal_terbit_pelatihan_kamar_operasi: userObj["TANGGAL TERBIT PELATIHAN KAMAR OPERASI"],
          masa_berlaku_pelatihan_kamar_operasi: userObj["MASA BERLAKU PELATIHAN KAMAR OPERASI"],
          link_pelatihan_kamar_operasi: userObj["LINK PELATIHAN KAMAR OPERASI"],
          status_pelatihan_kamar_operasi: calculateRealtimeStatusServer(userObj["MASA BERLAKU PELATIHAN KAMAR OPERASI"], userObj["STATUS PELATIHAN KAMAR OPERASI"]),
          
          nomor_pelatihan_intensif: userObj["NOMOR PELATIHAN INTENSIF"],
          tanggal_terbit_pelatihan_intensif: userObj["TANGGAL TERBIT PELATIHAN INTENSIF"],
          masa_berlaku_pelatihan_intensif: userObj["MASA BERLAKU PELATIHAN INTENSIF"],
          link_pelatihan_intensif: userObj["LINK PELATIHAN INTENSIF"],
          status_pelatihan_intensif: calculateRealtimeStatusServer(userObj["MASA BERLAKU PELATIHAN INTENSIF"], userObj["STATUS PELATIHAN INTENSIF"]),
          
          nomor_pelatihan_hd: userObj["NOMOR PELATIHAN HD"],
          tanggal_terbit_pelatihan_hd: userObj["TANGGAL TERBIT PELATIHAN HD"],
          masa_berlaku_pelatihan_hd: userObj["MASA BERLAKU PELATIHAN HD"],
          link_pelatihan_hd: userObj["LINK PELATIHAN HD"],
          status_pelatihan_hd: calculateRealtimeStatusServer(userObj["MASA BERLAKU PELATIHAN HD"], userObj["STATUS PELATIHAN HD"]),
          
          nomor_pelatihan_midwife_update: userObj["NOMOR PELATIHAN MIDWIFE UPDATE"],
          tanggal_terbit_pelatihan_midwife_update: userObj["TANGGAL TERBIT PELATIHAN MIDWIFE UPDATE"],
          masa_berlaku_pelatihan_midwife_update: userObj["MASA BERLAKU PELATIHAN MIDWIFE UPDATE"],
          link_pelatihan_mu: userObj["LINK PELATIHAN MU"],
            status_pelatihan_mu: calculateRealtimeStatusServer(userObj["MASA BERLAKU PELATIHAN MIDWIFE UPDATE"], userObj["STATUS PELATIHAN MU"]),
            
            verifikasi: userObj["VERIFIKASI"],
            menu_akses: userAccess.menus
          }
        };
    }
  }
  return { success: false, message: "NIP atau Password salah." };
  } catch (e) {
    return { success: false, message: "Sistem sibuk atau gagal memuat data: " + e.message };
  }
}

function _maskEmailAddress(email) {
  const clean = String(email || "").trim().toLowerCase();
  const parts = clean.split("@");
  if (parts.length !== 2) return clean;
  const local = parts[0];
  const domain = parts[1];
  if (local.length <= 2) {
    return local.charAt(0) + "***@" + domain;
  }
  return local.substring(0, 2) + "***" + local.charAt(local.length - 1) + "@" + domain;
}

function _escapeEmailHtml(str) {
  return String(str || "")
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/'/g, "&#39;");
}

function prosesLupaPassword(nip, inputEmail) {
  let lock = null;
  try {
    const cleanNip = String(nip || "").trim();
    if (!cleanNip) {
      return { success: false, code: "NIP_REQUIRED", message: "NIP tidak boleh kosong." };
    }

    const sheet = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA").getSheetByName("DATA KOMPER");
    if (!sheet) {
      return { success: false, code: "SYSTEM_ERROR", message: "Sistem belum siap. Sheet tidak ditemukan." };
    }

    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) {
      return { success: false, code: "NIP_NOT_FOUND", message: "NIP tidak ditemukan dalam sistem." };
    }

    const headersRaw = data[0];
    const headers = headersRaw.map(function(h) { return String(h).trim().toUpperCase(); });

    const nipIdx = headers.indexOf("NIP");
    const emailIdx = headers.indexOf("ALAMAT EMAIL");
    const passIdx = headers.indexOf("PASSWORD");
    const namaIdx = headers.indexOf("NAMA");

    if (nipIdx === -1 || emailIdx === -1 || passIdx === -1) {
      return { success: false, code: "SYSTEM_ERROR", message: "Kolom NIP, ALAMAT EMAIL, atau PASSWORD tidak ditemukan di database." };
    }

    const emptyEmailPlaceholders = [
      "", "-", "--", "---", "kosong", "belum diisi", "belum ada",
      "tidak ada", "n/a", "na", "null", "undefined"
    ];
    const emailRegex = /^[^\s@]+@[^\s@]+\.[^\s@]+$/;

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][nipIdx]).trim() === cleanNip) {
        const nama = namaIdx !== -1 ? String(data[i][namaIdx] || "").trim() : "";
        const emailRaw = String(data[i][emailIdx] || "").trim();
        const emailRawLower = emailRaw.toLowerCase();

        // 1. Cek terlebih dahulu apakah pengguna sudah mendaftarkan alamat email di sistem
        if (emptyEmailPlaceholders.indexOf(emailRawLower) !== -1) {
          return {
            success: false,
            code: "EMAIL_NOT_REGISTERED",
            nip: cleanNip,
            nama: nama,
            message: "Akun dengan NIP " + cleanNip + " belum mendaftarkan alamat email di sistem. Silakan hubungi Admin Komite Keperawatan untuk bantuan reset password dan pendaftaran alamat email Anda."
          };
        }

        // Ekstrak seluruh kandidat email valid dari kolom ALAMAT EMAIL
        const emailCandidates = emailRawLower.split(/[,\s;]+/).map(function(item) {
          return item.trim();
        }).filter(function(item) {
          return item && emptyEmailPlaceholders.indexOf(item) === -1;
        });

        const validEmails = emailCandidates.filter(function(item) {
          return emailRegex.test(item);
        });

        if (validEmails.length === 0) {
          return {
            success: false,
            code: "EMAIL_INVALID",
            nip: cleanNip,
            nama: nama,
            message: "Alamat email yang tercatat pada akun Anda tidak valid. Silakan hubungi Admin Komite Keperawatan untuk memperbarui alamat email Anda."
          };
        }

        const primaryEmail = validEmails[0];
        const maskedPrimary = _maskEmailAddress(primaryEmail);
        const cleanInputEmail = String(inputEmail || "").trim().toLowerCase();

        // 2. Pastikan pengguna memasukkan alamat email terdaftar untuk verifikasi
        if (!cleanInputEmail) {
          return {
            success: false,
            code: "EMAIL_REQUIRED",
            emailMasked: maskedPrimary,
            message: "Akun Anda memiliki email terdaftar (" + maskedPrimary + "). Silakan masukkan alamat email terdaftar Anda untuk verifikasi pengiriman password baru."
          };
        }

        const matchedIdx = validEmails.indexOf(cleanInputEmail);
        if (matchedIdx === -1) {
          return {
            success: false,
            code: "EMAIL_MISMATCH",
            emailMasked: maskedPrimary,
            message: "Alamat email yang Anda masukkan tidak cocok dengan email yang terdaftar di sistem (" + maskedPrimary + "). Pastikan penulisan email benar atau hubungi Admin Komite Keperawatan."
          };
        }

        const targetEmail = validEmails[matchedIdx];
        const maskedTarget = _maskEmailAddress(targetEmail);
        const newPassword = String(Math.floor(100000 + Math.random() * 900000));

        const displayName = nama || "Pegawai";
        const subject = "Pemulihan Password - Komite Keperawatan RSUD Subang";
        const body = "Halo " + displayName + ",\n\n" +
          "Kami menerima permintaan pemulihan password untuk akun Anda pada aplikasi Komite Keperawatan RSUD Subang.\n\n" +
          "NIP: " + cleanNip + "\n" +
          "Password Baru: " + newPassword + "\n\n" +
          "Silakan gunakan password baru tersebut untuk masuk ke aplikasi, kemudian segera ubah password Anda di menu Profil > Biodata demi keamanan akun.\n\n" +
          "Terima Kasih,\nAdmin Komite Keperawatan RSUD Subang";

        const htmlBody = '<div style="font-family:Arial,Helvetica,sans-serif;color:#1f2937;line-height:1.6;max-width:520px;margin:0 auto;padding:20px;border:1px solid #e5e7eb;border-radius:12px;">' +
          '<h2 style="margin:0 0 12px;color:#0f766e;font-size:18px;">Pemulihan Password</h2>' +
          '<p style="margin:0 0 12px;">Halo <strong>' + _escapeEmailHtml(displayName) + '</strong>,</p>' +
          '<p style="margin:0 0 16px;">Berikut adalah password baru Anda untuk masuk ke aplikasi <strong>Komite Keperawatan RSUD Subang</strong>:</p>' +
          '<div style="background:#f0fdfa;border:1px solid #99f6e4;border-radius:8px;padding:14px;text-align:center;margin:0 0 16px;">' +
            '<div style="font-size:12px;color:#0f766e;text-transform:uppercase;letter-spacing:1px;margin-bottom:4px;">Password Baru</div>' +
            '<div style="font-size:24px;font-weight:bold;letter-spacing:4px;color:#115e59;">' + newPassword + '</div>' +
          '</div>' +
          '<p style="margin:0 0 12px;font-size:13px;color:#4b5563;">NIP: <strong>' + _escapeEmailHtml(cleanNip) + '</strong></p>' +
          '<p style="margin:0 0 16px;font-size:13px;color:#4b5563;">Harap simpan password ini dengan baik dan segera ubah password Anda melalui menu <strong>Profil &gt; Biodata</strong> setelah berhasil masuk.</p>' +
          '<p style="margin:0;font-size:12px;color:#6b7280;">Terima Kasih,<br><strong>Admin Komite Keperawatan RSUD Subang</strong></p>' +
          '</div>';

        // 3. Kirim email terlebih dahulu; jika gagal, password di database tidak diubah
        let emailSent = false;
        const sendErrors = [];
        try {
          GmailApp.sendEmail(targetEmail, subject, body, {
            name: "Komite Keperawatan RSUD Subang",
            htmlBody: htmlBody
          });
          emailSent = true;
        } catch (eGmail) {
          sendErrors.push("GmailApp: " + eGmail.message);
          try {
            MailApp.sendEmail({
              to: targetEmail,
              subject: subject,
              body: body,
              htmlBody: htmlBody,
              name: "Komite Keperawatan RSUD Subang"
            });
            emailSent = true;
          } catch (eMail) {
            sendErrors.push("MailApp: " + eMail.message);
          }
        }

        if (!emailSent) {
          const combinedErr = sendErrors.join(" | ");
          const lowerErr = combinedErr.toLowerCase();
          if (lowerErr.indexOf("limit") !== -1 || lowerErr.indexOf("quota") !== -1 || lowerErr.indexOf("exceeded") !== -1) {
            return {
              success: false,
              code: "SEND_FAILED",
              message: "Batas pengiriman email harian server sedang penuh. Silakan coba beberapa saat lagi atau hubungi Admin Komite Keperawatan."
            };
          }
          return {
            success: false,
            code: "SEND_FAILED",
            message: "Gagal mengirim password baru ke email terdaftar (" + maskedTarget + "). Silakan coba lagi atau hubungi Admin Komite Keperawatan. Detail: " + combinedErr
          };
        }

        // 4. Simpan password baru ke spreadsheet hanya setelah email berhasil dikirim
        lock = LockService.getScriptLock();
        lock.tryLock(15000);
        const passCell = sheet.getRange(i + 1, passIdx + 1);
        passCell.setNumberFormat("@");
        passCell.setValue(newPassword);
        SpreadsheetApp.flush();

        return {
          success: true,
          code: "SENT",
          emailMasked: maskedTarget,
          message: "Password baru telah berhasil dikirim ke email terdaftar (" + maskedTarget + "). Silakan periksa kotak masuk (Inbox) atau folder Spam Anda."
        };
      }
    }

    return {
      success: false,
      code: "NIP_NOT_FOUND",
      message: "NIP tidak ditemukan dalam sistem. Pastikan NIP yang Anda masukkan sudah benar."
    };
  } catch (e) {
    return {
      success: false,
      code: "SYSTEM_ERROR",
      message: "Terjadi kesalahan saat memproses permintaan lupa password: " + e.message
    };
  } finally {
    if (lock) {
      try { lock.releaseLock(); } catch (lErr) {}
    }
  }
}

// ==========================================
// FUNGSI PENGAMBILAN REFERENSI (DROPDOWN/SLIDESHOW)
// ==========================================
function getSlideshowImages() {
  const images = [];
  
  // 1. Ambil dari Google Drive Folder
  try {
    const folderId = '1J3R4trtlJ9QaabMWYLC-c12ieYVEeUTX';
    const folder = DriveApp.getFolderById(folderId);
    const files = folder.getFiles();
    
    while (files.hasNext()) {
      const file = files.next();
      const mimeType = file.getMimeType();
      if (mimeType.indexOf('image/') !== -1) {
        images.push(file.getUrl());
      }
    }
  } catch(e) {
  }
  
  // 2. Ambil dari Sheet SLIDESHOW
  try {
    const ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
    const sheet = ss.getSheetByName("SLIDESHOW");
    if (sheet) {
      const data = sheet.getDataRange().getValues();
      for (let i = 1; i < data.length; i++) {
        if (data[i][1]) { // Kolom URL
          images.push(data[i][1]);
        }
      }
    }
  } catch(e) {
  }
  
  return images;
}

function getDropdownAlamat(jenis, parentName) {
  const cache = CacheService.getScriptCache();
  const safeParent = String(parentName || "").trim().toUpperCase().replace(/[^A-Z0-9]/g, "_");
  const cacheKey = "ADDR_" + jenis + "_" + safeParent;
  const cached = cache.get(cacheKey);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch(e) {}
  }

  try {
    const ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
    const sheet = ss.getSheetByName("ALAMAT");
    if (!sheet) return [];
    
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    
    const headers = data[0].map(function(h) { return String(h).trim().toUpperCase(); });
    
    const provIdx = headers.indexOf("PROVINSI");
    const kabIdx = headers.indexOf("KABUPATEN");
    const kecIdx = headers.indexOf("KECAMATAN");
    let kelIdx = headers.indexOf("KELURAHAN");
    if (kelIdx === -1) kelIdx = headers.indexOf("KELUARAHAN"); 
    
    let resultSet = {};
    let parentStr = String(parentName).trim().toUpperCase();
    
    for (let i = 1; i < data.length; i++) {
      let row = data[i];
      let valProv = provIdx !== -1 && row[provIdx] ? String(row[provIdx]).trim() : "";
      let valKab = kabIdx !== -1 && row[kabIdx] ? String(row[kabIdx]).trim() : "";
      let valKec = kecIdx !== -1 && row[kecIdx] ? String(row[kecIdx]).trim() : "";
      let valKel = kelIdx !== -1 && row[kelIdx] ? String(row[kelIdx]).trim() : "";
      
      if (jenis === 'PROVINSI') {
        if (valProv) resultSet[valProv] = true;
      } else if (jenis === 'KABUPATEN') {
        if (valProv.toUpperCase() === parentStr && valKab) resultSet[valKab] = true;
      } else if (jenis === 'KECAMATAN') {
        if (valKab.toUpperCase() === parentStr && valKec) resultSet[valKec] = true;
      } else if (jenis === 'KELURAHAN') {
        if (valKec.toUpperCase() === parentStr && valKel) resultSet[valKel] = true;
      }
    }
    
    const sortedResult = Object.keys(resultSet).sort();
    try {
      const jsonStr = JSON.stringify(sortedResult);
      if (jsonStr.length < 90000) {
        cache.put(cacheKey, jsonStr, 21600); // Cache 6 Jam
      }
    } catch(cErr) {}

    return sortedResult;
  } catch(e) {
    return [];
  }
}

function getDropdownUnit() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("UNIT_DROPDOWN");
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch(e) {}
  }

  const sheet = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA").getSheetByName("UNIT");
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  let units = [];
  for (let i = 1; i < data.length; i++) { 
    if(data[i][0]){
       units.push({
         ruangan: data[i][0] || "",
         kelompok: data[i][1] || ""
       });
    }
  }
  try {
    cache.put("UNIT_DROPDOWN", JSON.stringify(units), 21600);
  } catch(e) {}

  return units;
}

// ==========================================
// FUNGSI DROPDOWN JABATAN FUNGSIONAL
// ==========================================
function getDropdownJabfung() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("JABFUNG_DROPDOWN");
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch(e) {}
  }

  try {
    const sheet = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA").getSheetByName("JABFUNG");
    if (!sheet) return [];
    
    const data = sheet.getDataRange().getDisplayValues();
    let jabfung = [];
    
    for (let i = 1; i < data.length; i++) { 
      if(data[i][0]) {
         jabfung.push(String(data[i][0]).trim());
      }
    }
    try {
      cache.put("JABFUNG_DROPDOWN", JSON.stringify(jabfung), 21600);
    } catch(e) {}

    return jabfung;
  } catch (error) {
    return [];
  }
}

// ==========================================
// FUNGSI UPDATE DATA KE SPREADSHEET (MENU PROFIL)
// ==========================================
function ensureKomperColumns_(sheet, keys) {
  try {
    if (!sheet || !keys || !keys.length) return;
    const upperKeys = keys.map(function(k) { return String(k).trim().toUpperCase(); });
    if (upperKeys.indexOf("LINK SPK & RKK") === -1) return;

    const dataRange = sheet.getDataRange();
    if (dataRange.getNumRows() < 1) return;
    const headerRow = dataRange.getValues()[0];
    const headers = headerRow.map(function(h) { return String(h).trim().toUpperCase(); });

    if (headers.indexOf("LINK SPK & RKK") !== -1) return; // Sudah ada

    // Sisipkan tepat setelah "LINK SERTIFIKAT JENJANG KARIR" bila ada, atau di akhir
    const anchorIdx = headers.indexOf("LINK SERTIFIKAT JENJANG KARIR");
    if (anchorIdx !== -1) {
      sheet.insertColumnAfter(anchorIdx + 1); // 1-based index di Google Sheets
      SpreadsheetApp.flush();
      sheet.getRange(1, anchorIdx + 2).setValue("LINK SPK & RKK");
    } else {
      const lastCol = sheet.getLastColumn();
      sheet.insertColumnAfter(lastCol);
      SpreadsheetApp.flush();
      sheet.getRange(1, lastCol + 1).setValue("LINK SPK & RKK");
    }
    SpreadsheetApp.flush();
  } catch (err) {
    Logger.log("ensureKomperColumns_ error: " + err.message);
  }
}

function ensureColumnLinkSpkRkk() {
  const ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
  const sheet = ss.getSheetByName("DATA KOMPER");
  ensureKomperColumns_(sheet, ["LINK SPK & RKK"]);
  return { success: true, message: "Pemeriksaan kolom LINK SPK & RKK selesai." };
}

function updateDataByNip(nip, updateMap, actorNip) {
  const effectiveActor = actorNip || nip;
  if (!_canEditNip(nip, effectiveActor)) {
    return { success: false, message: "Akses ditolak: Anda tidak memiliki wewenang untuk mengubah data pegawai ini." };
  }

  const lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(15000)) {
      return { success: false, message: "Server sedang sibuk memproses antrean. Silakan coba sesaat lagi." };
    }

    const sheet = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA").getSheetByName("DATA KOMPER");
    if(!sheet) return { success: false, message: "Sheet DATA KOMPER tidak ditemukan." };
    
    // Pastikan kolom baru yang dipersyaratkan sudah tersedia di Sheet
    ensureKomperColumns_(sheet, Object.keys(updateMap || {}));

    const data = sheet.getDataRange().getValues();
    const headersRaw = data[0];
    const headers = headersRaw.map(function(h) { return String(h).trim().toUpperCase(); });
    const nipIndex = headers.indexOf("NIP");
    
    if (nipIndex === -1) return { success: false, message: "Kolom NIP tidak ditemukan di Sheet." };

    const isSA = _isSuperAdmin(effectiveActor);
    const isAdmin = _isAdminOrSuperAdmin(effectiveActor);

    // Keamanan: Cek field sensitif (ROLE hanya boleh Super Admin, VERIFIKASI hanya boleh Admin/Super Admin)
    let safeUpdateMap = {};
    for (let key in updateMap) {
      let upperKey = String(key).trim().toUpperCase();
      if (upperKey === "ROLE" && !isSA) continue;
      if (upperKey === "VERIFIKASI" && !isAdmin) continue;
      safeUpdateMap[upperKey] = updateMap[key];
    }
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][nipIndex]).trim() === String(nip).trim()) {
        let rowToUpdate = i + 1;
        let rowData = data[i].slice();
        
        for (let key in safeUpdateMap) {
          let colIndex = headers.indexOf(key);
          if (colIndex !== -1) {
            rowData[colIndex] = safeUpdateMap[key];
          }
        }
        
        // Optimasi (Fase 4): Batch write 1 baris sekaligus via setValues
        sheet.getRange(rowToUpdate, 1, 1, headers.length).setValues([rowData]);
        return { success: true, message: "Data berhasil diperbarui." };
      }
    }
    return { success: false, message: "Data NIP tidak ditemukan." };
  } catch (e) {
    return { success: false, message: "Error sistem: " + e.message };
  } finally {
    try { lock.releaseLock(); } catch(lErr) {}
  }
}

function updateBiodata(d, actorNip) {
  if (!d || !d.nip) {
    return { success: false, message: "Data tidak valid atau gagal diterima server." };
  }
  const effectiveActor = actorNip || d.actorNip || d.nip;
  
  return updateDataByNip(d.nip, {
    "PASSWORD": d.password,
    "NAMA": d.nama,
    "NOMOR KTP": d.ktp,
    "TEMPAT LAHIR": d.tempat_lahir,
    "TANGGAL LAHIR": d.tanggal_lahir,
    "JENIS KELAMIN": d.jk,
    "AGAMA": d.agama,
    "ALAMAT": d.alamat,
    "RT": d.rt,
    "RW": d.rw,
    "PROVINSI": d.provinsi_name,
    "KABUPATEN": d.kabupaten_name,
    "KECAMATAN": d.kecamatan_name,
    "KELURAHAN": d.kelurahan_name,
    "NOMOR HANDPHONE": d.hp,
    "ALAMAT EMAIL": d.email,
    "NOMOR NPWP": d.npwp ? String(d.npwp).trim() : "",
    "LINK KTP": d.link_ktp
  }, effectiveActor);
}

function updateKepegawaian(d, actorNip) {
  if (!d || !d.nip) return { success: false, message: "Data tidak valid." };
  const effectiveActor = actorNip || d.actorNip || d.nip;
  return updateDataByNip(d.nip, {
    "STATUS KEPEGAWAIAN": d.status_kepegawaian,
    "NOMOR KARPEG": d.nomor_karpeg,
    "GOLONGAN TERAKHIR": d.golongan_terakhir,
    "TMT GOLONGAN TERAKHIR": d.tmt_golongan_terakhir,
    "MASA KERJA SESUAI SK": d.masa_kerja_sesuai_sk,
    "GAJI POKOK": d.gaji_pokok,
    "LINK SK TERAKHIR": d.link_sk_terakhir,
    "JABATAN FUNGSIONAL": d.jabatan_fungsional,
    "TMT JABATAN FUNGSIONAL": d.tmt_jabatan_fungsional,
    "LINK JABATAN FUNGSIONAL": d.link_jabatan_fungsional,
    "SK KGB": d.sk_kgb,
    "TMT SK KGB": d.tmt_sk_kgb,
    "GAJI POKOK KGB": d.gaji_pokok_kgb,
    "LINK SK KGB": d.link_sk_kgb
  }, effectiveActor);
}

function updateUnitRuangan(d, actorNip) {
  if (!d || !d.nip) return { success: false, message: "Data tidak valid." };
  const effectiveActor = actorNip || d.actorNip || d.nip;
  return updateDataByNip(d.nip, {
    "RUANGAN UNIT": d.ruangan_unit,
    "KELOMPOK": d.kelompok,
    "JABATAN": d.jabatan,
    "JENJANG KARIR": d.jenjang_karir,
    "TANGGAL KREDENSIAL": d.tanggal_kredensial,
    "LINK SERTIFIKAT JENJANG KARIR": d.link_sertifikat_jenjang_karir,
    "LINK SPK & RKK": d.link_spk_rkk,
    "STATUS KREDENSIAL": d.status_kredensial
  }, effectiveActor);
}

function updatePendidikan(d, actorNip) {
  if (!d || !d.nip) return { success: false, message: "Data tidak valid." };
  const effectiveActor = actorNip || d.actorNip || d.nip;
  return updateDataByNip(d.nip, {
    "INSTITUSI PENDIDIKAN TERAKHIR": d.institusi_pendidikan_terakhir,
    "JURUSAN": d.jurusan,
    "TAHUN LULUS PENDIDIKAN TERAKHIR": d.tahun_lulus_pendidikan_terakhir,
    "JENJANG PENDIDIKAN TERAKHIR": d.jenjang_pendidikan_terakhir,
    "LINK IJAZAH": d.link_ijazah
  }, effectiveActor);
}

function updateKompetensi(d, actorNip) {
  if (!d || !d.nip) return { success: false, message: "Data tidak valid." };
  const effectiveActor = actorNip || d.actorNip || d.nip;
  return updateDataByNip(d.nip, {
    "NOMOR STR AKTIF": d.nomor_str, 
    "TANGGAL TERBIT STR AKTIF": d.tgl_terbit_str, 
    "MASA BERLAKU STR AKTIF": d.masa_berlaku_str, 
    "STATUS STR": d.status_str, 
    "LINK STR": d.link_str,
    
    "NOMOR SIPP SIPB AKTIF": d.nomor_sipp, 
    "TANGGAL TERBIT SIPP SIPB AKTIF": d.tgl_terbit_sipp, 
    "MASA BERLAKU SIPP SIPB AKTIF": d.masa_berlaku_sipp, 
    "STATUS SIPP SIPB": d.status_sipp, 
    "LINK SIPP SIPB": d.link_sipp,
    
    "NOMOR BTCLS": d.nomor_btcls, 
    "TANGGAL TERBIT BTCLS": d.tgl_terbit_btcls, 
    "MASA BERLAKU BTCLS": d.masa_berlaku_btcls, 
    "STATUS BTCLS": d.status_btcls, 
    "LINK BTCLS": d.link_btcls,
    
    "NOMOR PELATIHAN KAMAR OPERASI": d.nomor_kamar_operasi, 
    "TANGGAL TERBIT PELATIHAN KAMAR OPERASI": d.tgl_terbit_kamar_operasi, 
    "MASA BERLAKU PELATIHAN KAMAR OPERASI": d.masa_berlaku_kamar_operasi, 
    "STATUS PELATIHAN KAMAR OPERASI": d.status_kamar_operasi, 
    "LINK PELATIHAN KAMAR OPERASI": d.link_kamar_operasi,
    
    "NOMOR PELATIHAN INTENSIF": d.nomor_intensif, 
    "TANGGAL TERBIT PELATIHAN INTENSIF": d.tgl_terbit_intensif, 
    "MASA BERLAKU PELATIHAN INTENSIF": d.masa_berlaku_intensif, 
    "STATUS PELATIHAN INTENSIF": d.status_intensif, 
    "LINK PELATIHAN INTENSIF": d.link_intensif,
    
    "NOMOR PELATIHAN HD": d.nomor_hd, 
    "TANGGAL TERBIT PELATIHAN HD": d.tgl_terbit_hd, 
    "MASA BERLAKU PELATIHAN HD": d.masa_berlaku_hd, 
    "STATUS PELATIHAN HD": d.status_hd, 
    "LINK PELATIHAN HD": d.link_hd,
    
    "NOMOR PELATIHAN MIDWIFE UPDATE": d.nomor_mu, 
    "TANGGAL TERBIT PELATIHAN MIDWIFE UPDATE": d.tgl_terbit_mu, 
    "MASA BERLAKU PELATIHAN MIDWIFE UPDATE": d.masa_berlaku_mu, 
    "STATUS PELATIHAN MU": d.status_mu, 
    "LINK PELATIHAN MU": d.link_mu
  }, effectiveActor);
}

// ==========================================
// FUNGSI UPLOAD FILE KE GOOGLE DRIVE
// ==========================================
function genericUpload(base64Data, nip, folderId, prefixName, colName, actorNip) {
  try {
    const effectiveActor = actorNip || nip;
    if (!_canEditNip(nip, effectiveActor)) {
      return { success: false, message: "Akses ditolak untuk mengunggah file atas NIP ini." };
    }

    let type = 'application/octet-stream';
    let base64String = base64Data;
    let ext = '';
    
    if (base64Data.indexOf(',') !== -1) {
      const splitBase = base64Data.split(',');
      type = splitBase[0].split(';')[0].replace('data:', '');
      base64String = splitBase[1];
    }
    
    if (type.indexOf('pdf') !== -1) ext = '.pdf';
    else if (type.indexOf('png') !== -1) ext = '.png';
    else if (type.indexOf('jpeg') !== -1 || type.indexOf('jpg') !== -1) ext = '.jpg';
    
    const byteCharacters = Utilities.base64Decode(base64String);
    const fileName = nip + "_" + prefixName + "_" + new Date().getTime() + ext;
    const blob = Utilities.newBlob(byteCharacters, type, fileName);
    
    let folder;
    if (folderId) {
      folder = DriveApp.getFolderById(folderId);
    } else {
      folder = DriveApp.getRootFolder();
    }
    
    const file = folder.createFile(blob);
    
    // Perbaikan: Hindari error jika domain memblokir akses file publik
    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch(shareErr) {
      // Abaikan jika ditolak, file akan tetap tersimpan
    }
    
    const url = file.getUrl();

    if (colName) {
      let updateObj = {};
      updateObj[colName] = url;
      updateDataByNip(nip, updateObj, effectiveActor);
    }
    
    return { success: true, url: url };
  } catch (e) {
    return { success: false, message: "Gagal upload " + prefixName + ": " + e.message };
  }
}

function uploadFoto(b, nip, actorNip) { return genericUpload(b, nip, '1kDiRXeHHy2RZPN8UYWNBzHdECF-yOo-M', 'Foto', 'FOTO', actorNip); }
function uploadKtpToDrive(b, nip, actorNip) { return genericUpload(b, nip, '18pPTIOIAIyc61iWck46TpRs8AawV53Nm', 'KTP', null, actorNip); }

function uploadSkTerakhirToDrive(b, nip, actorNip) { return genericUpload(b, nip, '15jSTi3r-lxmVFVSd6hhhcNY9iTSKxpz6', 'SK_Terakhir', null, actorNip); }
function uploadJabatanFungsionalToDrive(b, nip, actorNip) { return genericUpload(b, nip, '1vQOzZT0qC0OCO5UDlZAF2RGUfrvnt-6B', 'Jabatan_Fungsional', null, actorNip); }
function uploadSkKgbToDrive(b, nip, actorNip) { return genericUpload(b, nip, '1Wm9B7NTkmud-W4Fcr1fQlumWz5xGfL1P', 'SK_KGB', null, actorNip); }

function uploadSertifikatJenjangKarirToDrive(b, nip, actorNip) { return genericUpload(b, nip, '1_DdPyavY-_lJuf8iDmUvMFw3m8751ASY', 'Sertifikat_Karir', null, actorNip); }

function getOrCreateSpkRkkFolder_() {
  const propKey = "SPK_RKK_FOLDER_ID";
  try {
    const props = PropertiesService.getScriptProperties();
    let folderId = props.getProperty(propKey);
    if (folderId) {
      try {
        const existing = DriveApp.getFolderById(folderId);
        if (existing && !existing.isTrashed()) return folderId;
      } catch (fErr) {}
    }
    const folders = DriveApp.getFoldersByName("SPK_RKK");
    if (folders.hasNext()) {
      folderId = folders.next().getId();
    } else {
      const created = DriveApp.createFolder("SPK_RKK");
      try {
        created.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      } catch (sErr) {}
      folderId = created.getId();
    }
    if (folderId) props.setProperty(propKey, folderId);
    return folderId;
  } catch (e) {
    Logger.log("getOrCreateSpkRkkFolder_ error: " + e.message);
    return null;
  }
}

function uploadSpkRkkToDrive(b, nip, actorNip) {
  const folderId = getOrCreateSpkRkkFolder_();
  return genericUpload(b, nip, folderId, 'SPK_RKK', null, actorNip);
}
function uploadIjazahToDrive(b, nip, actorNip) { return genericUpload(b, nip, '11MrcbHnlU-f4kZ2RjHzip03LiHwqhVtq', 'Ijazah', null, actorNip); }

function uploadStrToDrive(b, nip, actorNip) { return genericUpload(b, nip, '1kKMCh9HE-hZui1I3PS4eZIt9eks-oVNb', 'STR', null, actorNip); }
function uploadSippToDrive(b, nip, actorNip) { return genericUpload(b, nip, '1jWp4p3KXlnWapEOSm34k8qaimwIYMunL', 'SIPP', null, actorNip); }
function uploadBtclsToDrive(b, nip, actorNip) { return genericUpload(b, nip, '12otLna1I5EieIcoyWe_fpaca9TQo5LDB', 'BTCLS', null, actorNip); }
function uploadKamarOperasiToDrive(b, nip, actorNip) { return genericUpload(b, nip, '1vCGRuQSvMEcczjOHXUkDNKNoe-y6CBVe', 'Kamar_Operasi', null, actorNip); }
function uploadIntensifToDrive(b, nip, actorNip) { return genericUpload(b, nip, '1xAVXvwNCWak7V1t4nl7q6lfz-U9y-vEt', 'Intensif', null, actorNip); }
function uploadHdToDrive(b, nip, actorNip) { return genericUpload(b, nip, '11iY_iZ6WlHJ9oXESDQXKWpe8q2MSSel3', 'HD', null, actorNip); }
function uploadMuToDrive(b, nip, actorNip) { return genericUpload(b, nip, '1sNThKdiOJPWVSSE8y06cSuY9wQnQjV6c', 'MU', null, actorNip); }

function deleteUploadedDocFromDrive(nip, colName, fileUrl, actorNip) {
  try {
    const effectiveActor = actorNip || nip;
    if (!_canEditNip(nip, effectiveActor)) {
      return { success: false, message: "Akses ditolak untuk menghapus file atas NIP ini." };
    }

    const upperCol = String(colName || "").trim().toUpperCase();
    const allowedCols = [
      "FOTO",
      "LINK KTP",
      "LINK SK TERAKHIR",
      "LINK JABATAN FUNGSIONAL",
      "LINK SK KGB",
      "LINK SERTIFIKAT JENJANG KARIR",
      "LINK SPK & RKK",
      "LINK IJAZAH",
      "LINK STR",
      "LINK SIPP SIPB",
      "LINK BTCLS",
      "LINK PELATIHAN KAMAR OPERASI",
      "LINK PELATIHAN INTENSIF",
      "LINK PELATIHAN HD",
      "LINK PELATIHAN MU"
    ];
    if (allowedCols.indexOf(upperCol) === -1) {
      return { success: false, message: "Kolom upload tidak valid." };
    }

    if (fileUrl) {
      try {
        const urlStr = String(fileUrl).trim();
        let fileId = "";
        const dMatch = urlStr.match(/\/d\/([-\w]{25,})/);
        const idMatch = urlStr.match(/[?&]id=([-\w]{25,})/);
        const rawMatch = urlStr.match(/[-\w]{25,}/);
        if (dMatch) fileId = dMatch[1];
        else if (idMatch) fileId = idMatch[1];
        else if (rawMatch) fileId = rawMatch[0];
        if (fileId) {
          DriveApp.getFileById(fileId).setTrashed(true);
        }
      } catch (driveErr) {
        Logger.log("deleteUploadedDocFromDrive trash skipped: " + driveErr.message);
      }
    }

    let updateObj = {};
    updateObj[upperCol] = "";
    const updateRes = updateDataByNip(nip, updateObj, effectiveActor);
    if (!updateRes || !updateRes.success) {
      return updateRes || { success: false, message: "Gagal mengosongkan link file di database." };
    }
    return { success: true, message: "File berhasil dihapus." };
  } catch (e) {
    return { success: false, message: "Gagal menghapus file: " + e.message };
  }
}

// ==========================================
// FUNGSI ADMIN / SUPER ADMIN
// ==========================================
function getAllDataKomper(actorNip) {
  if (!_isAdminOrSuperAdmin(actorNip)) {
    return [];
  }
  const sheet = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA").getSheetByName("DATA KOMPER");
  if (!sheet) return [];
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  
  const headersRaw = data[0];
  const headers = headersRaw.map(function(h) { return String(h).trim().toUpperCase(); });
  const result = [];
  
  const passIndex = headers.indexOf("PASSWORD");

  for (let i = 1; i < data.length; i++) {
    let rowObj = {};
    
    for (let j = 0; j < headers.length; j++) {
      let val = data[i][j];
      
      if (val instanceof Date) {
        val = val.toString();
      }
      
      rowObj[headers[j]] = val !== undefined ? val : "";
    }

    // KEAMANAN (FASE 3): Masking Password di API
    if (passIndex !== -1) {
      rowObj["PASSWORD"] = "******";
    }
    
    // OVERRIDE REAL-TIME STATUS KOMPETENSI UNTUK ADMIN
    rowObj["STATUS STR"] = calculateRealtimeStatusServer(rowObj["MASA BERLAKU STR AKTIF"], rowObj["STATUS STR"]);
    rowObj["STATUS SIPP SIPB"] = calculateRealtimeStatusServer(rowObj["MASA BERLAKU SIPP SIPB AKTIF"], rowObj["STATUS SIPP SIPB"]);
    rowObj["STATUS BTCLS"] = calculateRealtimeStatusServer(rowObj["MASA BERLAKU BTCLS"], rowObj["STATUS BTCLS"]);
    rowObj["STATUS PELATIHAN KAMAR OPERASI"] = calculateRealtimeStatusServer(rowObj["MASA BERLAKU PELATIHAN KAMAR OPERASI"], rowObj["STATUS PELATIHAN KAMAR OPERASI"]);
    rowObj["STATUS PELATIHAN INTENSIF"] = calculateRealtimeStatusServer(rowObj["MASA BERLAKU PELATIHAN INTENSIF"], rowObj["STATUS PELATIHAN INTENSIF"]);
    rowObj["STATUS PELATIHAN HD"] = calculateRealtimeStatusServer(rowObj["MASA BERLAKU PELATIHAN HD"], rowObj["STATUS PELATIHAN HD"]);
    rowObj["STATUS PELATIHAN MU"] = calculateRealtimeStatusServer(rowObj["MASA BERLAKU PELATIHAN MIDWIFE UPDATE"], rowObj["STATUS PELATIHAN MU"]);

    let calculatedKredensial = calculateKredensialStatusServer(rowObj["TANGGAL KREDENSIAL"]);
    if (calculatedKredensial !== "-") {
      rowObj["STATUS KREDENSIAL"] = calculatedKredensial;
    }

    result.push(rowObj);
  }
  return result;
}

function updateVerifikasiStatus(nip, status, actorNip) {
  if (!_isAdminOrSuperAdmin(actorNip)) {
    return { success: false, message: "Akses ditolak: Hanya Admin/Super Admin yang diizinkan mengubah status verifikasi." };
  }

  const ALLOWED_STATUS = ["Terverifikasi", "Belum Ter Verifikasi", "Ditolak"];
  if (ALLOWED_STATUS.indexOf(status) === -1) {
    return { success: false, message: "Status verifikasi tidak valid." };
  }

  const lock = LockService.getScriptLock();
  try {
    if (!lock.tryLock(15000)) {
      return { success: false, message: "Server sedang sibuk. Silakan coba sesaat lagi." };
    }

    const sheet = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA").getSheetByName("DATA KOMPER");
    const data = sheet.getDataRange().getValues();
    const headersRaw = data[0];
    const headers = headersRaw.map(function(h) { return String(h).trim().toUpperCase(); });
    
    const nipIndex = headers.indexOf("NIP");
    const verifIndex = headers.indexOf("VERIFIKASI");
    
    if (nipIndex === -1 || verifIndex === -1) {
      return { success: false, message: "Kolom NIP atau VERIFIKASI tidak ditemukan di Sheet DATA KOMPER." };
    }
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][nipIndex]).trim() === String(nip).trim()) {
        sheet.getRange(i + 1, verifIndex + 1).setValue(status);
        return { success: true, message: "Status Verifikasi berhasil diperbarui." };
      }
    }
    return { success: false, message: "Pegawai dengan NIP tersebut tidak ditemukan." };
  } catch(e) {
    return { success: false, message: e.toString() };
  } finally {
    try { lock.releaseLock(); } catch(lErr) {}
  }
}

function tambahDataPegawai(d, actorNip) {
  if (!_isSuperAdmin(actorNip)) return { success: false, message: "Akses ditolak: Hanya Super Admin yang diizinkan." };
  try {
    const sheet = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA").getSheetByName("DATA KOMPER");
    const data = sheet.getDataRange().getValues();
    const headersRaw = data[0];
    const headers = headersRaw.map(function(h) { return String(h).trim().toUpperCase(); });
    
    const nipIndex = headers.indexOf("NIP");
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][nipIndex]).trim() === String(d.nip).trim()) {
        return { success: false, message: "NIP sudah terdaftar dalam sistem." };
      }
    }

    let newRow = new Array(headers.length).fill('');
    newRow[headers.indexOf("NIP")] = d.nip;
    newRow[headers.indexOf("NAMA")] = d.nama;
    newRow[headers.indexOf("PASSWORD")] = d.password;
    newRow[headers.indexOf("ROLE")] = d.role;
    newRow[headers.indexOf("VERIFIKASI")] = "Belum Ter Verifikasi";

    sheet.appendRow(newRow);
    return { success: true, message: "Data berhasil ditambahkan." };
  } catch(e) {
    return { success: false, message: e.toString() };
  }
}

function mutasiPegawai(nip, actorNip) {
  try {
    if (!actorNip || !_isAdminOrSuperAdmin(actorNip)) {
      return { success: false, message: "Akses ditolak: Membutuhkan role Admin/Super Admin." };
    }

    var ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
    var wsKomper = ss.getSheetByName("DATA KOMPER");
    var wsMutasi = ss.getSheetByName("MUTASI"); 
    
    if (!wsMutasi) {
      return { success: false, message: "Sheet MUTASI belum dibuat di Spreadsheet." };
    }
    
    var data = wsKomper.getDataRange().getValues();
    var headers = data[0];
    var nipIndex = headers.indexOf("NIP");
    
    if (nipIndex === -1) return { success: false, message: "Kolom NIP tidak ditemukan." };
    
    var rowIndex = -1;
    var rowData = null;
    
    for (var i = 1; i < data.length; i++) {
      if (data[i][nipIndex].toString() === nip.toString()) {
        rowData = data[i];
        rowIndex = i + 1; // +1 karena index array mulai dari 0, baris sheet mulai dari 1
        break;
      }
    }
    
    if (rowIndex > -1) {
      wsMutasi.appendRow(rowData); // Kirim seluruh baris ke sheet MUTASI
      wsKomper.deleteRow(rowIndex); // Hapus baris dari sheet DATA KOMPER
      return { success: true, message: "Data berhasil dimutasi." };
    } else {
      return { success: false, message: "Data pegawai tidak ditemukan." };
    }
  } catch (e) {
    return { success: false, message: "Error: " + e.toString() };
  }
}

// ==========================================
// FUNGSI PEMBERSIH FILE (AUTO-DESTRUCT)
// ==========================================
function triggerCleanup() {
  try {
    // 1. Cari file ekspor yang belum terhapus
    const oldFiles = DriveApp.searchFiles("title contains 'Kredensial_Export_' and trashed = false");
    const now = new Date().getTime();
    while (oldFiles.hasNext()) {
      let f = oldFiles.next();
      // 2. Hapus file jika umurnya lebih dari 2 menit (120000 ms)
      if (now - f.getDateCreated().getTime() > 120000) {
        f.setTrashed(true);
      }
    }
    
    // 3. Bersihkan trigger diri sendiri agar kuota (max 20 trigger) tidak penuh
    const triggers = ScriptApp.getProjectTriggers();
    for (let i = 0; i < triggers.length; i++) {
      if (triggers[i].getHandlerFunction() === 'triggerCleanup') {
        ScriptApp.deleteTrigger(triggers[i]);
      }
    }
  } catch (e) {}
}

// ==========================================
// FUNGSI EXPORT KREDENSIAL (WORD TEMPLATE)
// ==========================================
function exportKredensial(nip, actorNip) {
  let tempDoc = null;
  try {
    const effectiveActor = actorNip || nip;
    if (!_canEditNip(nip, effectiveActor)) {
      return { success: false, message: "Akses ditolak: Anda tidak memiliki wewenang untuk mengekspor dokumen pegawai lain." };
    }

    // --- 1. CLEANUP FILE SEMENTARA SEBELUMNYA SECARA AGRESIF ---
    try {
      const oldFiles = DriveApp.searchFiles("title contains 'Kredensial_Export_' and trashed = false");
      const now = new Date().getTime();
      while (oldFiles.hasNext()) {
        let f = oldFiles.next();
        if (now - f.getDateCreated().getTime() > 60000) { // 1 menit
          f.setTrashed(true);
        }
      }
    } catch(err) {}

    // --- 2. AMBIL DATA PEGAWAI DARI SPREADSHEET ---
    const ssId = "1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA";
    const sheet = SpreadsheetApp.openById(ssId).getSheetByName("DATA KOMPER");
    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(function(h) { return String(h).trim().toUpperCase(); });
    
    const nipIdx = headers.indexOf("NIP");
    let userData = null;
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][nipIdx]).trim() === String(nip).trim()) {
        userData = data[i];
        break;
      }
    }
    
    if (!userData) return { success: false, message: "Data pegawai tidak ditemukan." };

    // --- 3. DUPLIKASI TEMPLATE & INISIALISASI DOKUMEN ---
    const templateId = "11ZBLjpRmeZYBTrR9aZVDZL4yX1clju6A5eWhfw7B07s";
    const namaPegawai = String(userData[headers.indexOf("NAMA")] || nip);
    
    try {
        tempDoc = DriveApp.getFileById(templateId).makeCopy("Kredensial_Export_" + namaPegawai);
    } catch(errTemplate) {
        return { 
            success: false, 
            message: "Gagal mengakses Template. Solusi: 1) Pastikan ID Template benar. 2) Buka Google Drive, Share file template menjadi 'Siapa saja yang memiliki link (Viewer)'. 3) Pastikan Web App di-deploy dengan 'Execute as: Me'. Detail Error: " + errTemplate.message 
        };
    }
    const docId = tempDoc.getId();
    
    const doc = DocumentApp.openById(docId);
    const body = doc.getBody();
    const header = doc.getHeader();
    const footer = doc.getFooter();
    
    const formatDate = function(val) {
       if (val instanceof Date) {
           const y = val.getFullYear();
           const m = String(val.getMonth() + 1).padStart(2, '0');
           const d = String(val.getDate()).padStart(2, '0');
           return d + '-' + m + '-' + y;
       }
       return val ? String(val) : "";
    };

    const getVal = function(colName) {
       const target = String(colName).trim().toUpperCase();
       const idx = headers.indexOf(target);
       return (idx > -1 && userData[idx] !== undefined && userData[idx] !== null) ? userData[idx] : "";
    };

    // Ekstraksi 4 digit Tahun Lulus
    let tahunLulus = getVal("TAHUN LULUS PENDIDIKAN TERAKHIR");
    if (tahunLulus) {
        let match = String(tahunLulus).match(/\b(19|20)\d{2}\b/);
        if (match) tahunLulus = match[0];
    }

    // --- 4. PEMETAAN TEXT ---
    const mapData = {
        "NAMA": getVal("NAMA"),
        "TEMPAT_LAHIR": getVal("TEMPAT LAHIR"),
        "TANGGAL_LAHIR": formatDate(getVal("TANGGAL LAHIR")),
        "JENIS_KELAMIN": getVal("JENIS KELAMIN"),
        "NOMOR_HANDPHONE": getVal("NOMOR HANDPHONE"),
        "ALAMAT_EMAIL": getVal("ALAMAT EMAIL"),
        "INSTITUSI_PENDIDIKAN_TERAKHIR": getVal("INSTITUSI PENDIDIKAN TERAKHIR"),
        "JURUSAN": getVal("JURUSAN"),
        "JENJANG_PENDIDIKAN_TERAKHIR": getVal("JENJANG PENDIDIKAN TERAKHIR"),
        "TAHUN_LULUS_PENDIDIKAN_TERAKHIR": tahunLulus,
        "JABATAN": getVal("JABATAN"),
        "NIP": getVal("NIP")
    };

    // Ekstraksi ID Foto secara aman dari URL Google Drive
    let fotoUrl = getVal("FOTO");
    let fotoId = null;
    if (fotoUrl && fotoUrl !== "-" && fotoUrl !== "") {
        let strUrl = String(fotoUrl);
        let match = strUrl.match(/id=([-\w]{15,})/); // Ubah batasan length regex untuk menoleransi berbagai ID Google Drive
        if (!match) match = strUrl.match(/\/d\/([-\w]{15,})/);
        if (!match && (strUrl.indexOf("drive.google.com") !== -1 || strUrl.indexOf("googleusercontent.com") !== -1)) {
            match = strUrl.match(/([-\w]{25,})/);
        }
        if (match && match[1]) {
            fotoId = String(match[1]).replace(/[^a-zA-Z0-9_-]/g, ""); // Anti hidden-characters pada ID
        }
    }

    // Ambil foto secara aman + validasi magic bytes & fallback thumbnail Drive untuk mencegah error "Data gambar tidak valid."
    let fotoFile = null;
    let fotoBlob = null;
    let fotoThumbBlob = null;
    let thumbFetched = false;

    const getFallbackThumbnailBlob = function() {
        if (thumbFetched) return fotoThumbBlob;
        thumbFetched = true;
        if (!fotoFile) return null;
        try {
            const tb = fotoFile.getThumbnail();
            if (tb && tb.getBytes().length > 0) {
                fotoThumbBlob = tb;
            }
        } catch (eThumb) {
            fotoThumbBlob = null;
        }
        return fotoThumbBlob;
    };

    if (fotoId && fotoId !== "") {
        try {
            fotoFile = DriveApp.getFileById(fotoId);
            const rawBlob = fotoFile.getBlob();
            const bytes = rawBlob.getBytes();
            if (bytes && bytes.length >= 4) {
                const b0 = bytes[0] & 0xFF;
                const b1 = bytes[1] & 0xFF;
                const b2 = bytes[2] & 0xFF;
                const b3 = bytes[3] & 0xFF;
                if (b0 === 0xFF && b1 === 0xD8 && b2 === 0xFF) {
                    rawBlob.setContentType("image/jpeg");
                    fotoBlob = rawBlob;
                } else if (b0 === 0x89 && b1 === 0x50 && b2 === 0x4E && b3 === 0x47) {
                    rawBlob.setContentType("image/png");
                    fotoBlob = rawBlob;
                } else if (b0 === 0x47 && b1 === 0x49 && b2 === 0x46) {
                    rawBlob.setContentType("image/gif");
                    fotoBlob = rawBlob;
                }
            }
            // Jika format bukan JPEG/PNG/GIF murni (mis. WebP/HEIC/BMP), gunakan thumbnail terkonversi Google Drive
            if (!fotoBlob) {
                getFallbackThumbnailBlob();
            }
        } catch (e) {
            fotoBlob = null;
            fotoThumbBlob = null;
        }
    }

    const insertFotoSafely = function(parentEl, childIdx) {
        const doInsert = function(blobToUse) {
            if (!blobToUse) return false;
            let img = null;
            if (parentEl.getType() === DocumentApp.ElementType.PARAGRAPH) {
                img = parentEl.asParagraph().insertInlineImage(childIdx, blobToUse);
            } else if (parentEl.getType() === DocumentApp.ElementType.LIST_ITEM) {
                img = parentEl.asListItem().insertInlineImage(childIdx, blobToUse);
            }
            if (img) {
                img.setWidth(85);
                img.setHeight(113);
                return true;
            }
            return false;
        };

        if (fotoBlob) {
            try {
                if (doInsert(fotoBlob)) return true;
            } catch (eRawImg) {
                // Blob mentah ditolak DocumentApp (mis. CMYK JPEG / JPEG korup / terlalu besar), lanjut ke fallback thumbnail
                fotoBlob = null;
            }
        }

        const thumbBlob = getFallbackThumbnailBlob();
        if (thumbBlob) {
            try {
                if (doInsert(thumbBlob)) return true;
            } catch (eThumbImg) {
                fotoThumbBlob = null;
            }
        }
        return false;
    };

    const elementsToReplace = [];
    if (body) elementsToReplace.push(body);
    if (header) elementsToReplace.push(header);
    if (footer) elementsToReplace.push(footer);

    elementsToReplace.forEach(function(element) {
        if (element) {
            // A. Mengganti semua variabel Teks dengan Regex Anti-Error
            for (let key in mapData) {
                let val = mapData[key];
                if (val === undefined || val === null) val = "";
                
                // Menangani format <<TAG>>, «TAG», << TAG >> yang sering rusak oleh Google Docs
                element.replaceText("<<" + key + ">>", String(val)); 
                element.replaceText("«" + key + "»", String(val)); 
                element.replaceText("<<\\s*" + key + "\\s*>>", String(val)); 
                element.replaceText("«\\s*" + key + "\\s*»", String(val)); 
            }

            // B. Proses Penempelan Gambar (FOTO) - Mengubah string <<FOTO>> menjadi gambar fisik
            let fotoTags = ["<<FOTO>>", "«FOTO»", "<< FOTO >>", "« FOTO »", "<<\\s*FOTO\\s*>>"];
            if (fotoBlob || fotoThumbBlob || fotoFile) {
                fotoTags.forEach(function(fTag) {
                    let found = element.findText(fTag);
                    while (found) {
                        let textEl = found.getElement().asText();
                        let p = textEl.getParent();
                        
                        // Sisipkan gambar seukuran pasfoto 3x4 (85x113 pt) dengan proteksi anti-crash & fallback thumbnail
                        if (p.getType() === DocumentApp.ElementType.PARAGRAPH || p.getType() === DocumentApp.ElementType.LIST_ITEM) {
                            insertFotoSafely(p, p.getChildIndex(textEl));
                        }
                        
                        // Hapus label text <<FOTO>> 
                        textEl.deleteText(found.getStartOffset(), found.getEndOffsetInclusive());
                        
                        // Bersihkan spasi sisa agar posisi foto tidak tergeser / berantakan
                        if (textEl.getText().trim() === "") {
                            textEl.setText(""); 
                        }
                        
                        found = element.findText(fTag); 
                    }
                });
            } else {
                // Hapus label jika tidak ada foto / gagal diakses
                fotoTags.forEach(tag => element.replaceText(tag, ""));
            }
        }
    });
    
    doc.saveAndClose();
    
    // --- 5. GENERATE URL DOWNLOAD & AKSES ---
    tempDoc.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    const exportUrl = "https://docs.google.com/document/d/" + docId + "/export?format=docx";
    
    // --- 6. JADWALKAN PENGHAPUSAN OTOMATIS (AUTO-DESTRUCT) ---
    // Memicu trigger untuk menghapus file ini dalam waktu 3 Menit
    try {
      ScriptApp.newTrigger("triggerCleanup")
               .timeBased()
               .after(3 * 60 * 1000) // 3 Menit
               .create();
    } catch (e) {
      // Jika gagal membuat trigger (batas harian tercapai/otorisasi), sistem akan
      // tetap menghapusnya pada eksekusi export berikutnya (langkah ke-1).
    }

    return { success: true, url: exportUrl };
  } catch (e) {
    if (tempDoc) {
      try { tempDoc.setTrashed(true); } catch (cleanupErr) {}
    }
    return { success: false, message: "Sistem error saat memproses dokumen: " + e.message };
  }
}// ==========================================
// PENGATURAN USERS & SLIDESHOW (SETTING MENU)
// ==========================================

function getUsersList(actorNip) {
  if (!_isSuperAdmin(actorNip)) return [];
  try {
    const ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
    
    // Baca OTORISASI
    let mapAkses = {};
    try {
      const sheetOtorisasi = ss.getSheetByName("OTORISASI");
      if (sheetOtorisasi) {
        const dataOto = sheetOtorisasi.getDataRange().getValues();
          for (let i = 1; i < dataOto.length; i++) {
            let nipOto = String(dataOto[i][0]).trim();
            let menuStr = String(dataOto[i][1]).trim();
            if (nipOto) mapAkses[nipOto] = menuStr ? menuStr.split(",").map(function(s){return s.trim()}).filter(Boolean) : [];
          }
      }
    } catch(e) {}
    
    const sheet = ss.getSheetByName("DATA KOMPER");
    if (!sheet) return [];
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return [];
    
    const headersRaw = data[0];
    const headers = headersRaw.map(function(h) { return String(h).trim().toUpperCase(); });
    const result = [];
    
    const idxNip = headers.indexOf("NIP");
    const idxNama = headers.indexOf("NAMA");
    const idxEmail = headers.indexOf("ALAMAT EMAIL");
    const idxHp = headers.indexOf("NOMOR HANDPHONE");
    const idxRole = headers.indexOf("ROLE");
    const idxVerif = headers.indexOf("VERIFIKASI");

    for (let i = 1; i < data.length; i++) {
      let nip = idxNip !== -1 ? String(data[i][idxNip]) : "";
      if (!nip) continue;
      
      result.push({
        NIP: nip,
        NAMA: idxNama !== -1 ? data[i][idxNama] : "",
        EMAIL: idxEmail !== -1 ? data[i][idxEmail] : "",
        HP: idxHp !== -1 ? data[i][idxHp] : "",
        ROLE: idxRole !== -1 ? data[i][idxRole] : "",
        VERIFIKASI: idxVerif !== -1 ? data[i][idxVerif] : "",
        MENU_AKSES: mapAkses[nip] !== undefined ? mapAkses[nip] : null
      });
    }
    return result;
  } catch(e) {
    return [];
  }
}

function updateUserAccount(nipToEdit, fieldToEdit, newValue, actorNip) {
  if (!_isSuperAdmin(actorNip)) return { success: false, message: "Akses ditolak: Hanya Super Admin yang diizinkan." };
  try {
    const sheet = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA").getSheetByName("DATA KOMPER");
    const data = sheet.getDataRange().getValues();
    const headersRaw = data[0];
    const headers = headersRaw.map(function(h) { return String(h).trim().toUpperCase(); });
    const nipIndex = headers.indexOf("NIP");
    const targetColIndex = headers.indexOf(String(fieldToEdit).toUpperCase());
    
    if (targetColIndex === -1) return { success: false, message: "Kolom " + fieldToEdit + " tidak ditemukan." };
    
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][nipIndex]).trim() === String(nipToEdit).trim()) {
        
        // Safety guard: Jika merubah role
        if (String(fieldToEdit).toUpperCase() === "ROLE") {
          const roleIndex = headers.indexOf("ROLE");
          const oldRole = String(data[i][roleIndex]).trim();
          
          if (oldRole === "Super Admin" && newValue !== "Super Admin") {
            if (String(nipToEdit).trim() === String(actorNip).trim()) {
              return { success: false, message: "Anda tidak dapat menurunkan role Super Admin dari akun Anda sendiri." };
            }
          }
        }
        
        sheet.getRange(i + 1, targetColIndex + 1).setValue(newValue);
        return { success: true, message: fieldToEdit + " berhasil diperbarui." };
      }
    }
    return { success: false, message: "User tidak ditemukan." };
  } catch (e) {
    return { success: false, message: e.message };
  }
}

function _initSlideshowSheet(ss) {
  let sheet = ss.getSheetByName("SLIDESHOW");
  if (!sheet) {
    sheet = ss.insertSheet("SLIDESHOW");
    sheet.appendRow(["ID", "URL", "TANGGAL_DITAMBAHKAN"]);
    sheet.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#e0f2f1");
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 150);
    sheet.setColumnWidth(2, 600);
    sheet.setColumnWidth(3, 200);
  }
  return sheet;
}

function getSlideshowList() {
  try {
    const ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
    const sheet = _initSlideshowSheet(ss);
    const data = sheet.getDataRange().getValues();
    
    // Ambil URL dari folder drive (sebagai read-only list)
    const folderImages = [];
    try {
      const folderId = '1J3R4trtlJ9QaabMWYLC-c12ieYVEeUTX';
      const folder = DriveApp.getFolderById(folderId);
      const files = folder.getFiles();
      while (files.hasNext()) {
        const file = files.next();
        if (file.getMimeType().indexOf('image/') !== -1) {
          folderImages.push({ id: file.getId(), url: file.getUrl(), source: 'drive' });
        }
      }
    } catch(e) {}

    const sheetImages = [];
    for (let i = 1; i < data.length; i++) {
      if(data[i][0] && data[i][1]) {
        sheetImages.push({
          id: data[i][0],
          url: data[i][1],
          tanggal: data[i][2],
          source: 'sheet'
        });
      }
    }
    
    return folderImages.concat(sheetImages);
  } catch(e) {
    return [];
  }
}

function addSlideshowUrl(url, actorNip) {
  if (!_isSuperAdmin(actorNip)) return { success: false, message: "Akses ditolak: Hanya Super Admin yang diizinkan." };
  try {
    if(!url || !url.startsWith("http")) return { success: false, message: "URL tidak valid." };
    const ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
    const sheet = _initSlideshowSheet(ss);
    const id = "IMG_" + new Date().getTime();
    const dateStr = new Date().toString();
    sheet.appendRow([id, url, dateStr]);
    return { success: true, message: "Gambar berhasil ditambahkan." };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

function deleteSlideshowUrl(id, actorNip) {
  if (!_isSuperAdmin(actorNip)) return { success: false, message: "Akses ditolak: Hanya Super Admin yang diizinkan." };
  try {
    if(!id) return { success: false, message: "ID tidak valid." };
    const ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
    const sheet = _initSlideshowSheet(ss);
    const data = sheet.getDataRange().getValues();
    
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] == id) {
        sheet.deleteRow(i + 1);
        return { success: true, message: "Gambar berhasil dihapus." };
      }
    }
    return { success: false, message: "ID tidak ditemukan di database." };
  } catch(e) {
    return { success: false, message: e.message };
  }
}
function _initOtorisasiSheet(ss) {
  let sheet = ss.getSheetByName("OTORISASI");
  if (!sheet) {
    sheet = ss.insertSheet("OTORISASI");
    sheet.appendRow(["NIP", "MENU_AKSES", "DIPERBARUI"]);
    sheet.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#e0f2f1");
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 150);
    sheet.setColumnWidth(2, 400);
    sheet.setColumnWidth(3, 200);
  }
  return sheet;
}

function getUserAccess(nip) {
  try {
    const ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
    const sheet = _initOtorisasiSheet(ss);
    const data = sheet.getDataRange().getValues();
    
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]).trim() === String(nip).trim()) {
          const menuStr = String(data[i][1]).trim();
          return { success: true, menus: menuStr ? menuStr.split(",").map(function(s){return s.trim()}).filter(Boolean) : [] };
        }
      }
    // Jika belum pernah diatur, return null (berarti akses penuh)
    return { success: true, menus: null };
  } catch(e) {
    return { success: false, message: e.message, menus: null };
  }
}

function updateUserAccess(nipToEdit, menusArray, actorNip) {
  if (!_isSuperAdmin(actorNip)) return { success: false, message: "Akses ditolak: Hanya Super Admin yang diizinkan." };
  try {
    const ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
    const sheet = _initOtorisasiSheet(ss);
    const data = sheet.getDataRange().getValues();
    const dateStr = new Date().toString();
    const menuStr = (menusArray || []).join(",");
    
    // Cari baris NIP
    let found = false;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(nipToEdit).trim()) {
        sheet.getRange(i + 1, 2).setValue(menuStr);
        sheet.getRange(i + 1, 3).setValue(dateStr);
        found = true;
        break;
      }
    }
    
    if (!found) {
      sheet.appendRow([nipToEdit, menuStr, dateStr]);
    }
    return { success: true, message: "Otorisasi menu berhasil diperbarui." };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

function updateUserRoleAndAccess(nipToEdit, newRole, menusArray, actorNip) {
  if (!_isSuperAdmin(actorNip)) return { success: false, message: "Akses ditolak: Hanya Super Admin yang diizinkan." };
  try {
    const ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
    const sheetKomper = ss.getSheetByName("DATA KOMPER");
    const sheetOto = _initOtorisasiSheet(ss);
    
    // Update ROLE in DATA KOMPER
    const dataK = sheetKomper.getDataRange().getValues();
    const headersRaw = dataK[0];
    const headers = headersRaw.map(function(h) { return String(h).trim().toUpperCase(); });
    const nipIndex = headers.indexOf("NIP");
    const roleIndex = headers.indexOf("ROLE");
    
    if (roleIndex === -1) return { success: false, message: "Kolom ROLE tidak ditemukan." };
    
    let userFound = false;
    for (let i = 1; i < dataK.length; i++) {
      if (String(dataK[i][nipIndex]).trim() === String(nipToEdit).trim()) {
        const oldRole = String(dataK[i][roleIndex]).trim();
        if (oldRole === "Super Admin" && newRole !== "Super Admin") {
          if (String(nipToEdit).trim() === String(actorNip).trim()) {
            return { success: false, message: "Anda tidak dapat menurunkan role Super Admin dari akun Anda sendiri." };
          }
        }
        sheetKomper.getRange(i + 1, roleIndex + 1).setValue(newRole);
        userFound = true;
        break;
      }
    }
    
    if (!userFound) return { success: false, message: "User tidak ditemukan di DATA KOMPER." };

    // Update OTORISASI
    const dataOto = sheetOto.getDataRange().getValues();
    const dateStr = new Date().toString();
    const menuStr = (menusArray || []).join(",");
    let otoFound = false;
    
    for (let i = 1; i < dataOto.length; i++) {
      if (String(dataOto[i][0]).trim() === String(nipToEdit).trim()) {
        sheetOto.getRange(i + 1, 2).setValue(menuStr);
        sheetOto.getRange(i + 1, 3).setValue(dateStr);
        otoFound = true;
        break;
      }
    }
    if (!otoFound) {
      sheetOto.appendRow([nipToEdit, menuStr, dateStr]);
    }
    
    return { success: true, message: "Role dan Otorisasi berhasil diperbarui." };
  } catch(e) {
    return { success: false, message: e.message };
  }
}

function uploadSlideshowImage(base64Data, actorNip) {
  if (!_isSuperAdmin(actorNip)) return { success: false, message: "Akses ditolak: Hanya Super Admin yang diizinkan." };
  
  try {
    let type = 'application/octet-stream';
    let base64String = base64Data;
    if (base64Data.indexOf(',') !== -1) {
      const splitBase = base64Data.split(',');
      type = splitBase[0].split(';')[0].replace('data:', '');
      base64String = splitBase[1];
    }
    
    const byteCharacters = Utilities.base64Decode(base64String);
    const blob = Utilities.newBlob(byteCharacters, type, "temp");
    
    // Validasi ukuran maksimal 5 MB
    if (blob.getBytes().length > 5 * 1024 * 1024) {
      return { success: false, message: "Ukuran file gambar melebihi batas maksimal 5 MB." };
    }
  } catch (e) {
    // Abaikan jika tipe bukan image atau gagal decode, biarkan genericUpload yang menangani errornya
  }

  const FOLDER_ID = '1J3R4trtlJ9QaabMWYLC-c12ieYVEeUTX';
  return genericUpload(base64Data, actorNip, FOLDER_ID, 'Slideshow', null);
}

function deleteSlideshowDriveFile(id, actorNip) {
  if (!_isSuperAdmin(actorNip)) return { success: false, message: "Akses ditolak: Hanya Super Admin yang diizinkan." };
  try {
    if(!id) return { success: false, message: "ID tidak valid." };
    const file = DriveApp.getFileById(id);
    file.setTrashed(true);
    return { success: true, message: "File gambar berhasil dihapus dari Google Drive." };
  } catch(e) {
    return { success: false, message: "Gagal menghapus file dari Drive: " + e.message };
  }
}

// ==========================================
// PENGATURAN SISTEM (RUNNING TEXT)
// ==========================================
function _initPengaturanSheet(ss) {
  let sheet = ss.getSheetByName("PENGATURAN");
  if (!sheet) {
    sheet = ss.insertSheet("PENGATURAN");
    sheet.appendRow(["KEY", "NILAI", "DIPERBARUI"]);
    sheet.getRange(1, 1, 1, 3).setFontWeight("bold").setBackground("#e0f2f1");
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 200);
    sheet.setColumnWidth(2, 600);
    sheet.setColumnWidth(3, 200);
    sheet.appendRow(["RUNNING_TEXT", "Selamat Datang di Sistem Informasi Komite Keperawatan RSUD Subang. Pastikan kelengkapan data kepegawaian dan kredensial Anda selalu terbarui.", new Date().toString()]);
  }
  return sheet;
}

function getRunningText() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get("RUNNING_TEXT");
  if (cached !== null) {
    return cached;
  }

  try {
    const ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
    const sheet = _initPengaturanSheet(ss);
    const data = sheet.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === "RUNNING_TEXT") {
        const val = String(data[i][1] || "").trim();
        try { cache.put("RUNNING_TEXT", val, 21600); } catch(cErr) {}
        return val;
      }
    }
    return "";
  } catch(e) {
    return "";
  }
}

function saveRunningText(teks, actorNip) {
  if (!_isSuperAdmin(actorNip)) {
    return { success: false, message: "Akses ditolak: Hanya Super Admin yang diizinkan." };
  }
  try {
    const cleanTeks = String(teks || "").trim().slice(0, 500);
    const ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
    const sheet = _initPengaturanSheet(ss);
    const data = sheet.getDataRange().getValues();
    const dateStr = new Date().toString();
    
    let found = false;
    for (let i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === "RUNNING_TEXT") {
        sheet.getRange(i + 1, 2).setValue(cleanTeks);
        sheet.getRange(i + 1, 3).setValue(dateStr);
        found = true;
        break;
      }
    }
    if (!found) {
      sheet.appendRow(["RUNNING_TEXT", cleanTeks, dateStr]);
    }
    try {
      CacheService.getScriptCache().put("RUNNING_TEXT", cleanTeks, 21600);
    } catch(cErr) {}
    return { success: true, message: "Running Text berhasil disimpan." };
  } catch(e) {
    return { success: false, message: "Gagal menyimpan Running Text: " + e.message };
  }
}

// ==========================================
// PENGATURAN SISTEM (BACKUP DATABASE)
// ==========================================
function backupDatabase(actorNip) {
  if (!_isSuperAdmin(actorNip)) {
    return { success: false, message: "Akses ditolak: Hanya Super Admin yang diizinkan." };
  }
  try {
    const SPREADSHEET_ID = "1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA";
    const FOLDER_ID = "1DN1euHY_C_Tf6aaHJxxXrn8lrsY4THVD";

    const sourceFile = DriveApp.getFileById(SPREADSHEET_ID);
    const targetFolder = DriveApp.getFolderById(FOLDER_ID);

    // Format file: "YY-MM-DD_backupkomper" (contoh: 26-10-27_backupkomper)
    const formattedDate = Utilities.formatDate(new Date(), "Asia/Jakarta", "yy-MM-dd");
    const fileName = formattedDate + "_backupkomper";

    const backupFile = sourceFile.makeCopy(fileName, targetFolder);

    return {
      success: true,
      message: "Database spreadsheet berhasil dibackup ke Google Drive.",
      fileName: fileName,
      fileId: backupFile.getId(),
      fileUrl: backupFile.getUrl()
    };
  } catch (e) {
    return {
      success: false,
      message: "Gagal melakukan backup database: " + e.message
    };
  }
}

// ==========================================
// PENGELOLAAN DOKUMEN DOKUMEN (GOOGLE DRIVE)
// ==========================================
const DOKUMEN_FOLDERS = {
  "sertifikat": "1i4B0QvSDbFffGWntUn5DJOTwWtSuD3kj",
  "spk_rkk": "16vGA4gxXLyUTfeNzhT8loNFePp5wa_1G"
};
const DOKUMEN_FOLDER_ID = DOKUMEN_FOLDERS.sertifikat;
const DOKUMEN_ALLOWED_SUBFOLDERS = {
  "sertifikat": ["Sertifikat Kredensial 2026"],
  "spk_rkk": ["SPK & RKK 2026"]
};

function _isAllowedDokumenSubfolder(subName, category) {
  const cat = String(category || "sertifikat").trim().toLowerCase();
  const allowedList = DOKUMEN_ALLOWED_SUBFOLDERS[cat];
  if (!Array.isArray(allowedList)) return true;
  const normalized = String(subName || "").trim().toLowerCase();
  if (!normalized) return false;
  return allowedList.some(function(allowed) {
    const allowedLower = String(allowed || "").trim().toLowerCase();
    return normalized === allowedLower || normalized.indexOf(allowedLower + " /") === 0;
  });
}

let _cachedUserMap = null;
function _getUserMap() {
  if (_cachedUserMap) return _cachedUserMap;
  _cachedUserMap = {};
  try {
    const ss = SpreadsheetApp.openById("1fuuoaGFVBFqK3gOKHQFsB5Kr5dqUJSehlCdtnvyrOhA");
    const sheet = ss.getSheetByName("DATA KOMPER");
    if (!sheet) return _cachedUserMap;
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return _cachedUserMap;
    const headers = data[0].map(function(h) { return String(h).trim().toUpperCase(); });
    const idxNip = headers.indexOf("NIP");
    const idxNama = headers.indexOf("NAMA");
    if (idxNip === -1 || idxNama === -1) return _cachedUserMap;
    for (let i = 1; i < data.length; i++) {
      const nipKey = String(data[i][idxNip]).trim();
      if (nipKey && !_cachedUserMap[nipKey]) {
        _cachedUserMap[nipKey] = String(data[i][idxNama] || "").trim();
      }
    }
  } catch(e) {}
  return _cachedUserMap;
}

function _getUserName(nip) {
  if (!nip) return "";
  const map = _getUserMap();
  return map[String(nip).trim()] || "";
}

function _clearDokumenCache(category) {
  try {
    const cache = CacheService.getScriptCache();
    cache.remove("komper_filelengkap_v3");
    if (category) {
      cache.remove("dokumen_list_" + category);
      cache.remove("dokumen_list_v2_" + category);
      cache.remove("dokumen_list_v3_" + category);
      cache.remove("dokumen_list_v4_" + category);
    } else {
      cache.remove("dokumen_list_sertifikat");
      cache.remove("dokumen_list_spk_rkk");
      cache.remove("dokumen_list_v2_sertifikat");
      cache.remove("dokumen_list_v2_spk_rkk");
      cache.remove("dokumen_list_v3_sertifikat");
      cache.remove("dokumen_list_v3_spk_rkk");
      cache.remove("dokumen_list_v4_sertifikat");
      cache.remove("dokumen_list_v4_spk_rkk");
    }
  } catch(e) {}
}

function getDokumenList(categoryOrNip, actorNip, forceRefresh) {
  try {
    let category = "sertifikat";
    let effectiveActor = actorNip;

    if (categoryOrNip && (categoryOrNip === "sertifikat" || categoryOrNip === "spk_rkk")) {
      category = categoryOrNip;
    } else if (categoryOrNip && !actorNip) {
      // Dipanggil satu argumen: getDokumenList(actorNip)
      effectiveActor = categoryOrNip;
    }

    const isAdmin = _isAdminOrSuperAdmin(effectiveActor);
    const cacheKey = "dokumen_list_v4_" + category;
    const scriptCache = CacheService.getScriptCache();

    // 1. Cek Server Cache (CacheService) jika bukan forceRefresh (optimasi kecepatan 0ms)
    if (!forceRefresh) {
      try {
        const cachedRaw = scriptCache.get(cacheKey);
        if (cachedRaw) {
          const cachedObj = JSON.parse(cachedRaw);
          if (cachedObj && Array.isArray(cachedObj.files)) {
            const visibleCachedFolders = (cachedObj.folders || []).filter(function(fld) {
              return _isAllowedDokumenSubfolder(fld && fld.nama, category);
            });
            const visibleCachedFiles = cachedObj.files.filter(function(f) {
              const sub = String((f && f.subfolder) || "").trim();
              return !sub || _isAllowedDokumenSubfolder(sub, category);
            });
            const filesWithAuth = visibleCachedFiles.map(function(f) {
              const isOwner = (f.nipPengunggah && String(f.nipPengunggah).trim() === String(effectiveActor).trim());
              return Object.assign({}, f, { bisaHapus: isAdmin || isOwner });
            });
            return {
              success: true,
              category: category,
              cached: true,
              folders: visibleCachedFolders,
              files: filesWithAuth
            };
          }
        }
      } catch(eCache) {}
    }

    const folderId = DOKUMEN_FOLDERS[category] || DOKUMEN_FOLDERS.sertifikat;
    const folder = DriveApp.getFolderById(folderId);
    const result = [];
    const foldersList = [];

    // Preload user map sekali (mencegah puluhan call SpreadsheetApp berulang)
    const userMap = _getUserMap();

    function processDriveFile(file, subfolderName) {
      if (!file || file.isTrashed()) return;

      const fileId = file.getId();
      const fileName = file.getName();
      let originalName = fileName;
      let uploaderNip = "";
      let uploaderName = "";
      let tanggalStr = "";

      // Prioritas 1: Ekstraksi NIP dari format nama file "NIP_NamaFile_Timestamp.ext"
      const match = fileName.match(/^(\d+)_(.+)_\d+(\.[a-zA-Z0-9]+)$/);
      if (match) {
        uploaderNip = match[1];
        originalName = match[2] + match[3];
      }

      // Prioritas 2: Baca deskripsi metadata JSON jika tersedia
      try {
        const descText = file.getDescription();
        if (descText && descText.trim().startsWith("{")) {
          const desc = JSON.parse(descText);
          if (desc.originalName) originalName = desc.originalName;
          if (desc.uploaderNip) uploaderNip = desc.uploaderNip;
          if (desc.uploaderName) uploaderName = desc.uploaderName;
          if (desc.uploadedAt) {
            tanggalStr = Utilities.formatDate(new Date(desc.uploadedAt), "Asia/Jakarta", "dd-MM-yyyy HH:mm");
          }
        }
      } catch(eDesc) {}

      if (!uploaderName && uploaderNip) {
        uploaderName = userMap[String(uploaderNip).trim()] || "";
      }

      if (!tanggalStr) {
        try {
          tanggalStr = Utilities.formatDate(file.getDateCreated(), "Asia/Jakarta", "dd-MM-yyyy HH:mm");
        } catch(eDate) {
          tanggalStr = "-";
        }
      }

      // Hitung ukuran file
      let sizeStr = "-";
      try {
        const bytes = file.getSize();
        if (bytes < 1024) sizeStr = bytes + " B";
        else if (bytes < 1024 * 1024) sizeStr = (bytes / 1024).toFixed(1) + " KB";
        else sizeStr = (bytes / (1024 * 1024)).toFixed(1) + " MB";
      } catch(eSize) {}

      // Ekstensi file
      let ext = "";
      const dotIdx = originalName.lastIndexOf(".");
      if (dotIdx !== -1) {
        ext = originalName.substring(dotIdx + 1).toLowerCase();
      }

      result.push({
        id: fileId,
        namaAsli: originalName,
        namaFile: fileName,
        subfolder: subfolderName || "",
        kategori: category,
        url: file.getUrl(),
        downloadUrl: "https://drive.google.com/uc?export=download&id=" + fileId,
        ext: ext,
        ukuran: sizeStr,
        tanggal: tanggalStr,
        nipPengunggah: uploaderNip || "-",
        namaPengunggah: uploaderName || "-"
      });
    }

    if (folder && !folder.isTrashed()) {
      // 1. Ambil berkas di root folder
      const files = folder.getFiles();
      while (files.hasNext()) {
        processDriveFile(files.next(), "");
      }

      // 2. Ambil berkas di subfolder (kedalaman 1 & kedalaman 2 jika bersarang)
      // Subfolder disembunyikan kecuali yang terdaftar pada DOKUMEN_ALLOWED_SUBFOLDERS
      try {
        const subfolders = folder.getFolders();
        while (subfolders.hasNext()) {
          const sub = subfolders.next();
          if (sub.isTrashed()) continue;
          const subName = sub.getName();
          if (!_isAllowedDokumenSubfolder(subName, category)) continue;
          const subId = sub.getId();
          const subUrl = sub.getUrl();
          let subCount = 0;
          const subFiles = sub.getFiles();
          while (subFiles.hasNext()) {
            processDriveFile(subFiles.next(), subName);
            subCount++;
          }

          // Periksa sub-subfolder (kedalaman 2) jika ada
          try {
            const nestedSubs = sub.getFolders();
            while (nestedSubs.hasNext()) {
              const nSub = nestedSubs.next();
              if (nSub.isTrashed()) continue;
              const nFiles = nSub.getFiles();
              while (nFiles.hasNext()) {
                processDriveFile(nFiles.next(), subName + " / " + nSub.getName());
                subCount++;
              }
            }
          } catch(eNested) {}

          foldersList.push({
            id: subId,
            nama: subName,
            url: subUrl,
            berkasCount: subCount
          });
        }
      } catch(eSub) {}
    }

    // Urutkan folders berdasarkan nama
    foldersList.sort(function(a, b) {
      return (a.nama || "").localeCompare(b.nama || "");
    });

    // Urutkan dokumen terbaru di atas
    result.sort(function(a, b) {
      return (b.namaFile || "").localeCompare(a.namaFile || "");
    });

    // Simpan ke CacheService (TTL 600 detik = 10 menit)
    try {
      const toCache = JSON.stringify({ folders: foldersList, files: result });
      if (toCache.length < 95000) {
        scriptCache.put(cacheKey, toCache, 600);
      }
    } catch(eSaveCache) {}

    // Sisipkan flag bisaHapus sesuai hak akses user saat ini
    const filesWithAuth = result.map(function(f) {
      const isOwner = (f.nipPengunggah && String(f.nipPengunggah).trim() === String(effectiveActor).trim());
      return Object.assign({}, f, { bisaHapus: isAdmin || isOwner });
    });

    return {
      success: true,
      category: category,
      cached: false,
      folders: foldersList,
      files: filesWithAuth
    };
  } catch(e) {
    return {
      success: false,
      category: categoryOrNip || "sertifikat",
      folders: [],
      files: []
    };
  }
}

function uploadDokumenToDrive(base64Data, originalFileName, actorNip, category) {
  try {
    if (!actorNip) {
      return { success: false, message: "Akses ditolak: NIP pengunggah tidak valid." };
    }
    if (!base64Data) {
      return { success: false, message: "Tidak ada data berkas yang dikirim." };
    }

    let type = 'application/octet-stream';
    let base64String = base64Data;
    if (base64Data.indexOf(',') !== -1) {
      const splitBase = base64Data.split(',');
      type = splitBase[0].split(';')[0].replace('data:', '');
      base64String = splitBase[1];
    }

    let ext = '';
    const safeOrigName = String(originalFileName || 'Dokumen').trim();
    const dotIdx = safeOrigName.lastIndexOf('.');
    let baseNameWithoutExt = safeOrigName;
    if (dotIdx !== -1) {
      ext = safeOrigName.substring(dotIdx);
      baseNameWithoutExt = safeOrigName.substring(0, dotIdx);
    }
    const cleanBaseName = baseNameWithoutExt.replace(/[^a-zA-Z0-9_\-\. ]/g, '_').replace(/\s+/g, '_');
    const driveFileName = actorNip + "_" + cleanBaseName + "_" + new Date().getTime() + ext;

    const targetCategory = (category === "spk_rkk") ? "spk_rkk" : "sertifikat";
    const targetFolderId = DOKUMEN_FOLDERS[targetCategory] || DOKUMEN_FOLDER_ID;
    const folder = DriveApp.getFolderById(targetFolderId);
    const byteCharacters = Utilities.base64Decode(base64String);
    const blob = Utilities.newBlob(byteCharacters, type, driveFileName);
    const file = folder.createFile(blob);

    try {
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch(shareErr) {}

    const uploaderName = _getUserName(actorNip);
    const descObj = {
      originalName: safeOrigName,
      uploaderNip: actorNip,
      uploaderName: uploaderName,
      uploadedAt: new Date().toISOString()
    };
    try {
      file.setDescription(JSON.stringify(descObj));
    } catch(eDesc) {}

    // Invalidate cache kategori target agar sinkron seketika
    _clearDokumenCache(targetCategory);

    return {
      success: true,
      message: "Dokumen \"" + safeOrigName + "\" berhasil disimpan ke Google Drive.",
      id: file.getId(),
      url: file.getUrl()
    };
  } catch(e) {
    return {
      success: false,
      message: "Gagal menyimpan dokumen: " + e.message
    };
  }
}

function hapusDokumenFromDrive(fileId, actorNip) {
  try {
    if (!actorNip) {
      return { success: false, message: "Akses ditolak: Sesi tidak valid." };
    }
    if (!fileId) {
      return { success: false, message: "ID Dokumen tidak valid." };
    }

    const file = DriveApp.getFileById(fileId);
    let uploaderNip = "";

    try {
      const descText = file.getDescription();
      if (descText && descText.trim().startsWith("{")) {
        const desc = JSON.parse(descText);
        uploaderNip = desc.uploaderNip || "";
      }
    } catch(e) {}

    if (!uploaderNip) {
      const match = file.getName().match(/^(\d+)_/);
      if (match) uploaderNip = match[1];
    }

    const isAdmin = _isAdminOrSuperAdmin(actorNip);
    const isOwner = (uploaderNip && String(uploaderNip).trim() === String(actorNip).trim());

    if (!isAdmin && !isOwner) {
      return { success: false, message: "Akses ditolak: Anda tidak memiliki wewenang untuk menghapus dokumen ini." };
    }

    file.setTrashed(true);

    // Invalidate seluruh cache dokumen agar sinkron seketika
    _clearDokumenCache();

    return { success: true, message: "Dokumen berhasil dihapus." };
  } catch(e) {
    return { success: false, message: "Gagal menghapus dokumen: " + e.message };
  }
}

// ==========================================
// PENGELOLAAN FILE LENGKAP (SUPER ADMIN ONLY)
// ==========================================
const FILE_LENGKAP_FOLDER_ID = "1WA2lVWwGQuKEsN5EBK8esZsVr5V_JGTX";

function getFileLengkapList(actorNip, forceRefresh) {
  try {
    if (!_isSuperAdmin(actorNip)) {
      return {
        success: false,
        message: "Akses ditolak: Menu File Lengkap hanya dapat diakses oleh Super Admin.",
        folders: [],
        files: []
      };
    }

    const cacheKey = "komper_filelengkap_v3";
    const scriptCache = CacheService.getScriptCache();
    if (!forceRefresh) {
      try {
        const cached = scriptCache.get(cacheKey);
        if (cached) {
          const cachedObj = JSON.parse(cached);
          if (cachedObj && Array.isArray(cachedObj.folders)) {
            return {
              success: true,
              category: "filelengkap",
              cached: true,
              parentFolderUrl: "https://drive.google.com/drive/folders/" + FILE_LENGKAP_FOLDER_ID + "?usp=drive_link",
              folders: cachedObj.folders,
              files: cachedObj.files || []
            };
          }
        }
      } catch(eCache) {}
    }

    const mainFolder = DriveApp.getFolderById(FILE_LENGKAP_FOLDER_ID);
    const userMap = _getUserMap();
    const allFolders = [];
    const allFiles = [];

    function processDriveFile(file, subfolderName, subfolderId) {
      if (!file || file.isTrashed()) return;

      const fileId = file.getId();
      const fileName = file.getName();
      let originalName = fileName;
      let uploaderNip = "";
      let uploaderName = "";
      let tanggalStr = "";

      const match = fileName.match(/^(\d+)_(.+)_\d+(\.[a-zA-Z0-9]+)$/);
      if (match) {
        uploaderNip = match[1];
        originalName = match[2] + match[3];
      }

      try {
        const descText = file.getDescription();
        if (descText && descText.trim().startsWith("{")) {
          const desc = JSON.parse(descText);
          if (desc.originalName) originalName = desc.originalName;
          if (desc.uploaderNip) uploaderNip = desc.uploaderNip;
          if (desc.uploaderName) uploaderName = desc.uploaderName;
          if (desc.uploadedAt) {
            tanggalStr = Utilities.formatDate(new Date(desc.uploadedAt), "Asia/Jakarta", "dd-MM-yyyy HH:mm");
          }
        }
      } catch(eDesc) {}

      if (!uploaderName && uploaderNip) {
        uploaderName = userMap[String(uploaderNip).trim()] || "";
      }

      if (!tanggalStr) {
        try {
          tanggalStr = Utilities.formatDate(file.getDateCreated(), "Asia/Jakarta", "dd-MM-yyyy HH:mm");
        } catch(eDate) {
          tanggalStr = "-";
        }
      }

      let sizeStr = "-";
      try {
        const bytes = file.getSize();
        if (bytes < 1024) sizeStr = bytes + " B";
        else if (bytes < 1024 * 1024) sizeStr = (bytes / 1024).toFixed(1) + " KB";
        else sizeStr = (bytes / (1024 * 1024)).toFixed(1) + " MB";
      } catch(eSize) {}

      let ext = "";
      const dotIdx = originalName.lastIndexOf(".");
      if (dotIdx !== -1) {
        ext = originalName.substring(dotIdx + 1).toLowerCase();
      }

      allFiles.push({
        id: fileId,
        namaAsli: originalName,
        namaFile: fileName,
        subfolder: subfolderName || "",
        subfolderId: subfolderId || "",
        kategori: "filelengkap",
        kategoriLabel: subfolderName || "Arsip",
        url: file.getUrl(),
        downloadUrl: "https://drive.google.com/uc?export=download&id=" + fileId,
        ext: ext,
        ukuran: sizeStr,
        tanggal: tanggalStr,
        nipPengunggah: uploaderNip || "-",
        namaPengunggah: uploaderName || "-",
        bisaHapus: true
      });
    }

    if (mainFolder && !mainFolder.isTrashed()) {
      // 1. Ambil berkas langsung di root folder (jika ada)
      const rootFiles = mainFolder.getFiles();
      while (rootFiles.hasNext()) {
        processDriveFile(rootFiles.next(), "ROOT", mainFolder.getId());
      }

      // 2. Ambil seluruh subfolder tingkat 1
      const subfolders = mainFolder.getFolders();
      while (subfolders.hasNext()) {
        const sub = subfolders.next();
        if (sub.isTrashed()) continue;
        const subName = sub.getName();
        const subId = sub.getId();
        const subUrl = sub.getUrl();
        let subCount = 0;

        const sFiles = sub.getFiles();
        while (sFiles.hasNext()) {
          processDriveFile(sFiles.next(), subName, subId);
          subCount++;
        }

        // Cek sub-subfolder tingkat 2 jika ada
        try {
          const nestedSubs = sub.getFolders();
          while (nestedSubs.hasNext()) {
            const nSub = nestedSubs.next();
            if (nSub.isTrashed()) continue;
            const nFiles = nSub.getFiles();
            while (nFiles.hasNext()) {
              processDriveFile(nFiles.next(), subName + " / " + nSub.getName(), nSub.getId());
              subCount++;
            }
          }
        } catch(eNested) {}

        allFolders.push({
          id: subId,
          nama: subName,
          url: subUrl,
          berkasCount: subCount
        });
      }
    }

    // Urutkan subfolder secara alfabetis (@SLIDESHOW, BTCLS, dst)
    allFolders.sort(function(a, b) {
      return (a.nama || "").localeCompare(b.nama || "");
    });

    // Urutkan berkas terbaru di atas
    allFiles.sort(function(a, b) {
      return (b.namaFile || "").localeCompare(a.namaFile || "");
    });

    // Simpan ke CacheService (TTL 600 detik = 10 menit)
    try {
      const toCache = JSON.stringify({ folders: allFolders, files: allFiles });
      if (toCache.length < 95000) {
        scriptCache.put(cacheKey, toCache, 600);
      }
    } catch(eSaveCache) {}

    return {
      success: true,
      category: "filelengkap",
      cached: false,
      parentFolderUrl: "https://drive.google.com/drive/folders/" + FILE_LENGKAP_FOLDER_ID + "?usp=drive_link",
      folders: allFolders,
      files: allFiles
    };
  } catch(e) {
    return {
      success: false,
      message: "Gagal memuat file lengkap: " + e.message,
      folders: [],
      files: []
    };
  }
}



