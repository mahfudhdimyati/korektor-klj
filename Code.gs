function doPost(e) {
  try {
    var payload = JSON.parse(e.postData.contents);
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var action = payload.action || 'save_scores';
    var timestamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'dd/MM/yyyy HH:mm:ss');

    // =========================================================================
    // 1. PENCATATAN PENGGUNA BARU (GERBANG LAPISAN 2: NAMA & MADRASAH)
    // =========================================================================
    if (action === 'register_user') {
      var userSheet = getOrCreateUserSheet_(ss);
      var namaGuru = (payload.teacherName || '-').toString().trim();
      var madrasah = (payload.schoolName || '-').toString().trim();
      var deviceInfo = (payload.deviceInfo || '-').toString().trim();

      var lastRow = userSheet.getLastRow();
      var isDuplicate = false;
      if (lastRow > 1) {
        var existing = userSheet.getRange(2, 2, lastRow - 1, 2).getValues();
        for (var i = 0; i < existing.length; i++) {
          if (
            existing[i][0].toString().toLowerCase() === namaGuru.toLowerCase() &&
            existing[i][1].toString().toLowerCase() === madrasah.toLowerCase()
          ) {
            isDuplicate = true;
            userSheet.getRange(i + 2, 4).setValue(timestamp);
            break;
          }
        }
      }

      if (!isDuplicate) {
        userSheet.appendRow([timestamp, namaGuru, madrasah, timestamp, deviceInfo]);
      }

      return jsonResponse_({ status: 'success', action: 'register_user' });
    }

    // Pastikan 3 Tab Utama Selalu Siap
    var masterSheet = getOrCreateMasterSheet_(ss);
    var dashSheet = getOrCreateDashboardSheet_(ss);

    // =========================================================================
    // 2. INISIALISASI KELAS & MAPEL BARU KE DROPDOWN DASHBOARD
    // =========================================================================
    if (action === 'init_class_mapel') {
      var kelasBaru = (payload.classInfo || '').toString().trim().toUpperCase();
      var mapelBaru = (payload.subjectName || '').toString().trim().toUpperCase();
      var kkmBaru = Number(payload.kkm) || 75;

      registerClassMapelOption_(dashSheet, kelasBaru, mapelBaru, kkmBaru);
      return jsonResponse_({ status: 'success', action: 'init_class_mapel' });
    }

    // =========================================================================
    // 3. SIMPAN REKAP NILAI SISWA KE MASTER_DATA (APPEND-ONLY)
    // =========================================================================
    var examName = (payload.examName || 'Asesmen').toString().trim();
    var mapel = (payload.subjectName || 'UMUM').toString().trim().toUpperCase();
    var kelasGlobal = (payload.classInfo || 'SEMUA').toString().trim().toUpperCase();
    var kkm = Number(payload.kkm) || 75;
    var records = payload.records || [];

    if (records.length === 0) {
      return jsonResponse_({ status: 'error', message: 'Data nilai kosong' });
    }

    var rowsToAppend = [];
    var uniqueClasses = {};

    records.forEach(function (r) {
      var kelasSiswa = (r.kelas && r.kelas !== '-' ? r.kelas : kelasGlobal).toString().trim().toUpperCase();
      uniqueClasses[kelasSiswa] = true;

      var finalScore = Number(r.finalScore) || 0;
      var status = finalScore >= kkm ? 'TUNTAS' : 'REMEDIAL';
      var jwbList = Array.isArray(r.jawabanList) ? r.jawabanList : [];
      var benarFlags = Array.isArray(r.benarFlags) ? r.benarFlags : [];

      var row = [
        timestamp,
        examName,
        kelasSiswa,
        mapel,
        r.nomor_peserta || '-',
        r.nama_siswa || '-',
        Number(r.correct) || 0,
        Number(r.wrong) || 0,
        Number(r.empty) || 0,
        Number(r.pgScore) || 0,
        Number(r.essayScore) || 0,
        finalScore,
        kkm,
        status
      ];

      for (var q = 0; q < 60; q++) {
        row.push(benarFlags[q] === 1 ? 1 : (q < jwbList.length ? 0 : ''));
      }
      row.push(jwbList.join(','));

      rowsToAppend.push(row);
    });

    var startRow = masterSheet.getLastRow() + 1;
    masterSheet.getRange(startRow, 1, rowsToAppend.length, rowsToAppend[0].length).setValues(rowsToAppend);

    Object.keys(uniqueClasses).forEach(function (kls) {
      registerClassMapelOption_(dashSheet, kls, mapel, kkm);
    });

    return jsonResponse_({ status: 'success', inserted: rowsToAppend.length });
  } catch (err) {
    return jsonResponse_({ status: 'error', message: err.toString() });
  }
}

function getOrCreateUserSheet_(ss) {
  var sheet = ss.getSheetByName('DAFTAR_PENGGUNA');
  if (!sheet) {
    sheet = ss.insertSheet('DAFTAR_PENGGUNA');
    sheet.appendRow(['Waktu Daftar Pertama', 'Nama Guru', 'Asal Madrasah / Sekolah', 'Akses Terakhir', 'Perangkat']);
    sheet.getRange('A1:E1').setFontWeight('bold').setBackground('#065f46').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
    sheet.autoResizeColumns(1, 5);
  }
  return sheet;
}

function getOrCreateMasterSheet_(ss) {
  var sheet = ss.getSheetByName('MASTER_DATA');
  if (!sheet) {
    sheet = ss.insertSheet('MASTER_DATA');
    var headers = [
      'Waktu Kirim', 'Judul Ujian', 'Kelas', 'Mata Pelajaran', 'No. Peserta',
      'Nama Siswa', 'Benar', 'Salah', 'Kosong', 'Skor PG', 'Skor Uraian',
      'Nilai Akhir', 'KKM', 'Status'
    ];
    for (var q = 1; q <= 60; q++) {
      headers.push('B' + q);
    }
    headers.push('Rincian Jawaban');
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function getOrCreateDashboardSheet_(ss) {
  var sheet = ss.getSheetByName('DASHBOARD_ANALISIS');
  if (!sheet) {
    sheet = ss.insertSheet('DASHBOARD_ANALISIS');

    sheet.getRange('A1').setValue('DASHBOARD REKAP NILAI, ANALISIS BUTIR SOAL & REMEDIAL').setFontSize(14).setFontWeight('bold').setFontColor('#065f46');
    sheet.getRange('A2').setValue('Pilih Kelas & Mata Pelajaran pada sel kuning di bawah; seluruh tabel otomatis menyesuaikan.').setFontStyle('italic').setFontColor('#475569');

    sheet.getRange('A4').setValue('PILIH KELAS:').setFontWeight('bold');
    sheet.getRange('B4').setValue('VIII').setBackground('#fef08a').setFontWeight('bold').setBorder(true, true, true, true, false, false);

    sheet.getRange('D4').setValue('PILIH MAPEL:').setFontWeight('bold');
    sheet.getRange('E4').setValue('INFORMATIKA').setBackground('#fef08a').setFontWeight('bold').setBorder(true, true, true, true, false, false);

    sheet.getRange('G4').setValue('KKM AKTIF:').setFontWeight('bold');
    sheet.getRange('H4').setValue(75).setBackground('#fef08a').setFontWeight('bold').setBorder(true, true, true, true, false, false);

    sheet.getRange('Z1').setValue('DAFTAR_KELAS').setFontWeight('bold');
    sheet.getRange('AA1').setValue('DAFTAR_MAPEL').setFontWeight('bold');
    sheet.getRange('Z2').setValue('VIII');
    sheet.getRange('AA2').setValue('INFORMATIKA');

    var ruleKelas = SpreadsheetApp.newDataValidation().requireValueInRange(sheet.getRange('Z2:Z100'), true).build();
    var ruleMapel = SpreadsheetApp.newDataValidation().requireValueInRange(sheet.getRange('AA2:AA100'), true).build();
    sheet.getRange('B4').setDataValidation(ruleKelas);
    sheet.getRange('E4').setDataValidation(ruleMapel);

    sheet.getRange('A6').setValue('1. REKAP NILAI SISWA').setFontWeight('bold').setFontSize(11);
    var rekapHeaders = ['No. Peserta', 'Nama Siswa', 'Benar', 'Salah', 'Kosong', 'Skor PG', 'Uraian', 'Nilai Akhir', 'Status'];
    sheet.getRange('A7:I7').setValues([rekapHeaders]).setFontWeight('bold').setBackground('#0f766e').setFontColor('#ffffff');
    sheet.getRange('A8').setFormula(
      '=IFERROR(QUERY(MASTER_DATA!C2:N; "SELECT E, F, G, H, I, J, K, L, N WHERE C = \'"&B4&"\' AND D = \'"&E4&"\' ORDER BY F ASC"; 0); "Belum ada data untuk Kelas & Mapel ini")'
    );

    sheet.getRange('K6').setValue('2. DAFTAR SISWA REMEDIAL (Nilai < KKM)').setFontWeight('bold').setFontSize(11).setFontColor('#b91c1c');
    var remHeaders = ['No. Peserta', 'Nama Siswa', 'Nilai Akhir', 'Kurang Poin'];
    sheet.getRange('K7:N7').setValues([remHeaders]).setFontWeight('bold').setBackground('#b91c1c').setFontColor('#ffffff');
    sheet.getRange('K8').setFormula(
      '=IFERROR(QUERY(MASTER_DATA!C2:N; "SELECT E, F, L, ("&H4&" - L) WHERE C = \'"&B4&"\' AND D = \'"&E4&"\' AND L < "&H4&" ORDER BY L ASC"; 0); "Semua siswa tuntas")'
    );

    sheet.getRange('P6').setValue('3. ANALISIS BUTIR SOAL (No. 1 - 60)').setFontWeight('bold').setFontSize(11).setFontColor('#1d4ed8');
    var anHeaders = ['No. Soal', 'Jml Benar', 'Jml Peserta', 'Daya Serap (%)', 'Kategori'];
    sheet.getRange('P7:T7').setValues([anHeaders]).setFontWeight('bold').setBackground('#1d4ed8').setFontColor('#ffffff');

    var anFormulas = [];
    for (var q = 1; q <= 60; q++) {
      var colLetter = columnToLetter_(14 + q);
      var rIdx = 7 + q;
      var fBenar = '=COUNTIFS(MASTER_DATA!$C$2:$C; $B$4; MASTER_DATA!$D$2:$D; $E$4; MASTER_DATA!$' + colLetter + '$2:$' + colLetter + '; 1)';
      var fPeserta = '=COUNTIFS(MASTER_DATA!$C$2:$C; $B$4; MASTER_DATA!$D$2:$D; $E$4; MASTER_DATA!$' + colLetter + '$2:$' + colLetter + '; "<>")';
      var fPersen = '=IF(R' + rIdx + '=0; 0; ROUND((Q' + rIdx + '/R' + rIdx + ')*100; 0))';
      var fKat = '=IF(R' + rIdx + '=0; "-"; IF(S' + rIdx + '>70; "Mudah"; IF(S' + rIdx + '>=30; "Sedang"; "Sulit / Evaluasi")))';
      anFormulas.push(['Soal ' + q, fBenar, fPeserta, fPersen, fKat]);
    }
    sheet.getRange(8, 16, 60, 5).setValues(anFormulas);
    sheet.autoResizeColumns(1, 20);
  }
  return sheet;
}

function registerClassMapelOption_(dashSheet, kelas, mapel, kkm) {
  if (kelas) {
    var kValues = dashSheet.getRange('Z2:Z100').getValues().flat().filter(String);
    if (kValues.indexOf(kelas) === -1) {
      dashSheet.getRange(kValues.length + 2, 26).setValue(kelas);
    }
    dashSheet.getRange('B4').setValue(kelas);
  }
  if (mapel) {
    var mValues = dashSheet.getRange('AA2:AA100').getValues().flat().filter(String);
    if (mValues.indexOf(mapel) === -1) {
      dashSheet.getRange(mValues.length + 2, 27).setValue(mapel);
    }
    dashSheet.getRange('E4').setValue(mapel);
  }
  if (kkm) {
    dashSheet.getRange('H4').setValue(kkm);
  }
}

function columnToLetter_(column) {
  var temp, letter = '';
  while (column > 0) {
    temp = (column - 1) % 26;
    letter = String.fromCharCode(temp + 65) + letter;
    column = (column - temp - 1) / 26;
  }
  return letter;
}

function jsonResponse_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
