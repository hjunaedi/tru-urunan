/* #T:P01 */
/**
 * Tru Urunan v1.0.0 — Google Apps Script Backend Proxy
 * Author: Tru Dev (trudev) | https://pointru.com
 * Acara: Peringatan Isra Mi'raj / Rajaban Ponpes Raudhatut Thalibin
 *
 * PETUNJUK KEAMANAN:
 * 1. Simpan TRU_APP_SECRET di Project Settings > Script Properties (Key: TRU_APP_SECRET)
 *    atau ubah nilai fallback di bawah sebelum Deploy Web App.
 * 2. Deploy sebagai Web App: Execute as "Me", Who has access "Anyone".
 */

var TRU_FALLBACK_SECRET = 'tru_rajaban_2026_rt';

var SHEET_SUHUN = 'Data_Urunan_Suhun';
var SHEET_DONATUR = 'Data_Donatur';
var SHEET_KAS = 'Buku_Kas_Panitia';
var SHEET_LOG = 'Log_Idempotency';

function tru_get_secret() {
  var props = PropertiesService.getScriptProperties();
  var propSecret = props.getProperty('TRU_APP_SECRET');
  return propSecret && propSecret.trim() !== '' ? propSecret.trim() : TRU_FALLBACK_SECRET;
}

function tru_json_output(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  var params = (e && e.parameter) ? e.parameter : {};
  var action = String(params.action || '');
  var callback = String(params.callback || '').replace(/[^a-zA-Z0-9_$.]/g, '');

  if (action === 'publicReport') {
    tru_ensure_sheets();
    var reportPayload = {
      status: 'success',
      generated_at: new Date().toISOString(),
      data: tru_build_public_report()
    };
    return tru_jsonp_or_json(reportPayload, callback);
  }

  return tru_jsonp_or_json({
    status: 'ok',
    app: 'Tru Urunan Backend Proxy',
    version: '1.0.0',
    message: 'Gunakan action=publicReport pada GET atau metode POST dengan token sah.'
  }, callback);
}

function tru_jsonp_or_json(obj, callback) {
  var jsonStr = JSON.stringify(obj);
  if (callback) {
    return ContentService
      .createTextOutput(callback + '(' + jsonStr + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(jsonStr)
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Menyusun laporan publik 6 kolom dengan sensor nama otomatis (***)
 * Kolom: Nomor, Tanggal, Keterangan, Pemasukan, Pengeluaran, Saldo
 */
function tru_build_public_report() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var entries = [];

  // 1. Pemasukan dari Urunan Wali Santri (Nama Wali & Santri disensor ***)
  var suhunRows = tru_sheet_to_objects(ss.getSheetByName(SHEET_SUHUN));
  suhunRows.forEach(function (r) {
    var nom = Number(r.Nominal_Dibayar) || 0;
    if (nom > 0) {
      var jmlSantri = Number(r.Jumlah_Santri) || 1;
      var via = r.Perantara_Setor ? ' - ' + String(r.Perantara_Setor) : '';
      entries.push({
        tanggal: String(r.Tanggal_Setor || ''),
        keterangan: 'Urunan Suhun: *** (' + jmlSantri + ' Santri)' + via,
        pemasukan: nom,
        pengeluaran: 0
      });
    }
  });

  // 2. Pemasukan dari Donatur Sukarela (Nama Donatur disensor ***)
  var donaturRows = tru_sheet_to_objects(ss.getSheetByName(SHEET_DONATUR));
  donaturRows.forEach(function (r) {
    var nom = Number(r.Nominal) || 0;
    if (nom > 0) {
      var pos = r.Peruntukan ? ' [' + String(r.Peruntukan) + ']' : '';
      entries.push({
        tanggal: String(r.Tanggal || ''),
        keterangan: 'Donatur: ***' + pos,
        pemasukan: nom,
        pengeluaran: 0
      });
    }
  });

  // 3. Mutasi Buku Kas Panitia (Pemasukan Lain & Pengeluaran)
  var kasRows = tru_sheet_to_objects(ss.getSheetByName(SHEET_KAS));
  kasRows.forEach(function (r) {
    var nom = Number(r.Nominal) || 0;
    if (nom > 0) {
      var isMasuk = String(r.Jenis || '') === 'Pemasukan';
      var kat = r.Kategori ? '[' + String(r.Kategori) + '] ' : '';
      entries.push({
        tanggal: String(r.Tanggal || ''),
        keterangan: kat + String(r.Uraian || ''),
        pemasukan: isMasuk ? nom : 0,
        pengeluaran: isMasuk ? 0 : nom
      });
    }
  });

  // Urutkan kronologis berdasarkan tanggal
  entries.sort(function (a, b) {
    return String(a.tanggal).localeCompare(String(b.tanggal));
  });

  var runningSaldo = 0;
  var totalMasuk = 0;
  var totalKeluar = 0;

  var rows = entries.map(function (item, idx) {
    runningSaldo += item.pemasukan - item.pengeluaran;
    totalMasuk += item.pemasukan;
    totalKeluar += item.pengeluaran;

    return {
      nomor: idx + 1,
      tanggal: item.tanggal || '-',
      keterangan: item.keterangan,
      pemasukan: item.pemasukan,
      pengeluaran: item.pengeluaran,
      saldo: runningSaldo
    };
  });

  return {
    rows: rows,
    totalMasuk: totalMasuk,
    totalKeluar: totalKeluar,
    saldoAkhir: runningSaldo
  };
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    if (!e || !e.postData || !e.postData.contents) {
      return tru_json_output({ status: 'error', message: 'Payload kosong.' });
    }

    var body = JSON.parse(e.postData.contents);
    var expectedToken = tru_get_secret();

    if (!body.token || String(body.token).trim() !== expectedToken) {
      return tru_json_output({ status: 'unauthorized', message: 'Token rahasia tidak valid.' });
    }

    tru_ensure_sheets();

    var action = String(body.action || '');

    if (action === 'syncMutation') {
      return tru_handle_mutation(body);
    }

    if (action === 'fullBackupAndPull') {
      return tru_handle_backup_and_pull(body);
    }

    if (action === 'pullAll') {
      return tru_json_output({
        status: 'success',
        data: tru_read_all_data()
      });
    }

    return tru_json_output({ status: 'error', message: 'Action tidak dikenali: ' + action });
  } catch (err) {
    return tru_json_output({ status: 'error', message: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function tru_ensure_sheets() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var specs = [
    {
      name: SHEET_SUHUN,
      headers: [
        'ID', 'Nama_Wali_Suhun', 'Daftar_Santri', 'Jumlah_Santri', 'Kampung_RT',
        'Nominal_Dibayar', 'Jumlah_Pipiti', 'Status_Pipiti', 'Perantara_Setor',
        'Is_Keringanan', 'Tanggal_Setor', 'Catatan', 'Updated_At'
      ]
    },
    {
      name: SHEET_DONATUR,
      headers: [
        'ID', 'Nama_Donatur', 'Peruntukan', 'Nominal', 'Tanggal', 'Perantara', 'Keterangan', 'Updated_At'
      ]
    },
    {
      name: SHEET_KAS,
      headers: [
        'ID', 'Tanggal', 'Jenis', 'Kategori', 'Nominal', 'Uraian', 'Penanggung_Jawab', 'Updated_At'
      ]
    },
    {
      name: SHEET_LOG,
      headers: ['Idempotency_Key', 'Entity', 'Operation', 'Processed_At']
    }
  ];

  specs.forEach(function (spec) {
    var sheet = ss.getSheetByName(spec.name);
    if (!sheet) {
      sheet = ss.insertSheet(spec.name);
      sheet.appendRow(spec.headers);
      sheet.getRange(1, 1, 1, spec.headers.length).setFontWeight('bold').setBackground('#E9F5EE');
      sheet.setFrozenRows(1);
    }
  });
}

function tru_is_duplicate_key(key) {
  if (!key) return false;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName(SHEET_LOG);
  var lastRow = logSheet.getLastRow();
  if (lastRow < 2) return false;

  var values = logSheet.getRange(2, 1, lastRow - 1, 1).getValues();
  for (var i = values.length - 1; i >= 0; i--) {
    if (String(values[i][0]) === String(key)) {
      return true;
    }
  }
  return false;
}

function tru_record_idempotency(key, entity, operation) {
  if (!key) return;
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var logSheet = ss.getSheetByName(SHEET_LOG);
  logSheet.appendRow([String(key), String(entity), String(operation), new Date().toISOString()]);
}

function tru_handle_mutation(body) {
  var key = body.idempotency_key || '';
  var entity = String(body.entity || '');
  var operation = String(body.operation || 'upsert');
  var rec = body.record || {};

  // Cek idempotensi hanya untuk operasi tulis baru yang menyertakan updated_at sama
  var compositeKey = key + ':' + operation + ':' + (rec.updated_at || '');
  if (tru_is_duplicate_key(compositeKey)) {
    return tru_json_output({ status: 'success', duplicate_skipped: true });
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  if (entity === 'suhun') {
    var rowValues = [
      rec.id || '',
      rec.nama_wali || '',
      rec.daftar_santri || '',
      Number(rec.jumlah_santri) || 1,
      rec.kampung || '',
      Number(rec.nominal_dibayar) || 0,
      Number(rec.jumlah_pipiti) || 0,
      rec.status_pipiti || 'Belum',
      rec.perantara_setor || 'Langsung ke Bendahara',
      rec.is_keringanan ? 'YA' : 'TIDAK',
      rec.tanggal_setor || '',
      rec.catatan || '',
      rec.updated_at || new Date().toISOString()
    ];
    tru_upsert_or_delete_row(ss.getSheetByName(SHEET_SUHUN), rec.id, operation, rowValues);
  } else if (entity === 'donatur') {
    var donaturValues = [
      rec.id || '',
      rec.nama_donatur || '',
      rec.peruntukan || 'Umum / Bebas Panitia',
      Number(rec.nominal) || 0,
      rec.tanggal || '',
      rec.perantara || 'Langsung ke Bendahara',
      rec.keterangan || '',
      rec.updated_at || new Date().toISOString()
    ];
    tru_upsert_or_delete_row(ss.getSheetByName(SHEET_DONATUR), rec.id, operation, donaturValues);
  } else if (entity === 'kas') {
    var kasValues = [
      rec.id || '',
      rec.tanggal || '',
      rec.jenis || 'Pengeluaran',
      rec.kategori || 'Lain-lain',
      Number(rec.nominal) || 0,
      rec.uraian || '',
      rec.penanggung_jawab || '',
      rec.updated_at || new Date().toISOString()
    ];
    tru_upsert_or_delete_row(ss.getSheetByName(SHEET_KAS), rec.id, operation, kasValues);
  }

  tru_record_idempotency(compositeKey, entity, operation);
  return tru_json_output({ status: 'success', id: rec.id });
}

function tru_upsert_or_delete_row(sheet, id, operation, rowValues) {
  if (!sheet || !id) return;
  var lastRow = sheet.getLastRow();
  var foundRow = -1;

  if (lastRow >= 2) {
    var ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
    for (var i = 0; i < ids.length; i++) {
      if (String(ids[i][0]) === String(id)) {
        foundRow = i + 2;
        break;
      }
    }
  }

  if (operation === 'delete') {
    if (foundRow > 0) {
      sheet.deleteRow(foundRow);
    }
    return;
  }

  if (foundRow > 0) {
    sheet.getRange(foundRow, 1, 1, rowValues.length).setValues([rowValues]);
  } else {
    sheet.appendRow(rowValues);
  }
}

function tru_handle_backup_and_pull(body) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (body.create_archive) {
    var stamp = Utilities.formatDate(new Date(), 'Asia/Jakarta', 'yyyyMMdd_HHmm');
    var backupName = 'Backup_Rajaban_' + stamp;
    var existing = ss.getSheetByName(backupName);
    if (!existing) {
      var suhunSheet = ss.getSheetByName(SHEET_SUHUN);
      var copySheet = suhunSheet.copyTo(ss);
      copySheet.setName(backupName);
    }
  }

  return tru_json_output({
    status: 'success',
    backed_up_at: new Date().toISOString(),
    data: tru_read_all_data()
  });
}

function tru_read_all_data() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var suhunRows = tru_sheet_to_objects(ss.getSheetByName(SHEET_SUHUN));
  var suhunList = suhunRows.map(function (r) {
    return {
      id: String(r.ID || ''),
      nama_wali: String(r.Nama_Wali_Suhun || ''),
      daftar_santri: String(r.Daftar_Santri || ''),
      jumlah_santri: Number(r.Jumlah_Santri) || 1,
      kampung: String(r.Kampung_RT || ''),
      nominal_dibayar: Number(r.Nominal_Dibayar) || 0,
      jumlah_pipiti: Number(r.Jumlah_Pipiti) || 0,
      status_pipiti: String(r.Status_Pipiti || 'Belum'),
      perantara_setor: String(r.Perantara_Setor || 'Langsung ke Bendahara'),
      is_keringanan: String(r.Is_Keringanan || '') === 'YA',
      tanggal_setor: String(r.Tanggal_Setor || ''),
      catatan: String(r.Catatan || ''),
      sync_status: 'synced',
      updated_at: String(r.Updated_At || '')
    };
  });

  var donaturRows = tru_sheet_to_objects(ss.getSheetByName(SHEET_DONATUR));
  var donaturList = donaturRows.map(function (r) {
    return {
      id: String(r.ID || ''),
      nama_donatur: String(r.Nama_Donatur || ''),
      peruntukan: String(r.Peruntukan || 'Umum / Bebas Panitia'),
      nominal: Number(r.Nominal) || 0,
      tanggal: String(r.Tanggal || ''),
      perantara: String(r.Perantara || 'Langsung ke Bendahara'),
      keterangan: String(r.Keterangan || ''),
      sync_status: 'synced',
      updated_at: String(r.Updated_At || '')
    };
  });

  var kasRows = tru_sheet_to_objects(ss.getSheetByName(SHEET_KAS));
  var kasList = kasRows.map(function (r) {
    return {
      id: String(r.ID || ''),
      tanggal: String(r.Tanggal || ''),
      jenis: String(r.Jenis || 'Pengeluaran'),
      kategori: String(r.Kategori || 'Lain-lain'),
      nominal: Number(r.Nominal) || 0,
      uraian: String(r.Uraian || ''),
      penanggung_jawab: String(r.Penanggung_Jawab || ''),
      sync_status: 'synced',
      updated_at: String(r.Updated_At || '')
    };
  });

  return {
    suhun: suhunList,
    donatur: donaturList,
    kas: kasList
  };
}

function tru_sheet_to_objects(sheet) {
  if (!sheet) return [];
  var lastRow = sheet.getLastRow();
  var lastCol = sheet.getLastColumn();
  if (lastRow < 2 || lastCol < 1) return [];

  var headers = sheet.getRange(1, 1, 1, lastCol).getValues()[0];
  var rows = sheet.getRange(2, 1, lastRow - 1, lastCol).getValues();

  return rows.map(function (row) {
    var obj = {};
    headers.forEach(function (h, idx) {
      obj[String(h)] = row[idx];
    });
    return obj;
  });
}
/* /#T:P01 */
