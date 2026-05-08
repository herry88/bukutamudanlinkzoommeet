function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('Daftar Hadir LKS 2026')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function submitData(type, data) {
  try {
    const ss = SpreadsheetApp.openById('1ONZZ6YYd9EnRe5qihjF3J3aVB2DSl0RpI_LnKngQR5c');
    let sheetName = type === 'peserta' ? 'Peserta' : 'Pembimbing';
    let sheet = ss.getSheetByName(sheetName);
    
    // Jika sheet belum ada, buat baru
    if (!sheet) {
      sheet = ss.insertSheet(sheetName);
      // Set header berdasarkan tipe
      if (type === 'peserta') {
        sheet.getRange(1, 1, 1, 7).setValues([['NIS', 'NAMA', 'KELAS', 'NOWA', 'NAMASEKOLAH', 'KETERANGAN', 'WAKTU_HADIR']]);
      } else {
        sheet.getRange(1, 1, 1, 6).setValues([['NIP', 'NAMA', 'NAMASEKOLAH', 'JABATAN', 'KETERANGAN', 'WAKTU_HADIR']]);
      }
      sheet.getRange(1, 1, 1, sheet.getLastColumn()).setFontWeight('bold');
    }
    
    const timestamp = new Date();
    let rowData = [];
    
    if (type === 'peserta') {
      rowData = [
        data.nis,
        data.nama,
        data.kelas,
        data.nowa,
        data.namasekolah,
        data.keterangan,
        timestamp
      ];
    } else {
      rowData = [
        data.nip,
        data.nama,
        data.namasekolah,
        data.jabatan,
        data.keterangan,
        timestamp
      ];
    }
    
    sheet.appendRow(rowData);
    return { success: true, message: 'Data berhasil disimpan.' };
  } catch (error) {
    return { success: false, message: 'Gagal menyimpan data: ' + error.toString() };
  }
}

function getData() {
  try {
    const ss = SpreadsheetApp.openById('1ONZZ6YYd9EnRe5qihjF3J3aVB2DSl0RpI_LnKngQR5c');
    
    let result = {
      peserta: [],
      pembimbing: []
    };
    
    // Ambil data Peserta
    const sheetPeserta = ss.getSheetByName('Peserta');
    if (sheetPeserta) {
      const data = sheetPeserta.getDataRange().getValues();
      if (data.length > 1) {
        result.peserta = data.slice(1).map(row => {
          if (row[6] instanceof Date) {
            row[6] = Utilities.formatDate(row[6], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
          }
          return row;
        });
      }
    }
    
    // Ambil data Pembimbing
    const sheetPembimbing = ss.getSheetByName('Pembimbing');
    if (sheetPembimbing) {
      const data = sheetPembimbing.getDataRange().getValues();
      if (data.length > 1) {
        result.pembimbing = data.slice(1).map(row => {
          if (row[5] instanceof Date) {
            row[5] = Utilities.formatDate(row[5], Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
          }
          return row;
        });
      }
    }
    
    return { success: true, data: result };
  } catch (error) {
    return { success: false, message: 'Gagal mengambil data: ' + error.toString() };
  }
}
