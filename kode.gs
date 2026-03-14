// Fungsi untuk menyimpan hasil absen
function doPost(e) {
  var data = JSON.parse(e.postData.contents);
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('Data_Absensi');
  
  sheet.appendRow([new Date(), data.nama, data.jabatan, data.status, data.lokasi, data.foto]);
  return ContentService.createTextOutput("Sukses").setMimeType(ContentService.MimeType.TEXT);
}

// Fungsi untuk mengambil data perangkat desa untuk dicocokkan di Vercel
function getDatabasePerangkat() {
  var data = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Data_Perangkat').getDataRange().getValues();
  data.shift(); // hapus header
  return data;
}

// Fungsi REKAP BULANAN (Jalankan sebulan sekali atau via tombol)
function buatRekapBulanan() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sAbsen = ss.getSheetByName('Data_Absensi');
  var sRekap = ss.getSheetByName('Rekap_Bulanan');
  
  sRekap.clear();
  sRekap.appendRow(['Nama Perangkat', 'Hadir', 'Ijin', 'Tugas Luar']);
  
  var dataAbsen = sAbsen.getDataRange().getValues();
  var dataPerangkat = ss.getSheetByName('Data_Perangkat').getDataRange().getValues();
  
  for (var i = 1; i < dataPerangkat.length; i++) {
    var nama = dataPerangkat[i][0];
    var hadir = 0, ijin = 0, tugas = 0;
    
    for (var j = 1; j < dataAbsen.length; j++) {
      if (dataAbsen[j][1] == nama) {
        if (dataAbsen[j][3] == 'HADIR') hadir++;
        if (dataAbsen[j][3] == 'IJIN') ijin++;
        if (dataAbsen[j][3] == 'TUGAS LUAR') tugas++;
      }
    }
    sRekap.appendRow([nama, hadir, ijin, tugas]);
  }
}

function simpanPerangkatBaru(obj) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName('Data_Perangkat');
  
  // Simpan Nama, Jabatan, dan Descriptor (Kode Wajah)
  sheet.appendRow([
    obj.nama, 
    obj.jabatan, 
    obj.descriptor
  ]);
  
  return "Data " + obj.nama + " berhasil didaftarkan!";
}