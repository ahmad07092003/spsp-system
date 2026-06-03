// ==========================================
//        KODE.GS - SISTEM FINAL (MASTER BMN)
// ==========================================

const ID_DB_ALAT_BAHAN = "1OETelgAEjCW9YzBDFl7WALwSFgce9tYOLKPqqpHcuuI"; 
const ID_DB_BMN = "14dXo7H6VDyFUjWClCeQ-heFDCylnrkAHNp0jfdUNl0I"; 
const ID_FOLDER_PDF = "158VxAr9yTMRynmFdwicrYXCRGmKBR38B"; 

function doGet(e) {
  return HtmlService.createTemplateFromFile('Index')
      .evaluate()
      .setTitle('SIMANTAP - BBPVP Bekasi') // <--- Menjadi seperti ini
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

// ==========================================
//    KELOMPOK 1: INVENTARIS ALAT (File 1)
// ==========================================

function getDataPeralatan() {
  try {
    const sheet = SpreadsheetApp.openById(ID_DB_ALAT_BAHAN).getSheetByName("DataPeralatan");
    if (!sheet || sheet.getLastRow() < 2) return [];
    const range = sheet.getDataRange();
    const values = range.getDisplayValues();
    if (values.length > 1) {
      return values.slice(1).map(row => {
        while(row.length < 15) row.push(""); 
        return row.slice(0, 15);
      });
    }
    return [];
  } catch (e) { return []; }
}

function simpanMasterAlat(form) {
  const ss = SpreadsheetApp.openById(ID_DB_ALAT_BAHAN);
  const sheet = ss.getSheetByName("DataPeralatan");
  const data = sheet.getDataRange().getValues();
  let rowIndex = -1;
  for (let i = 1; i < data.length; i++) { 
    if (data[i][1] == form.kode) { rowIndex = i + 1; break; } 
  }
  const totalQty = Number(form.baik) + Number(form.rusak);
  if (rowIndex == -1) {
    rowIndex = sheet.getLastRow() + 1;
    sheet.getRange(rowIndex, 1).setValue(rowIndex - 1);
    sheet.getRange(rowIndex, 2).setValue(form.kode);
  }
  
  let fotoUrl = form.fotoLama || ""; 
  if (form.fotoData && form.fotoName) {
    try {
      const decoded = Utilities.base64Decode(form.fotoData);
      const blob = Utilities.newBlob(decoded, form.fotoMime, "FOTO_" + form.kode + "_" + form.fotoName);
      const folder = DriveApp.getFolderById("YOUR_PHOTO_FOLDER_ID_HERE"); 
      const file = folder.createFile(blob);
      file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
      fotoUrl = "https://drive.google.com/uc?export=view&id=" + file.getId();
    } catch (e) { }
  }

  sheet.getRange(rowIndex, 3).setValue(form.nama);
  sheet.getRange(rowIndex, 4).setValue(form.kategori);
  sheet.getRange(rowIndex, 5).setValue(form.merk);
  sheet.getRange(rowIndex, 6).setValue(form.spek);
  sheet.getRange(rowIndex, 7).setValue(form.kodeBarang);
  sheet.getRange(rowIndex, 8).setValue(form.nup);
  sheet.getRange(rowIndex, 9).setValue(form.lokasi);
  sheet.getRange(rowIndex, 10).setValue(totalQty);
  sheet.getRange(rowIndex, 11).setValue(form.satuan);
  sheet.getRange(rowIndex, 12).setValue(form.baik);
  sheet.getRange(rowIndex, 13).setValue(form.rusak);
  let thn = form.tahun || new Date().getFullYear();
  sheet.getRange(rowIndex, 14).setValue(thn);
  sheet.getRange(rowIndex, 15).setValue(fotoUrl);
  return "✅ Data Alat berhasil diperbarui.";
}

function simpanPeminjaman(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const ss = SpreadsheetApp.openById(ID_DB_ALAT_BAHAN); 
    const sheetPinjam = ss.getSheetByName("PinjamPeralatan");
    const sheetAlat = ss.getSheetByName("DataPeralatan");
    const dataAlat = sheetAlat.getDataRange().getValues();
    
    let errorMsg = "", updateList = [];
    for (let j = 0; j < data.items.length; j++) {
      const item = data.items[j];
      let rowIndex = -1, stokGudang = 0;
      for (let i = 1; i < dataAlat.length; i++) { 
        if (dataAlat[i][1] == item.kodeAlat) { rowIndex = i; stokGudang = parseInt(dataAlat[i][11]); break; } 
      }
      if (rowIndex === -1) errorMsg += `- Barang ${item.nama} tidak ditemukan.\n`; 
      else if (stokGudang < item.qty) errorMsg += `- Stok "${item.nama}" kurang.\n`; 
      else updateList.push({ baris: rowIndex + 1, kolom: 12, stokBaru: stokGudang - item.qty });
    }

    if (errorMsg !== "") return "❌ GAGAL:\n" + errorMsg;

    const today = new Date();
    const prefix = "ID-" + Utilities.formatDate(today, Session.getScriptTimeZone(), "yyMMdd") + "-";
    let nextNum = 1;
    if (sheetPinjam.getLastRow() > 1) {
      const listID = sheetPinjam.getRange(2, 2, sheetPinjam.getLastRow() - 1, 1).getValues().flat();
      const todayIDs = listID.filter(id => id.toString().startsWith(prefix));
      if (todayIDs.length > 0) nextNum = parseInt(todayIDs.sort().pop().split("-")[2]) + 1; 
    }
    const idTransaksi = prefix + nextNum.toString().padStart(3, '0');

    let rowsToSave = [];
    const startRow = sheetPinjam.getLastRow() + 1;
    data.items.forEach((item, index) => {
      rowsToSave.push([
        startRow + index - 1, idTransaksi, data.peminjam, data.bagian, data.telepon, 
        item.kodeAlat, item.nama, item.kategori, item.merk + " " + (item.spek || ""), 
        item.kodeBmn, item.nup, item.lokasi, item.qty, item.satuan, data.tgl, "Dipinjam"
      ]);
    });

    sheetPinjam.getRange(startRow, 1, rowsToSave.length, 16).setValues(rowsToSave);
    updateList.forEach(u => sheetAlat.getRange(u.baris, u.kolom).setValue(u.stokBaru));
    SpreadsheetApp.flush(); 
    return "✅ Sukses! ID: " + idTransaksi;
  } catch (e) { return "Error: " + e.toString(); } finally { lock.releaseLock(); }
}

function getRiwayatPeminjaman(filterStatus, startDate, endDate) {
  const ss = SpreadsheetApp.openById(ID_DB_ALAT_BAHAN); 
  const sheet = ss.getSheetByName("PinjamPeralatan");
  if (!sheet || sheet.getLastRow() < 2) return [];
  const rawData = sheet.getRange(2, 1, sheet.getLastRow() - 1, 16).getValues();
  let filtered = rawData.filter(row => row[1] !== "");
  if (filterStatus && filterStatus !== "Semua") filtered = filtered.filter(row => row[15] === filterStatus); 
  if (startDate && endDate) {
    const start = new Date(startDate); start.setHours(0,0,0,0);
    const end = new Date(endDate); end.setHours(23,59,59,999);
    filtered = filtered.filter(row => { let d = row[14]; if (!(d instanceof Date)) d = new Date(d); return d >= start && d <= end; });
  }
  return filtered.slice(-20).reverse().map(row => {
    if (Object.prototype.toString.call(row[14]) === '[object Date]') row[14] = Utilities.formatDate(row[14], Session.getScriptTimeZone(), "dd/MM/yyyy");
    return row;
  });
}

function cariPinjamanAktif(keyword) {
  const ss = SpreadsheetApp.openById(ID_DB_ALAT_BAHAN); 
  const sheet = ss.getSheetByName("PinjamPeralatan");
  if (!sheet || sheet.getLastRow() < 2) return [];
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 16).getDisplayValues();
  const key = keyword.toLowerCase();
  return data.filter(row => {
    const status = row[15].toString(); 
    const idTrans = row[1].toString().toLowerCase(); 
    const peminjam = row[2].toString().toLowerCase(); 
    return status === "Dipinjam" && (idTrans.includes(key) || peminjam.includes(key));
  });
}

function prosesPengembalianBatch(dataPaket) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000); 
    const ss = SpreadsheetApp.openById(ID_DB_ALAT_BAHAN); 
    const sheetPinjam = ss.getSheetByName("PinjamPeralatan");
    const sheetKembali = ss.getSheetByName("PengembalianPeralatan");
    const sheetAlat = ss.getSheetByName("DataPeralatan");
    const itemsToReturn = dataPaket.items; 
    const tglKembali = dataPaket.tglKembali;
    const dataPinjam = sheetPinjam.getDataRange().getValues();
    const dataAlat = sheetAlat.getDataRange().getValues();
    let successCount = 0;
    itemsToReturn.forEach(target => {
      let rowPinjamIndex = -1, dataItem = [];
      for (let i = 1; i < dataPinjam.length; i++) {
        if (dataPinjam[i][1] == target.idPinjam && dataPinjam[i][5] == target.kodeAlat && dataPinjam[i][15] == "Dipinjam") {
          rowPinjamIndex = i + 1; dataItem = dataPinjam[i];
          sheetPinjam.getRange(rowPinjamIndex, 16).setValue("Dikembalikan"); dataPinjam[i][15] = "Dikembalikan"; 
          break;
        }
      }
      if (rowPinjamIndex !== -1) {
        const idKembali = "RET-" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyMMddHHmmss") + "-" + successCount;
        const lastRowKembali = sheetKembali.getLastRow() + 1;
        const rowDataKembali = [[
           lastRowKembali - 1, dataItem[1], idKembali, dataItem[2], dataItem[5], 
           dataItem[6], dataItem[8], dataItem[9], dataItem[10], dataItem[12], 
           dataItem[13], tglKembali, "Dikembalikan"
        ]];
        sheetKembali.getRange(lastRowKembali, 1, 1, 13).setValues(rowDataKembali);
        for (let j = 1; j < dataAlat.length; j++) {
          if (dataAlat[j][1] == target.kodeAlat) {
            const stokLama = parseInt(dataAlat[j][11]), stokBalik = parseInt(dataItem[12]); 
            sheetAlat.getRange(j + 1, 12).setValue(stokLama + stokBalik); dataAlat[j][11] = stokLama + stokBalik; 
            break;
          }
        }
        successCount++;
      }
    });
    SpreadsheetApp.flush(); 
    return `✅ Sukses! ${successCount} barang dikembalikan.`;
  } catch (e) { return "Error: " + e.toString(); } finally { lock.releaseLock(); }
}

function getRiwayatPengembalian() {
  const ss = SpreadsheetApp.openById(ID_DB_ALAT_BAHAN); 
  const sheet = ss.getSheetByName("PengembalianPeralatan");
  if (!sheet || sheet.getLastRow() < 2) return [];
  return sheet.getRange(2, 1, sheet.getLastRow() - 1, 13).getDisplayValues().slice(-10).reverse();
}

// ==========================================
//    KELOMPOK 2: BAHAN HABIS PAKAI (File 1)
// ==========================================

function getDataBahan() {
  const ss = SpreadsheetApp.openById(ID_DB_ALAT_BAHAN); 
  const sheet = ss.getSheetByName("DataBahan");
  if (!sheet || sheet.getLastRow() < 2) return [];
  const range = sheet.getDataRange();
  const values = range.getDisplayValues();
  if (values.length > 1) {
    return values.slice(1).map(row => {
      while(row.length < 9) row.push(""); 
      return row.slice(0, 9);
    });
  }
  return [];
}

function simpanMasterBahan(form) {
  const ss = SpreadsheetApp.openById(ID_DB_ALAT_BAHAN); 
  const sheet = ss.getSheetByName("DataBahan");
  const data = sheet.getDataRange().getValues();
  let rowIndex = -1, isNew = false;
  
  for (let i = 1; i < data.length; i++) { 
    if (data[i][1] == form.kode) { rowIndex = i + 1; break; } 
  }
  
  if (rowIndex == -1) {
    rowIndex = sheet.getLastRow() + 1;
    sheet.getRange(rowIndex, 1).setValue(rowIndex - 1);
    sheet.getRange(rowIndex, 2).setValue(form.kode);
    isNew = true; 
  }
  
  sheet.getRange(rowIndex, 3).setValue(form.nama);
  sheet.getRange(rowIndex, 4).setValue(form.kategori);
  sheet.getRange(rowIndex, 5).setValue(form.merk);
  sheet.getRange(rowIndex, 6).setValue(form.spek);
  sheet.getRange(rowIndex, 7).setValue(form.lokasi);
  sheet.getRange(rowIndex, 8).setValue(form.stok);
  sheet.getRange(rowIndex, 9).setValue(form.satuan);
  
  if (isNew && form.stok > 0) {
    const sheetRiwayat = ss.getSheetByName("RiwayatTransaksi");
    if(sheetRiwayat) {
       sheetRiwayat.appendRow([form.tanggal, form.kode, form.nama, "Masuk (Baru)", form.stok, 0, form.stok, "Stok Awal"]);
    }
  }
  return "✅ Data Bahan berhasil disimpan.";
}

function tambahStokBahan(data) {
  const ss = SpreadsheetApp.openById(ID_DB_ALAT_BAHAN); 
  const sheetMaster = ss.getSheetByName("DataBahan"); 
  const sheetHistory = ss.getSheetByName("RiwayatTransaksi");
  const masterData = sheetMaster.getDataRange().getValues();
  let stokBaru = 0;
  for (let i = 1; i < masterData.length; i++) {
    if (masterData[i][1] == data.kode) { 
      const stokLama = Number(masterData[i][7]); 
      stokBaru = stokLama + Number(data.jumlah);
      sheetMaster.getRange(i + 1, 8).setValue(stokBaru); 
      break;
    }
  }
  if(sheetHistory) {
      sheetHistory.appendRow([data.tanggal, data.kode, data.nama, "Masuk", data.jumlah, data.stokAwal, stokBaru, data.keterangan]);
  }
  return "✅ Berhasil Restock! Stok sekarang: " + stokBaru;
}

function getRiwayatBahan() {
  const ss = SpreadsheetApp.openById(ID_DB_ALAT_BAHAN); 
  const sheet = ss.getSheetByName("RiwayatBahan");
  if (!sheet || sheet.getLastRow() < 2) return [];
  const range = sheet.getDataRange();
  const values = range.getDisplayValues();
  if (values.length > 1) {
    return values.slice(1).reverse().slice(0, 10).map(row => {
        return { 
            tanggal: row[8] || "-", pengambil: row[2] || "-", bahan: row[4] || "-", 
            qty: row[6] || "0", satuan: row[7] || "", alokasi: row[9] || "-" 
        };
    });
  }
  return [];
}

function simpanPengeluaranBahan(data) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000); 
    const ss = SpreadsheetApp.openById(ID_DB_ALAT_BAHAN); 
    const sheetBahan = ss.getSheetByName("DataBahan");
    const sheetRiwayat = ss.getSheetByName("RiwayatBahan"); 
    const sheetTransaksi = ss.getSheetByName("RiwayatTransaksi"); 
    const dataStok = sheetBahan.getDataRange().getValues();
    
    let errorMsg = "", updateList = [], historyRows = [];
    data.items.forEach(item => {
      let rowIndex = -1, stokGudang = 0;
      for (let i = 1; i < dataStok.length; i++) {
        if (dataStok[i][1] == item.kode) { rowIndex = i; stokGudang = parseInt(dataStok[i][7]); break; }
      }
      if (rowIndex === -1) errorMsg += `- ${item.nama} tidak ditemukan.\n`;
      else if (stokGudang < item.qty) errorMsg += `- Stok ${item.nama} kurang.\n`;
      else {
          let sisaStok = stokGudang - item.qty;
          updateList.push({ baris: rowIndex + 1, kolom: 8, stokBaru: sisaStok });
          historyRows.push([data.tgl, item.kode, item.nama, "Keluar", item.qty, stokGudang, sisaStok, "Pengambil: " + data.pengambil]);
      }
    });
    if (errorMsg !== "") return "❌ GAGAL:\n" + errorMsg;
    
    const idTrans = "OUT-" + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyMMddHHmmss");
    const lastRow = sheetRiwayat.getLastRow() + 1;
    let rowsToSave = [];
    data.items.forEach((item, index) => {
      rowsToSave.push([lastRow + index - 1, idTrans, data.pengambil, item.kode, item.nama, item.merk, item.qty, item.satuan, data.tgl, data.alokasi]);
    });
    
    sheetRiwayat.getRange(lastRow, 1, rowsToSave.length, 10).setValues(rowsToSave);
    if (historyRows.length > 0 && sheetTransaksi) sheetTransaksi.getRange(sheetTransaksi.getLastRow() + 1, 1, historyRows.length, 8).setValues(historyRows);
    updateList.forEach(u => sheetBahan.getRange(u.baris, u.kolom).setValue(u.stokBaru));
    
    SpreadsheetApp.flush(); 
    return "✅ Berhasil! ID: " + idTrans;
  } catch (e) { return "Error: " + e.toString(); } finally { lock.releaseLock(); }
}

function getSemuaRiwayat() {
  const ss = SpreadsheetApp.openById(ID_DB_ALAT_BAHAN); 
  const sheet = ss.getSheetByName("RiwayatTransaksi");
  if (!sheet || sheet.getLastRow() < 2) return [];
  const range = sheet.getDataRange();
  const values = range.getDisplayValues();
  if (values.length > 1) {
      return values.slice(1).map(row => {
        let tglRaw = row[0]; let tglStr = "-";
        if (tglRaw instanceof Date) tglStr = Utilities.formatDate(tglRaw, Session.getScriptTimeZone(), "dd/MM/yyyy");
        else {
           let str = String(tglRaw).trim();
           if (str.match(/^\d{4}-\d{2}-\d{2}$/)) { let p = str.split("-"); tglStr = `${p[2]}/${p[1]}/${p[0]}`; } 
           else tglStr = str;
        }
        return { tgl: tglStr, kode: String(row[1] || ""), nama: String(row[2] || ""), jenis: String(row[3] || ""), qty: row[4], sisa: row[6], ket: String(row[7] || "") };
      }); 
  }
  return [];
}

// ==========================================
//    KELOMPOK 3: INVENTARIS BMN (File 2) -> Data_BMN
// ==========================================

// ==========================================
// FUNGSI UNTUK MENGAMBIL DATA BMN KE TABEL
// ==========================================
function getBmnData(kategori) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.openById(ID_DB_BMN);
    const sheet = ss.getSheetByName("Data_BMN");
    
    if (!sheet || sheet.getLastRow() < 2) return [];
    
    // PERBAIKAN: Mengambil data sampai kolom ke-9 (Kolom I) agar "Jenis Stok" terbaca
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 9).getDisplayValues();
    
    // Saring hanya data yang sesuai dengan kategori menu yang sedang dibuka
    return data.filter(r => r[2] === kategori); 
    
  } catch(e) {
    return [];
  } finally {
    lock.releaseLock();
  }
}

// Digunakan oleh Form Pengeluaran BMN
function getAllStockItems() {
  const ss = SpreadsheetApp.openById(ID_DB_BMN);
  let allItems = [];
  const sheet = ss.getSheetByName("Data_BMN");
  
  if (sheet && sheet.getLastRow() > 1) {
    const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 9).getDisplayValues();
    
    data.forEach(r => {
      let stok = parseInt(r[6]); 
      if (!isNaN(stok) && stok > 0) { 
         let kategori = r[2]; 
         let namaBarang = r[3]; 
         
         let merk = r[4] ? r[4].toString().trim() : "";
         let ukuran = r[5] ? r[5].toString().trim() : "";
         let jenisStok = r[8] ? r[8].toString().trim() : "Stok Baru";

         let arrDetail = [];
         if(merk !== "" && merk !== "-") arrDetail.push(merk);
         if(ukuran !== "" && ukuran !== "-") arrDetail.push(ukuran);
         
         let detailBarang = arrDetail.join(" | "); 
         if(detailBarang === "") detailBarang = "-";
         
         let logSheet = "";
         // PELEBURAN MENU SERAGAM
         if(kategori === "Seragam") logSheet = "Riwayat_Seragam";
         else if(kategori === "ATK UJK") logSheet = "Riwayat_AtkUjk";
         else if(kategori === "Baju Olahraga") logSheet = "Riwayat_BajuOlahraga";
         else if(kategori === "Sepatu Safety") logSheet = "Riwayat_SepatuSafety";
         else if(kategori === "Perlengkapan PBK") logSheet = "Riwayat_PerlengkapanPBK";
         else logSheet = "Riwayat_" + kategori.replace(/\s/g, "");

         allItems.push({
           kode: r[1], nama: namaBarang, detail: detailBarang, jenisStok: jenisStok, 
           stok: stok, satuan: r[7], kategori: kategori, 
           sheetOrigin: "Data_BMN", logSheet: logSheet
         });
      }
    });
  }
  return allItems;
}

// Simpan Tambah Stok BMN (Semua menu ngumpul kesini)
function simpanRestockBmn(form, kategori, logSheetName) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.openById(ID_DB_BMN);
    const sheetMaster = ss.getSheetByName("Data_BMN");
    const sheetLog = ss.getSheetByName(logSheetName);
    const data = sheetMaster.getDataRange().getValues();
    
    let prefix = "BMN-";
    // PELEBURAN MENU SERAGAM
    if(kategori === "Seragam") prefix = "SRG-";
    else if(kategori === "ATK UJK") prefix = "ATK-";
    else if(kategori === "Baju Olahraga") prefix = "BOR-";
    else if(kategori === "Sepatu Safety") prefix = "SFT-";
    else if(kategori === "Perlengkapan PBK") prefix = "PBK-";

    if (!form.kode) form.kode = prefix + new Date().getTime().toString().slice(-5);
    
    let rowIndex = -1;
    for (let i = 1; i < data.length; i++) { 
      if (data[i][1] == form.kode) { rowIndex = i + 1; break; } 
    }
    
    let isNew = false;
    let jenisStok = form.jenisStok || "Stok Baru"; 
    
    if (rowIndex == -1) { 
        rowIndex = sheetMaster.getLastRow() + 1; 
        sheetMaster.getRange(rowIndex, 1).setValue(rowIndex - 1); 
        sheetMaster.getRange(rowIndex, 2).setValue(form.kode); 
        sheetMaster.getRange(rowIndex, 3).setValue(kategori); 
        
        sheetMaster.getRange(rowIndex, 4).setValue(form.nama); 
        sheetMaster.getRange(rowIndex, 5).setValue(form.merk || "-"); 
        sheetMaster.getRange(rowIndex, 6).setValue(form.ukuran || "-"); 
        sheetMaster.getRange(rowIndex, 8).setValue(form.satuan); 
        sheetMaster.getRange(rowIndex, 9).setValue(jenisStok); 
        
        isNew = true; 
    } else {
        jenisStok = data[rowIndex-1][8] ? data[rowIndex-1][8].toString().trim() : "Stok Baru";
    }
    
    let oldStok = isNew ? 0 : parseInt(data[rowIndex-1][6]) || 0; 
    let newStok = isNew ? parseInt(form.stok) : oldStok + parseInt(form.jumlahMasuk);
    
    sheetMaster.getRange(rowIndex, 7).setValue(newStok); 

    if (sheetLog) {
        let tgl = Utilities.formatDate(new Date(form.tanggal), Session.getScriptTimeZone(), "yyyy-MM-dd");
        let qty = isNew ? form.stok : form.jumlahMasuk;
        let logNama = isNew ? form.nama : data[rowIndex-1][3];
        let logMerk = isNew ? (form.merk || "-") : data[rowIndex-1][4];
        let logUkuran = isNew ? (form.ukuran || "-") : data[rowIndex-1][5];
        
        let statusAwal = isNew ? "Stok Awal" : "Restock";
        let ketLog = statusAwal + " - " + jenisStok; 
        
        sheetLog.appendRow(["IN-"+form.kode, tgl, form.kode, logNama, logMerk, logUkuran, "Masuk", qty, ketLog, form.penyedia]);
    }
    return "✅ Data berhasil disimpan!";
  } catch(e) {
    return "Error: " + e.toString();
  } finally {
    lock.releaseLock();
  }
}

function getRiwayatDataBmn(sheetName, tipe) {
  const ss = SpreadsheetApp.openById(ID_DB_BMN);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() < 2) return [];
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 10).getDisplayValues();
  const filtered = data.filter(row => row[6].toString().toLowerCase() === tipe.toLowerCase());
  return filtered.reverse().slice(0, 50);
}

// --- FUNGSI UTAMA: SIMPAN PENGELUARAN BMN ---
function simpanPengeluaranBMN(form) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(30000);
    const ss = SpreadsheetApp.openById(ID_DB_BMN);
    const sheetList = ss.getSheetByName("List Pengeluaran");
    const sheetForm = ss.getSheetByName("Formulir Pengeluaran");
    const sheetMaster = ss.getSheetByName("Data_BMN");
    const dataMaster = sheetMaster.getDataRange().getValues();
    
    let newKode = "1";
    if (sheetList.getLastRow() > 1) {
       let lastVal = sheetList.getRange(sheetList.getLastRow(), 2).getValue();
       let num = parseInt(lastVal) || 0;
       newKode = String(num + 1);
    }

    let groupedItems = {};
    form.items.forEach((item) => {
        let sheetLog = ss.getSheetByName(item.logSheet); 
        let rowDb = -1;
        let dbMerk = "", dbSpek = "", dbJenisStok = "";

        for(let i=1; i<dataMaster.length; i++) {
            if(dataMaster[i][1] == item.kode) { 
                rowDb = i + 1;
                let currentStok = parseInt(dataMaster[i][6]); 
                let sisa = currentStok - parseInt(item.qty);
                if(sisa < 0) throw new Error("Stok " + item.nama + " kurang!");
                
                sheetMaster.getRange(rowDb, 7).setValue(sisa); 

                dbMerk = dataMaster[i][4] ? dataMaster[i][4].toString().trim() : "";
                dbSpek = dataMaster[i][5] ? dataMaster[i][5].toString().trim() : "";
                dbJenisStok = dataMaster[i][8] ? dataMaster[i][8].toString().trim() : "Stok Baru";
                break;
            }
        }

        // CATAT KE SHEET RIWAYAT LENGKAP DENGAN "STOK LAMA/BARU" AGAR JELAS
        if(sheetLog && rowDb !== -1) {
            let tglFix = Utilities.formatDate(new Date(form.tanggal), Session.getScriptTimeZone(), "yyyy-MM-dd");
            let logMerk = (dbMerk === "") ? "-" : dbMerk;
            let logSpek = (dbSpek === "") ? "-" : dbSpek;
            sheetLog.appendRow(["OUT-" + newKode, tglFix, item.kode, item.nama, logMerk, logSpek, "Keluar", item.qty, "No Bukti: " + newKode + " (" + dbJenisStok + ")", form.nama]);
        }

        let isPaket = (item.kategori === "ATK UJK" || item.kategori === "Perlengkapan PBK");
        let groupName = isPaket ? item.kategori : item.nama;
        
        let arrSpec = [];
        if (isPaket) arrSpec.push(item.nama);
        
        if(dbMerk !== "" && dbMerk !== "-") arrSpec.push(dbMerk);
        if(dbSpek !== "" && dbSpek !== "-") arrSpec.push(dbSpek);

        let specText = arrSpec.length > 0 ? arrSpec.join(" - ") : "-";

        if (!groupedItems[groupName]) {
            groupedItems[groupName] = { specs: [], qtys: [], sat: item.satuan, isPaket: isPaket, itemUnits: [] };
        }
        
        // --- LOGIKA AJAIB: MERGE SPESIFIKASI UNTUK PDF ---
        // Jika spesifikasinya sama persis (misal sama-sama "M"), angkanya digabungkan (Stok Lama + Baru)
        let existingIndex = groupedItems[groupName].specs.indexOf(specText);
        if(existingIndex !== -1) {
            groupedItems[groupName].qtys[existingIndex] += parseInt(item.qty);
        } else {
            groupedItems[groupName].specs.push(specText);
            groupedItems[groupName].qtys.push(parseInt(item.qty));
            groupedItems[groupName].itemUnits.push(item.satuan); 
        }
    });

    let colNo = [], colNama = [], colSpek = [], colJml = [], colSat = [];
    let counter = 1;

    for (let mainName in groupedItems) {
        let group = groupedItems[mainName];
        let totalQty = 0;
        let displaySpecsArray = group.specs.map((s, i) => { 
            totalQty += group.qtys[i]; 
            if (s === "-") return "-";
            if (group.isPaket) return `${s} (${group.qtys[i]} ${group.itemUnits[i]})`; 
            return `${s} (${group.qtys[i]})`; 
        });
        
        let spekForm = displaySpecsArray.join("\n"); 
        if (spekForm.includes("- (")) spekForm = "-";

        let finalJml = group.isPaket ? 1 : totalQty;
        let finalSat = group.isPaket ? "Paket" : group.sat; 

        colNo.push([counter]); 
        colNama.push([mainName]); 
        colSpek.push([spekForm]); 
        colJml.push([finalJml]); 
        colSat.push([finalSat]);
        counter++;
    }

    sheetForm.getRange("E11").setValue(form.nama);       
    sheetForm.getRange("E12").setValue(form.keterangan); 
    sheetForm.getRange("E13").setValue(newKode);         
    
    sheetForm.showRows(17, 10); 
    let rangeClean = sheetForm.getRange("B17:H26");
    rangeClean.clearContent(); rangeClean.setFontColor("black");

    if (colNo.length > 0) {
        let len = colNo.length;
        sheetForm.getRange(17, 2, len, 1).setValues(colNo).setVerticalAlignment("top");
        sheetForm.getRange(17, 3, len, 1).setValues(colNama).setVerticalAlignment("top");
        let rSpek = sheetForm.getRange(17, 5, len, 1); rSpek.setValues(colSpek); rSpek.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP); rSpek.setVerticalAlignment("top");
        let rJml = sheetForm.getRange(17, 7, len, 1); rJml.setValues(colJml); rJml.setVerticalAlignment("top");
        let rSat = sheetForm.getRange(17, 8, len, 1); rSat.setValues(colSat); rSat.setVerticalAlignment("top");
    }

    let dt = new Date(form.tanggal);
    let arrBulan = ["Januari", "Februari", "Maret", "April", "Mei", "Juni", "Juli", "Agustus", "September", "Oktober", "November", "Desember"];
    let tglIndo = dt.getDate().toString().padStart(2, '0') + " " + arrBulan[dt.getMonth()] + " " + dt.getFullYear();
    sheetForm.getRange("G28").setValue("Bekasi, " + tglIndo); 

    let rJabatan = sheetForm.getRange("G31"); rJabatan.setValue(form.jabatan); rJabatan.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
    let rNama = sheetForm.getRange("G33"); rNama.setValue(form.nama); rNama.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
    sheetForm.getRange("G34").setValue("NIP. " + form.nip); 

    SpreadsheetApp.flush(); 
    let len = colNo.length;
    if (len < 10 && len > 0) {
        sheetForm.hideRows(17 + len, 10 - len);
    }
    SpreadsheetApp.flush(); 

    const url = "https://docs.google.com/spreadsheets/d/" + ss.getId() + "/export?format=pdf&size=A4&portrait=true&fitw=true&sheetnames=false&printtitle=false&pagenumbers=false&gridlines=false&gid=" + sheetForm.getSheetId();
    const token = ScriptApp.getOAuthToken();
    const pdfBlob = UrlFetchApp.fetch(url, { headers: { 'Authorization': 'Bearer ' + token } }).getBlob().setName("Bukti_Keluar_" + newKode + ".pdf");
    
    const folder = DriveApp.getFolderById(ID_FOLDER_PDF);
    const file = folder.createFile(pdfBlob);
    //file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    let pdfLink = file.getUrl();
    
    sheetForm.showRows(17, 10);
    SpreadsheetApp.flush();

    let isFirstRowExcel = true;
    for (let mainName in groupedItems) {
        let group = groupedItems[mainName];
        let totalQty = 0;
        let displaySpecsArray = group.specs.map((s, i) => { 
            totalQty += group.qtys[i]; 
            if (s === "-") return "-";
            if (group.isPaket) return `${s} (${group.qtys[i]} ${group.itemUnits[i]})`; 
            return `${s} (${group.qtys[i]})`; 
        });
        
        let spekDb = displaySpecsArray.join(", ");
        if (spekDb.includes("- (")) spekDb = "-";

        let finalJml = group.isPaket ? 1 : totalQty;
        let finalSat = group.isPaket ? "Paket" : group.sat; 
        let linkToSave = isFirstRowExcel ? pdfLink : "";

        sheetList.appendRow([ sheetList.getLastRow(), newKode, newKode, form.nama, form.nip, form.jabatan, form.keterangan, form.tanggal, mainName, spekDb, finalJml, finalSat, linkToSave ]);
        isFirstRowExcel = false; 
    }

    return { status: "success", msg: "✅ Transaksi & PDF Berhasil Disimpan!", link: pdfLink };

  } catch(e) { return { status: "error", msg: "Error: " + e.toString() }; } finally { lock.releaseLock(); }
}

function getDaftarArsip() {
  const ss = SpreadsheetApp.openById(ID_DB_BMN);
  const sheet = ss.getSheetByName("List Pengeluaran");
  if (!sheet || sheet.getLastRow() < 2) return [];
  
  // Baca dari atas ke bawah agar mendapat BARIS PERTAMA dari transaksi (yang ada linknya)
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 13).getDisplayValues();
  
  let uniqueData = [];
  let seenCodes = {};
  
  for (let i = 0; i < data.length; i++) {
    let row = data[i];
    let kode = row[1]; // Kolom B (Kode)
    
    // Jika kode transaksi belum ada di daftar, masukkan!
    if (!seenCodes[kode]) {
      uniqueData.push(row);
      seenCodes[kode] = true; // Tandai bahwa transaksi ini sudah diambil
    }
  }
  
  // Setelah data unik terkumpul, BAlIK (reverse) agar transaksi terbaru ada di atas
  return uniqueData.reverse();
}

// ==========================================
//    FUNGSI TAMBAHAN: AUTO-FILL PEGAWAI
// ==========================================

function getDataPegawai() {
  const ss = SpreadsheetApp.openById(ID_DB_BMN); // Menggunakan Database BMN (File 2)
  const sheet = ss.getSheetByName("Nominatif Pegawai");
  
  // Jika sheet tidak ada atau kosong, kembalikan array kosong
  if (!sheet || sheet.getLastRow() < 2) return [];
  
  // Ambil data dari baris 2 sampai akhir, khusus kolom A, B, C (Nama, NIP, Jabatan)
  const data = sheet.getRange(2, 1, sheet.getLastRow() - 1, 3).getDisplayValues();
  
  // Ubah menjadi format objek agar mudah dibaca oleh frontend
  return data.map(row => {
    return {
      nama: row[0].trim(),
      nip: row[1].trim() || "-",
      jabatan: row[2].trim() || "-"
    };
  }).filter(emp => emp.nama !== ""); // Saring jika ada baris yang namanya kosong
}

// --- FUNGSI TAMBAHAN: HAPUS STOK BMN ---
function hapusItemBmn(kode) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const ss = SpreadsheetApp.openById(ID_DB_BMN);
    const sheet = ss.getSheetByName("Data_BMN");
    const data = sheet.getDataRange().getValues();
    
    // Cari baris yang kodenya cocok, lalu hapus baris tersebut
    for (let i = 1; i < data.length; i++) {
      if (data[i][1] == kode) { // Kolom B (Index 1) adalah Kode
        sheet.deleteRow(i + 1);
        return "✅ Item berhasil dihapus dari Master Stok!";
      }
    }
    return "❌ Data tidak ditemukan.";
  } catch(e) {
    return "Error: " + e.toString();
  } finally {
    lock.releaseLock();
  }
}