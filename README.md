# celangan
code.qs

const SS = SpreadsheetApp.getActiveSpreadsheet();

function doGet(e) {
  const params = (e && e.parameter) ? e.parameter : {};
  const action = params.action || 'getDashboard';

  if (action === 'getDashboard') {
    const periode = params.periode || Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM");
    return jsonResponse(getDashboardData(periode));
  }
  return jsonResponse({ status: 'error', message: 'Action tidak valid' });
}

function doPost(e) {
  try {
    const payload = JSON.parse(e.postData.contents);
    const action = payload.action;

    // --- AI SCAN BUKTI PEMBAYARAN ---
    if (action === 'scanReceipt') {
      return jsonResponse(analyzeReceiptWithGemini(payload.imageBase64, payload.mimeType));
    }

    // --- TRANSAKSI (PEMASUKAN, PENGELUARAN, TRANSFER) ---
    if (action === 'addTransaksi') {
      const sheet = SS.getSheetByName('Transaksi');
      const id = 'TRX-' + new Date().getTime();
      const periode = payload.tanggal.substring(0, 7);
      // Untuk Transfer, kolom ID_Kategori diisi ID_Rekening_Tujuan
      const kategoriOrTujuan = payload.tipe === 'Transfer' ? payload.id_rekening_tujuan : payload.id_kategori;

      sheet.appendRow([
        id,
        payload.tanggal,
        periode,
        payload.id_rekening,
        payload.tipe,
        kategoriOrTujuan,
        payload.keterangan,
        Number(payload.nominal)
      ]);
      return jsonResponse({ status: 'success', id: id });
    }

    if (action === 'updateTransaksi') {
      const sheet = SS.getSheetByName('Transaksi');
      const data = sheet.getDataRange().getValues();
      const periode = payload.tanggal.substring(0, 7);
      const kategoriOrTujuan = payload.tipe === 'Transfer' ? payload.id_rekening_tujuan : payload.id_kategori;

      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === payload.id_transaksi) {
          sheet.getRange(i + 1, 2, 1, 7).setValues([[
            payload.tanggal,
            periode,
            payload.id_rekening,
            payload.tipe,
            kategoriOrTujuan,
            payload.keterangan,
            Number(payload.nominal)
          ]]);
          return jsonResponse({ status: 'success' });
        }
      }
      return jsonResponse({ status: 'error', message: 'ID Transaksi tidak ditemukan' });
    }

    if (action === 'deleteTransaksi') {
      return deleteRowById('Transaksi', payload.id_transaksi);
    }

    // --- ANGGARAN ---
    if (action === 'saveAnggaran') {
      const sheet = SS.getSheetByName('Anggaran');
      const data = sheet.getDataRange().getValues();
      let updated = false;

      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]).startsWith(payload.periode) && data[i][1] === payload.id_kategori) {
          sheet.getRange(i + 1, 3).setValue(Number(payload.nominal));
          updated = true;
          break;
        }
      }
      if (!updated) {
        sheet.appendRow([payload.periode, payload.id_kategori, Number(payload.nominal)]);
      }
      return jsonResponse({ status: 'success' });
    }

    // --- CRUD REKENING ---
    if (action === 'saveRekening') {
      const sheet = SS.getSheetByName('Rekening');
      const data = sheet.getDataRange().getValues();
      if (payload.id_rekening) {
        for (let i = 1; i < data.length; i++) {
          if (data[i][0] === payload.id_rekening) {
            sheet.getRange(i + 1, 2, 1, 2).setValues([[payload.nama_rekening, Number(payload.saldo_awal)]]);
            return jsonResponse({ status: 'success', mode: 'update' });
          }
        }
      }
      const newId = 'REK-' + new Date().getTime().toString().slice(-6);
      sheet.appendRow([newId, payload.nama_rekening, Number(payload.saldo_awal)]);
      return jsonResponse({ status: 'success', mode: 'create', id: newId });
    }

    if (action === 'deleteRekening') {
      return deleteRowById('Rekening', payload.id_rekening);
    }

    // --- CRUD KATEGORI ---
    if (action === 'saveKategori') {
      const sheet = SS.getSheetByName('Kategori');
      const data = sheet.getDataRange().getValues();
      if (payload.id_kategori) {
        for (let i = 1; i < data.length; i++) {
          if (data[i][0] === payload.id_kategori) {
            sheet.getRange(i + 1, 2, 1, 2).setValues([[payload.tipe, payload.nama_kategori]]);
            return jsonResponse({ status: 'success', mode: 'update' });
          }
        }
      }
      const newId = 'KAT-' + new Date().getTime().toString().slice(-6);
      sheet.appendRow([newId, payload.tipe, payload.nama_kategori]);
      return jsonResponse({ status: 'success', mode: 'create', id: newId });
    }

    if (action === 'deleteKategori') {
      return deleteRowById('Kategori', payload.id_kategori);
    }

    return jsonResponse({ status: 'error', message: 'Action POST tidak dikenal' });
  } catch (err) {
    return jsonResponse({ status: 'error', message: err.toString() });
  }
}

function analyzeReceiptWithGemini(imageBase64, mimeType) {
  const apiKey = PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY');
  if (!apiKey) {
    return { status: 'error', message: 'GEMINI_API_KEY belum diatur di Script Properties.' };
  }

  const rekList = getSheetObjects('Rekening').map(r => `${r.ID_Rekening}: ${r.Nama_Rekening}`).join(', ');
  const katList = getSheetObjects('Kategori').map(k => `${k.ID_Kategori}: ${k.Nama_Kategori} (${k.Tipe})`).join(', ');
  const todayStr = Utilities.formatDate(new Date(), "GMT+7", "yyyy-MM-dd");

  const prompt = `Ekstrak informasi transaksi keuangan dari gambar struk, bukti transfer, atau resi QRIS ini.
Gunakan daftar master berikut untuk memilih ID yang paling cocok:
- Daftar Rekening: [${rekList}]
- Daftar Kategori: [${katList}]
- Tanggal hari ini (jika tidak tertulis di struk): ${todayStr}

Jika bukti ini adalah pemindahan saldo antar-rekening pribadi milik sendiri, gunakan tipe "Transfer" dan isi "id_rekening_tujuan" dengan ID rekening tujuan. Jika bukan, gunakan "Pengeluaran" atau "Pemasukan".

Kembalikan HANYA objek JSON valid tanpa markdown:
{
  "tanggal": "YYYY-MM-DD",
  "tipe": "Pengeluaran" atau "Pemasukan" atau "Transfer",
  "id_rekening": "ID_Rekening sumber",
  "id_rekening_tujuan": "ID_Rekening tujuan jika tipe Transfer, selain itu kosong",
  "id_kategori": "ID_Kategori yang paling cocok (kosong jika Transfer)",
  "nominal": angka bulat positif tanpa titik/koma,
  "keterangan": "Nama merchant/toko/pengirim + ringkasan singkat"
}`;

  const url = `https://generativelanguage.googleapis.com/v1beta/models/gemini-3.5-flash-lite:generateContent?key=${apiKey}`;
  const reqBody = {
    contents: [{
      parts: [
        { text: prompt },
        { inline_data: { mime_type: mimeType || 'image/jpeg', data: imageBase64 } }
      ]
    }],
    generationConfig: {
      temperature: 0.1,
      responseMimeType: "application/json"
    }
  };

  const response = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(reqBody),
    muteHttpExceptions: true
  });

  const resJson = JSON.parse(response.getContentText());
  if (resJson.error) {
    return { status: 'error', message: resJson.error.message };
  }

  const rawText = resJson.candidates[0].content.parts[0].text;
  const parsed = JSON.parse(rawText);
  return { status: 'success', data: parsed };
}

function deleteRowById(sheetName, idValue) {
  const sheet = SS.getSheetByName(sheetName);
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idValue) {
      sheet.deleteRow(i + 1);
      return jsonResponse({ status: 'success' });
    }
  }
  return jsonResponse({ status: 'error', message: 'ID tidak ditemukan' });
}

function getDashboardData(periode) {
  const rekData = getSheetObjects('Rekening');
  const katData = getSheetObjects('Kategori');
  const angData = getSheetObjects('Anggaran').filter(r => String(r.Periode).startsWith(periode));
  const trxAll = getSheetObjects('Transaksi');

  // Hitung Saldo Akhir per Rekening (termasuk mutasi Transfer masuk & keluar)
  const rekeningSummary = rekData.map(rek => {
    let saldo = Number(rek.Saldo_Awal) || 0;
    trxAll.forEach(t => {
      const nom = Number(t.Nominal) || 0;
      if (t.Tipe === 'Pemasukan' && t.ID_Rekening === rek.ID_Rekening) {
        saldo += nom;
      } else if (t.Tipe === 'Pengeluaran' && t.ID_Rekening === rek.ID_Rekening) {
        saldo -= nom;
      } else if (t.Tipe === 'Transfer') {
        if (t.ID_Rekening === rek.ID_Rekening) saldo -= nom;   // Rekening Asal
        if (t.ID_Kategori === rek.ID_Rekening) saldo += nom;   // Rekening Tujuan (disimpan di ID_Kategori)
      }
    });
    return { ...rek, Saldo_Akhir: saldo };
  });

  const trxPeriode = trxAll.filter(t => String(t.Periode).startsWith(periode));

  const anggaranVsRealisasi = katData
    .filter(k => k.Tipe === 'Pengeluaran')
    .map(kat => {
      const targetObj = angData.find(a => a.ID_Kategori === kat.ID_Kategori);
      const target = targetObj ? Number(targetObj.Nominal_Anggaran) : 0;
      const realisasi = trxPeriode
        .filter(t => t.ID_Kategori === kat.ID_Kategori && t.Tipe === 'Pengeluaran')
        .reduce((sum, t) => sum + Number(t.Nominal), 0);

      return {
        ID_Kategori: kat.ID_Kategori,
        Nama_Kategori: kat.Nama_Kategori,
        Anggaran: target,
        Realisasi: realisasi,
        Sisa: target - realisasi,
        Persen: target > 0 ? Math.round((realisasi / target) * 100) : 0
      };
    });

  return {
    status: 'success',
    periode: periode,
    rekening: rekeningSummary,
    kategori: katData,
    anggaran: anggaranVsRealisasi,
    transaksi: trxPeriode.reverse()
  };
}

function getSheetObjects(sheetName) {
  const sheet = SS.getSheetByName(sheetName);
  const rows = sheet.getDataRange().getValues();
  if (rows.length <= 1) return [];
  const headers = rows[0];
  return rows.slice(1).map(row => {
    let obj = {};
    headers.forEach((h, i) => {
      let val = row[i];
      if (val instanceof Date) {
        val = Utilities.formatDate(val, "GMT+7", "yyyy-MM-dd");
      }
      obj[h] = val;
    });
    return obj;
  });
}

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
