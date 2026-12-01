// PPM AKSES | Services.gs

function generateNextPelangganId_() {

  var ss = getDb_();

  var sheet =

    ss.getSheetByName(

      CONFIG.SHEETS.PELANGGAN

    );

  if (!sheet || sheet.getLastRow() <= 1) {

    return 'PPM-001';

  }

  var lastRow = sheet.getLastRow();

  var values = sheet

    .getRange(

      2,

      1,

      lastRow - 1,

      1

    )

    .getValues();

  var maxNumber = 0;

  for (var i = 0; i < values.length; i++) {

    var id =

      String(values[i][0] || '')

        .trim()

        .toUpperCase();

    var match =

      id.match(/^PPM-(\d+)$/);

    if (match) {

      var number =

        parseInt(match[1], 10);

      if (

        !isNaN(number) &&

        number > maxNumber

      ) {

        maxNumber = number;

      }

    }

  }

  return 'PPM-' +

    padNumber_(maxNumber + 1, 3);

}

function searchPelanggan(keyword, token) {
  requireSession_(token);

  var ss = getDb_();

  var sheet =

    ss.getSheetByName(

      CONFIG.SHEETS.PELANGGAN

    );

  if (!sheet || sheet.getLastRow() <= 1) {

    return [];

  }

  var lastRow = sheet.getLastRow();

  var data =

    sheet

      .getRange(

        2,

        1,

        lastRow - 1,

        5

      )

      .getValues();

  var query =

    normalizeSearch_(keyword);

  var queryTokens =

    query

      ? query.split(' ').filter(Boolean)

      : [];

  var results = [];

  /*

   * Dari bawah agar pelanggan terbaru

   * muncul lebih dahulu.

   */

  for (

    var i = data.length - 1;

    i >= 0;

    i--

  ) {

    var row = data[i];

    var id =

      String(row[0] || '');

    var nama =

      String(row[1] || '');

    var noHp =

      String(row[2] || '');

    var tanggal =

      row[3];

    var jenisProduk =

      String(row[4] || '');

    var searchable =

      normalizeSearch_(

        id + ' ' +

        nama + ' ' +

        noHp

      );

    var match = true;

    if (queryTokens.length) {

      for (

        var t = 0;

        t < queryTokens.length;

        t++

      ) {

        if (

          searchable.indexOf(

            queryTokens[t]

          ) === -1

        ) {

          match = false;

          break;

        }

      }

    }

    if (!match) {

      continue;

    }

    results.push({

      id: id,

      nama: nama,

      noHp: noHp,

      tanggal: formatDateDisplay(tanggal),

      jenisProduk: jenisProduk

    });

    if (results.length >= 50) {

      break;

    }

  }

  return results;

}

function pelangganObjectFromRow_(row) {

  return {

    id: String(row[0] || ''),

    nama: String(row[1] || ''),

    noHp: String(row[2] || ''),

    tanggal: formatDateDisplay(row[3]),

    jenisProduk: String(row[4] || '')

  };

}

function tambahPelanggan(

  nama,

  noHp,

  jenisProduk, token) {
  requireSession_(token);

  nama =

    String(nama || '').trim();

  noHp =

    String(noHp || '').trim();

  jenisProduk =

    String(jenisProduk || '').trim();

  if (!nama) {

    return {

      success: false,

      message: 'Nama pelanggan wajib diisi.'

    };

  }

  if (!noHp) {

    return {

      success: false,

      message: 'Nomor HP wajib diisi.'

    };

  }

  if (!jenisProduk) {

    return {

      success: false,

      message: 'Jenis produk wajib diisi.'

    };

  }

  var lock =

    LockService.getScriptLock();

  lock.waitLock(10000);

  try {

    var ss = getDb_();

    var sheet =

      ss.getSheetByName(

        CONFIG.SHEETS.PELANGGAN

      );

    if (!sheet) {

      throw new Error(

        'Sheet PELANGGAN tidak ditemukan.'

      );

    }

    var id =

      generateNextPelangganId_();

    var now = new Date();

    /*

     * Tambahkan apostrophe agar nomor HP

     * tidak berubah format oleh Sheets.

     */

    var safePhone =

      "'" + noHp.replace(/^'+/, '');

    sheet.appendRow([

      id,

      nama,

      safePhone,

      now,

      jenisProduk

    ]);

    return {

      success: true,

      pelanggan: {

        id: id,

        nama: nama,

        noHp: noHp,

        tanggal: formatDateDisplay(now),

        jenisProduk: jenisProduk

      }

    };

  } finally {

    lock.releaseLock();

  }

}

/* ============================================================
   UPDATE PELANGGAN (TERMASUK NON-MEMBER)
   ID dan tanggal pendaftaran tetap dipertahankan.
   ============================================================ */
function updatePelanggan(payload, token) {
  requireSession_(token);
  payload = payload || {};
  var id = String(payload.id || '').trim();
  var nama = String(payload.nama || '').trim().replace(/\s+/g, ' ');
  var noHp = String(payload.noHp || '').trim().replace(/^'+/, '');
  var jenisProduk = String(payload.jenisProduk || '').trim();
  if (!id) return { success: false, message: 'ID pelanggan wajib tersedia.' };
  if (!nama) return { success: false, message: 'Nama pelanggan wajib diisi.' };
  if (nama.length > 100) return { success: false, message: 'Nama maksimal 100 karakter.' };
  if (noHp && noHp.replace(/\D/g, '').length < 7) return { success: false, message: 'Nomor HP tidak valid. Kosongkan jika pelanggan non-member tidak memiliki nomor HP.' };
  if (jenisProduk.length > 100) return { success: false, message: 'Jenis produk maksimal 100 karakter.' };
  // Nilai standar tetap dipakai untuk input baru; nilai legacy juga boleh dipertahankan saat koreksi pelanggan lama.
  if (jenisProduk) {
    var standardProductCategories = ['Kuliner','Fashion','Aksesori','Lainnya'];
    var categoryParts = jenisProduk.split(',').map(function (part) { return String(part || '').trim(); }).filter(Boolean);
    if (categoryParts.length && categoryParts.every(function (part) { return standardProductCategories.indexOf(part) !== -1; })) {
      jenisProduk = categoryParts.filter(function (part, index) { return categoryParts.indexOf(part) === index; }).join(', ');
    }
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    var sheet = getDb_().getSheetByName(CONFIG.SHEETS.PELANGGAN);
    if (!sheet || sheet.getLastRow() <= 1) return { success: false, message: 'Data pelanggan tidak ditemukan.' };
    var rows = sheet.getRange(2, 1, sheet.getLastRow() - 1, 5).getValues();
    for (var i = 0; i < rows.length; i++) {
      if (String(rows[i][0] || '').trim() !== id) continue;
      var rowIndex = i + 2;
      var safePhone = noHp ? "'" + noHp : '';
      sheet.getRange(rowIndex, 2, 1, 2).setValues([[nama, safePhone]]);
      sheet.getRange(rowIndex, 5).setValue(jenisProduk);
      clearApplicationCaches_();
      return { success: true, pelanggan: { id: id, nama: nama, noHp: noHp, tanggal: formatDateDisplay(rows[i][3]), jenisProduk: jenisProduk } };
    }
    return { success: false, message: 'ID pelanggan tidak ditemukan.' };
  } finally { lock.releaseLock(); }
}

/* ============================================================
   TRACKING PELANGGAN
   Mengambil seluruh transaksi dan kode lapak berdasarkan ID pelanggan.
   ============================================================ */
function getPelangganTracking(idPelanggan, token) {
  requireSession_(token);
  var id = String(idPelanggan || '').trim();
  if (!id) return { success: false, message: 'ID pelanggan wajib diisi.' };
  var ss = getDb_();
  var sheetPel = ss.getSheetByName(CONFIG.SHEETS.PELANGGAN);
  var sheetP = ss.getSheetByName(CONFIG.SHEETS.PENJUALAN);
  var sheetD = ss.getSheetByName(CONFIG.SHEETS.DETAIL);
  if (!sheetPel || !sheetP) return { success: false, message: 'Sheet pelanggan atau penjualan tidak ditemukan.' };
  var customer = null;
  if (sheetPel.getLastRow() > 1) {
    var customers = sheetPel.getRange(2, 1, sheetPel.getLastRow() - 1, 5).getValues();
    for (var i = 0; i < customers.length; i++) {
      if (String(customers[i][0] || '').trim() === id) {
        customer = { id: id, nama: String(customers[i][1] || ''), noHp: String(customers[i][2] || '').replace(/^'+/, ''), tanggal: formatDateDisplay(customers[i][3]), jenisProduk: String(customers[i][4] || '') };
        break;
      }
    }
  }
  if (!customer) return { success: false, message: 'Pelanggan tidak ditemukan.' };
  var detailMap = {};
  if (sheetD && sheetD.getLastRow() > 1) {
    var details = sheetD.getDataRange().getValues();
    for (var d = 1; d < details.length; d++) {
      var saleId = String(details[d][1] || '').trim();
      if (!saleId) continue;
      if (!detailMap[saleId]) detailMap[saleId] = [];
      detailMap[saleId].push({ idDetail: String(details[d][0] || ''), namaItem: String(details[d][3] || ''), kodeLapak: String(details[d][4] || ''), qty: Number(details[d][5]) || 0, harga: Number(details[d][6]) || 0, subtotal: Number(details[d][7]) || 0, catatan: String(details[d][8] || '') });
    }
  }
  var transactions = [];
  var categories = {};
  var totalNominal = 0;
  if (sheetP.getLastRow() > 1) {
    var sales = sheetP.getDataRange().getValues();
    for (var s = 1; s < sales.length; s++) {
      if (String(sales[s][3] || '').trim() !== id) continue;
      var rawDate = sales[s][2];
      var dateObj = rawDate instanceof Date ? rawDate : new Date(rawDate);
      var category = String(sales[s][5] || '').trim().toUpperCase();
      if (category) categories[category] = true;
      var saleId = String(sales[s][0] || '').trim();
      var source = String(sales[s][9] || '').trim();
      var total = Number(sales[s][7]) || 0;
      totalNominal += total;
      transactions.push({ idPenjualan: saleId, kodeStruk: String(sales[s][1] || ''), timestamp: rawDate instanceof Date && !isNaN(rawDate.getTime()) ? formatDateDisplay(rawDate) : String(rawDate || ''), timestampSort: isNaN(dateObj.getTime()) ? 0 : dateObj.getTime(), nama: String(sales[s][4] || ''), kategori: category, metodeBayar: String(sales[s][6] || ''), total: total, status: String(sales[s][8] || ''), sumberInput: source.toUpperCase() === 'IMPORT KRISNA ONLINE' ? 'Import Krisna Online' : 'Input Admin', items: detailMap[saleId] || [] });
    }
  }
  transactions.sort(function (a, b) { return b.timestampSort - a.timestampSort; });
  transactions.forEach(function (tx) { delete tx.timestampSort; });
  return { success: true, customer: customer, totalTransaksi: transactions.length, totalNominal: totalNominal, kategori: Object.keys(categories).sort(), transactions: transactions };
}

/* ============================================================

   SETTINGS / MENU

   \============================================================ */

function getMenu(token) {
  requireSession_(token);

  var cache =

    CacheService.getScriptCache();

  var cached =

    cache.get('PPM_MENU');

  if (cached) {

    try {

      return JSON.parse(cached);

    } catch (err) {}

  }

  var settings =

    getSettingsMap_();

  var menu = [];

  var keys = [

    'OPP',

    'OPR',

    'OPK',

    'TENDA',

    'TENDA PROMO',

    'MEJA',

    'FLAYERING',

    'EVENT'

  ];

  for (var i = 0; i < keys.length; i++) {

    var key = keys[i];

    if (

      settings[key] === undefined ||

      settings[key] === ''

    ) {

      continue;

    }

    var price =

      parseFloat(settings[key]);

    if (isNaN(price)) {

      price = 0;

    }

    menu.push({

      nama: key,

      harga: price,

      isArea:

        key === 'OPP' ||

        key === 'OPR' ||

        key === 'OPK' ||

        key === 'TENDA' ||

        key === 'TENDA PROMO' ||

        key === 'MEJA' ||
        
        key === 'EVENT'

    });

  }

  cache.put(

    'PPM_MENU',

    JSON.stringify(menu),

    CONFIG.CACHE_MENU_SECONDS

  );

  return menu;

}

function getQRIS(token) {
  requireSession_(token);

  var settings =

    getSettingsMap_();

  return {

    url:

      String(

        settings.QRIS_IMAGE_URL || ''

      )

  };

}

/* ============================================================

   ITEM VALIDATION + CALCULATION

   \============================================================ */

function validateAndCalculateItems_(items, settings) {
  if (!Array.isArray(items) || items.length === 0) throw new Error('Minimal satu item harus dipilih.');
  var calculatedItems = [], total = 0;
  for (var i = 0; i < items.length; i++) {
    var item = items[i] || {};
    var namaItem = String(item.namaItem || item.nama || '').trim().toUpperCase();
    if (!namaItem || settings[namaItem] === undefined) throw new Error('Item "' + namaItem + '" tidak ditemukan di pengaturan.');
    var manual = item.hargaManual !== undefined ? item.hargaManual : (item.harga !== undefined ? item.harga : '');
    var harga = namaItem === 'EVENT' && manual !== '' ? parseFloat(manual) : parseFloat(settings[namaItem]);
    if (isNaN(harga) || harga < 0) throw new Error('Harga item "' + namaItem + '" tidak valid.');
    var qty = Number(item.qty || 1);
    if (!isFinite(qty) || qty < 1 || qty > 999 || Math.floor(qty) !== qty) throw new Error('Qty item "' + namaItem + '" harus berupa angka 1-999.');
    var kodeLapak = String(item.kodeLapak || '').trim().toUpperCase();
    var wajibLapak = ['OPP','OPR','OPK','EVENT','TENDA','TENDA PROMO','MEJA'].indexOf(namaItem) !== -1;
    if (wajibLapak && !kodeLapak) throw new Error('Kode lapak wajib diisi untuk ' + namaItem + '.');
    var catatan = String(item.catatan || item.catat || '').trim();
    var subtotal = harga * qty; total += subtotal;
    calculatedItems.push({namaItem:namaItem,kodeLapak:kodeLapak,qty:qty,harga:harga,subtotal:subtotal,catatan:catatan});
  }
  return {items:calculatedItems,total:total};
}

function validateUniqueLapakThisWeek_(sheetP, sheetD, items, currentSaleId) {

  // ============================================================
  // ITEM YANG KODE LAPAKNYA HARUS UNIK
  // OPP, OPR, OPK, EVENT
  //
  // TENDA, TENDA PROMO, dan MEJA TIDAK ikut aturan unik.
  // ============================================================
  var UNIQUE_LAPAK_ITEMS = [
    'OPP',
    'OPR',
    'OPK',
    'EVENT'
  ];

  var lastP = sheetP.getLastRow();

  if (lastP <= 1) {
    return;
  }

  // Ambil data PENJUALAN
  var p = sheetP
    .getRange(
      2,
      1,
      lastP - 1,
      11
    )
    .getValues();

  var byId = {};

  for (var i = 0; i < p.length; i++) {

    var saleId = String(
      p[i][0] || ''
    ).trim();

    // Jangan membandingkan transaksi dengan dirinya sendiri
    if (
      currentSaleId &&
      saleId === String(currentSaleId)
    ) {
      continue;
    }

    if (!saleId) {
      continue;
    }

    byId[saleId] = p[i][2];
  }

  // ============================================================
  // AMBIL DETAIL PENJUALAN
  // ============================================================

  var lastD = sheetD.getLastRow();

  if (lastD <= 1) {
    return;
  }

  var d = sheetD
    .getRange(
      2,
      1,
      lastD - 1,
      Math.min(
        9,
        sheetD.getLastColumn()
      )
    )
    .getValues();

  // ============================================================
  // KUMPULKAN KODE LAPAK YANG SUDAH TERPAKAI
  // HANYA UNTUK OPP / OPR / OPK / EVENT
  // ============================================================

  var used = {};

  Object.keys(byId).forEach(function(id) {

    var saleDate = new Date(
      byId[id]
    );

    if (
      getWeekKey_(saleDate) !==
      getWeekKey_(new Date())
    ) {
      return;
    }

    for (
      var j = 0;
      j < d.length;
      j++
    ) {

      var detailSaleId = String(
        d[j][1] || ''
      ).trim();

      if (
        detailSaleId !== id
      ) {
        continue;
      }

      var namaItem = String(
        d[j][3] || ''
      )
        .trim()
        .toUpperCase();

      var kodeLapak = String(
        d[j][4] || ''
      )
        .trim()
        .toUpperCase();

      // Tidak ada kode lapak
      if (!kodeLapak) {
        continue;
      }

      // Hanya item tertentu yang dianggap unik
      if (
        UNIQUE_LAPAK_ITEMS.indexOf(
          namaItem
        ) === -1
      ) {
        continue;
      }

      used[kodeLapak] = true;
    }
  });

  // ============================================================
  // CEK ITEM YANG SEDANG AKAN DISIMPAN
  // ============================================================

  var seen = {};

  items.forEach(function(item) {

    var namaItem = String(
      item.namaItem ||
      item.nama ||
      ''
    )
      .trim()
      .toUpperCase();

    var kodeLapak = String(
      item.kodeLapak || ''
    )
      .trim()
      .toUpperCase();

    if (!kodeLapak) {
      return;
    }

    // TENDA / TENDA PROMO / MEJA
    // BOLEH memakai kode lapak yang sama.
    if (
      UNIQUE_LAPAK_ITEMS.indexOf(
        namaItem
      ) === -1
    ) {
      return;
    }

    // ==========================================================
    // CEK DENGAN TRANSAKSI SEBELUMNYA
    // ==========================================================

    if (used[kodeLapak]) {
      throw new Error(
        'Kode lapak ' +
        kodeLapak +
        ' sudah digunakan minggu ini untuk item ' +
        namaItem +
        '.'
      );
    }

    // ==========================================================
    // CEK DUPLIKAT DALAM TRANSAKSI YANG SAMA
    // ==========================================================

    if (seen[kodeLapak]) {
      throw new Error(
        'Kode lapak ' +
        kodeLapak +
        ' tidak boleh digunakan lebih dari sekali untuk OPP, OPR, OPK, atau EVENT dalam satu transaksi.'
      );
    }

    seen[kodeLapak] = true;
  });
}
/* ============================================================

   SIMPAN PENJUALAN

   \============================================================ */

function simpanPenjualan(payload, token) {
  requireSession_(token);

  payload =

    payload || {};

  var idPelanggan =

    String(

      payload.idPelanggan || ''

    ).trim();

  var nama =

    String(

      payload.nama || ''

    ).trim();

  var kategori =

    String(

      payload.kategori || ''

    ).trim().toUpperCase();

  var metodeBayar =

    String(

      payload.metodeBayar || ''

    ).trim().toUpperCase();

  var status = String(payload.status || 'SELESAI').trim().toUpperCase();

  if (['SELESAI','PENDING'].indexOf(status) === -1) throw new Error('Status harus SELESAI atau PENDING.');

  var items =

    Array.isArray(payload.items)

      ? payload.items

      : [];

  if (!idPelanggan) {

    throw new Error(

      'Pelanggan belum dipilih.'

    );

  }

  if (

    CONFIG.KATEGORI_VALID.indexOf(

      kategori

    ) === -1

  ) {

    throw new Error(

      'Kategori tidak valid.'

    );

  }

  if (

    CONFIG.METODE_BAYAR_VALID.indexOf(

      metodeBayar

    ) === -1

  ) {

    throw new Error(

      'Metode pembayaran tidak valid.'

    );

  }

  var lock =

    LockService.getScriptLock();

  lock.waitLock(10000);

  try {

    var ss = getDb_();

    var sheetP =

      ss.getSheetByName(

        CONFIG.SHEETS.PENJUALAN

      );

    var sheetD =

      ss.getSheetByName(

        CONFIG.SHEETS.DETAIL

      );

    var sheetPel =

      ss.getSheetByName(

        CONFIG.SHEETS.PELANGGAN

      );

    if (!sheetP || !sheetD) {

      throw new Error(

        'Sheet PENJUALAN atau DETAIL_PENJUALAN tidak ditemukan.'

      );

    }

    ensureDetailCatatanColumn_(sheetD);

    /*

     * Pastikan pelanggan benar-benar ada.

     */

    var customer =

      findPelangganById_(

        sheetPel,

        idPelanggan

      );

    if (!customer) {

      throw new Error(

        'Pelanggan dengan ID ' +

        idPelanggan +

        ' tidak ditemukan.'

      );

    }

    /*

     * Gunakan nama dari database.

     * Bukan nama mentah dari frontend.

     */

    nama =

      customer.nama;

    var settings =

      getSettingsMap_();

    var calculated =

      validateAndCalculateItems_(

        items,

        settings

      );

    validateUniqueLapakThisWeek_(sheetP, sheetD, calculated.items);

    var now =

      new Date();

    var random =

      Math.random()

        .toString(36)

        .substring(2, 7)

        .toUpperCase();

    var idPenjualan =

      'PENJ-' +

      formatDateCompact(now) +

      '-' +

      random;

    var kodeStruk =

      'STR-' +

      formatDateCompact(now) +

      '-' +

      random;

    /*

     * PENJUALAN

     */

    sheetP.appendRow([

      idPenjualan,

      kodeStruk,

      now,

      idPelanggan,

      nama,

      kategori,

      metodeBayar,

      calculated.total,

      status,

      'ADMIN',

      now

    ]);

    /*

     * DETAIL

     */

    var detailRows = [];

    for (

      var i = 0;

      i < calculated.items.length;

      i++

    ) {

      var item =

        calculated.items[i];

      var detailId =

        'DET-' +

        Date.now() +

        '-' +

        i +

        '-' +

        Math.random()

          .toString(36)

          .substring(2, 6);

      detailRows.push([

        detailId,

        idPenjualan,

        kodeStruk,

        item.namaItem,

        item.kodeLapak,

        item.qty,

        item.harga,

        item.subtotal,
        item.catatan

      ]);

    }

    if (detailRows.length) {

      sheetD

        .getRange(

          sheetD.getLastRow() + 1,

          1,

          detailRows.length,

          detailRows[0].length

        )

        .setValues(detailRows);

    }

    return {

      success: true,

      message:

        'Penjualan berhasil disimpan.',

      idPenjualan:

        idPenjualan,

      kodeStruk:

        kodeStruk,

      total:

        calculated.total,

      receiptData: {

        kodeStruk:

          kodeStruk,

        tglJam:

          formatDateDisplay(now),

        idPelanggan:

          idPelanggan,

        nama:

          nama,

        kategori:

          kategori,

        items:

          calculated.items.map(

            function(item) {

              return {

                namaItem:

                  item.namaItem,

                kodeLapak:

                  item.kodeLapak,

                qty:

                  item.qty,

                catatan:

                  item.catatan || ''

              };

            }

          )

      }

    };

  } finally {

    lock.releaseLock();

  }

}

/* ============================================================

   CARI PELANGGAN INTERNAL

   \============================================================ */

function findPelangganById_(

  sheet,

  idPelanggan

) {

  if (

    !sheet ||

    sheet.getLastRow() <= 1

  ) {

    return null;

  }

  var data =

    sheet

      .getRange(

        2,

        1,

        sheet.getLastRow() - 1,

        5

      )

      .getValues();

  for (var i = 0; i < data.length; i++) {

    if (

      String(data[i][0] || '').trim() ===

      idPelanggan

    ) {

      return {

        id:

          String(data[i][0] || ''),

        nama:

          String(data[i][1] || ''),

        noHp:

          String(data[i][2] || ''),

        tanggal:

          data[i][3],

        jenisProduk:

          String(data[i][4] || '')

      };

    }

  }

  return null;

}

/* ============================================================

   RIWAYAT

   \============================================================ */

function getRiwayat(keyword, kategoriFilter, sumberFilter, startDateFilter, endDateFilter, token) {
  requireSession_(token);
  var ss = getDb_();
  var sheetP = ss.getSheetByName(CONFIG.SHEETS.PENJUALAN);
  var sheetD = ss.getSheetByName(CONFIG.SHEETS.DETAIL);
  var sheetPel = ss.getSheetByName(CONFIG.SHEETS.PELANGGAN);
  if (!sheetP || sheetP.getLastRow() <= 1) return [];
  var detailMap = {};
  if (sheetD && sheetD.getLastRow() > 1) {
    var dData = sheetD.getDataRange().getValues();
    for (var d = 1; d < dData.length; d++) {
      var detailSaleId = String(dData[d][1] || '').trim();
      if (!detailSaleId) continue;
      if (!detailMap[detailSaleId]) detailMap[detailSaleId] = [];
      detailMap[detailSaleId].push({
        idDetail: String(dData[d][0] || ''),
        namaItem: String(dData[d][3] || ''),
        kodeLapak: String(dData[d][4] || ''),
        qty: Number(dData[d][5]) || 0,
        harga: Number(dData[d][6]) || 0,
        subtotal: Number(dData[d][7]) || 0,
        catatan: String(dData[d][8] || '')
      });
    }
  }
  var phoneMap = {};
  if (sheetPel && sheetPel.getLastRow() > 1) {
    var pelData = sheetPel.getDataRange().getValues();
    for (var p = 1; p < pelData.length; p++) {
      var pid = String(pelData[p][0] || '').trim();
      if (pid) phoneMap[pid] = String(pelData[p][2] || '').trim();
    }
  }
  var q = String(keyword || '').toLowerCase().trim();
  var category = String(kategoriFilter || 'ALL').trim().toUpperCase();
  var sourceFilter = String(sumberFilter || 'ALL').trim().toUpperCase();
  var startDate = String(startDateFilter || '').trim();
  var endDate = String(endDateFilter || '').trim();
  var tz = Session.getScriptTimeZone() || 'Asia/Jakarta';
  var pData = sheetP.getDataRange().getValues();
  var results = [];
  for (var i = 1; i < pData.length; i++) {
    var idPenjualan = String(pData[i][0] || '').trim();
    var kodeStruk = String(pData[i][1] || '').trim();
    var timestampRaw = pData[i][2];
    var timestampDate = timestampRaw instanceof Date ? timestampRaw : new Date(timestampRaw);
    var timestampSort = isNaN(timestampDate.getTime()) ? 0 : timestampDate.getTime();
    if (startDate || endDate) {
      if (isNaN(timestampDate.getTime())) continue;
      var transactionDay = Utilities.formatDate(timestampDate, tz, 'yyyy-MM-dd');
      if (startDate && transactionDay < startDate) continue;
      if (endDate && transactionDay > endDate) continue;
    }
    var idPelanggan = String(pData[i][3] || '').trim();
    var nama = String(pData[i][4] || '').trim();
    var kategori = String(pData[i][5] || '').trim().toUpperCase();
    var metodeBayar = String(pData[i][6] || '').trim();
    var total = Number(pData[i][7]) || 0;
    var status = String(pData[i][8] || '').trim();
    var diubahOleh = String(pData[i][9] || '').trim();
    var sourceType = diubahOleh.toUpperCase() === 'IMPORT KRISNA ONLINE' ? 'IMPORT_KRISNA' : 'ADMIN';
    var noHp = phoneMap[idPelanggan] || '';
    var items = detailMap[idPenjualan] || [];
    if (category !== 'ALL' && kategori !== category) continue;
    if (sourceFilter !== 'ALL' && sourceFilter !== sourceType) continue;
    var targetText = (kodeStruk + ' ' + idPelanggan + ' ' + nama + ' ' + noHp + ' ' + kategori + ' ' + metodeBayar + ' ' + status + ' ' + diubahOleh + ' ' + items.map(function (x) { return x.namaItem + ' ' + x.kodeLapak + ' ' + x.catatan; }).join(' ')).toLowerCase();
    if (q && targetText.indexOf(q) === -1) continue;
    results.push({
      idPenjualan: idPenjualan,
      kodeStruk: kodeStruk,
      timestamp: timestampRaw instanceof Date && !isNaN(timestampRaw.getTime()) ? formatDateDisplay(timestampRaw) : String(timestampRaw || ''),
      timestampSort: timestampSort,
      idPelanggan: idPelanggan,
      nama: nama,
      noHp: noHp,
      kategori: kategori,
      metodeBayar: metodeBayar,
      total: total,
      status: status,
      diubahOleh: diubahOleh,
      sumberInput: sourceType,
      items: items
    });
  }
  results.sort(function (a, b) { return b.timestampSort - a.timestampSort; });
  results.forEach(function (row) { delete row.timestampSort; });
  return results;
}

/* ============================================================
   UPDATE PENJUALAN
   \============================================================ */

function updatePenjualan(payload, token) {
  requireSession_(token);

  payload =

    payload || {};

  var idPenjualan =

    String(

      payload.idPenjualan || ''

    ).trim();

  var idPelanggan =

    String(

      payload.idPelanggan || ''

    ).trim();

  var kategori =

    String(

      payload.kategori || ''

    ).trim().toUpperCase();

  var metodeBayar =

    String(

      payload.metodeBayar || ''

    ).trim().toUpperCase();

  var items =

    Array.isArray(payload.items)

      ? payload.items

      : [];

  if (!idPenjualan) {

    throw new Error(

      'ID penjualan tidak ditemukan.'

    );

  }

  if (!idPelanggan) {

    throw new Error(

      'Pelanggan wajib dipilih.'

    );

  }

  if (

    CONFIG.KATEGORI_VALID.indexOf(

      kategori

    ) === -1

  ) {

    throw new Error(

      'Kategori tidak valid.'

    );

  }

  if (

    CONFIG.METODE_BAYAR_VALID.indexOf(

      metodeBayar

    ) === -1

  ) {

    throw new Error(

      'Metode pembayaran tidak valid.'

    );

  }

  var lock =

    LockService.getScriptLock();

  lock.waitLock(10000);

  try {

    var ss = getDb_();

    var sheetP =

      ss.getSheetByName(

        CONFIG.SHEETS.PENJUALAN

      );

    var sheetD =

      ss.getSheetByName(

        CONFIG.SHEETS.DETAIL

      );

    var sheetPel =

      ss.getSheetByName(

        CONFIG.SHEETS.PELANGGAN

      );

    if (!sheetP || !sheetD) {

      throw new Error(

        'Sheet transaksi tidak ditemukan.'

      );

    }

    ensureDetailCatatanColumn_(sheetD);

    var pLast =

      sheetP.getLastRow();

    if (pLast <= 1) {

      throw new Error(

        'Data penjualan kosong.'

      );

    }

    var pData =

      sheetP

        .getRange(

          2,

          1,

          pLast - 1,

          11

        )

        .getValues();

    var targetIndex = -1;

    for (

      var i = 0;

      i < pData.length;

      i++

    ) {

      if (

        String(pData[i][0] || '') ===

        idPenjualan

      ) {

        targetIndex = i;

        break;

      }

    }

    if (targetIndex === -1) {

      throw new Error(

        'Transaksi tidak ditemukan.'

      );

    }

    var customer =

      findPelangganById_(

        sheetPel,

        idPelanggan

      );

    if (!customer) {

      throw new Error(

        'Pelanggan tidak ditemukan.'

      );

    }

    var settings =

      getSettingsMap_();

    var calculated =

      validateAndCalculateItems_(

        items,

        settings

      );

    var now =

      new Date();

    /*

     * Perbaikan BUG:

     *

     * Sebelumnya ada:

     *

     * getRange(..., 6)

     * setValues([5 values])

     *

     * Itu salah.

     *

     * Sekarang langsung tulis kolom

     * yang memang diperlukan.

     */

    var sheetRow =

      targetIndex + 2;

    /*

     * Kolom:

     * 6 = KATEGORI

     * 7 = METODE_BAYAR

     * 8 = TOTAL

     * 9 = STATUS

     * 10 = DIUBAH_OLEH

     * 11 = UPDATED_AT

     */

    sheetP

      .getRange(

        sheetRow,

        6,

        1,

        6

      )

      .setValues([

        [

          kategori,

          metodeBayar,

          calculated.total,

          'SELESAI',

          'ADMIN',

          now

        ]

      ]);

    /*

     * Update pelanggan dan nama.

     */

    sheetP

      .getRange(

        sheetRow,

        4,

        1,

        2

      )

      .setValues([

        [

          idPelanggan,

          customer.nama

        ]

      ]);

    /*

     * Hapus detail lama.

     */

    var dLast =

      sheetD.getLastRow();

    if (dLast > 1) {

      var dData =

        sheetD

          .getRange(

            2,

            1,

            dLast - 1,

            8

          )

          .getValues();

      var rowsToDelete = [];

      for (

        var d = 0;

        d < dData.length;

        d++

      ) {

        if (

          String(

            dData[d][1] || ''

          ) === idPenjualan

        ) {

          rowsToDelete.push(d + 2);

        }

      }

      /*

       * Hapus dari bawah.

       */

      for (

        var r =

          rowsToDelete.length - 1;

        r >= 0;

        r--

      ) {

        sheetD.deleteRow(

          rowsToDelete[r]

        );

      }

    }

    /*

     * Tambahkan detail baru.

     */

    var kodeStruk =

      String(

        pData[targetIndex][1] || ''

      );

    var detailRows = [];

    for (

      var j = 0;

      j < calculated.items.length;

      j++

    ) {

      var item =

        calculated.items[j];

      var detailId =

        'DET-' +

        Date.now() +

        '-' +

        j +

        '-' +

        Math.random()

          .toString(36)

          .substring(2, 6);

      detailRows.push([

        detailId,

        idPenjualan,

        kodeStruk,

        item.namaItem,

        item.kodeLapak,

        item.qty,

        item.harga,

        item.subtotal,

        item.catatan || ''

      ]);

    }

    if (detailRows.length) {

      sheetD

        .getRange(

          sheetD.getLastRow() + 1,

          1,

          detailRows.length,

          detailRows[0].length

        )

        .setValues(detailRows);

    }

    return {

      success: true,

      message:

        'Transaksi berhasil diperbarui.',

      idPenjualan:

        idPenjualan,

      kodeStruk:

        kodeStruk,

      total:

        calculated.total,

      receiptData: {

        kodeStruk: kodeStruk,

        tglJam: formatDateDisplay(pData[targetIndex][2]),

        idPelanggan: idPelanggan,

        nama: String(pData[targetIndex][4] || ''),

        kategori: kategori,

        metodeBayar: metodeBayar,

        status: 'SELESAI',

        items: calculated.items.map(function(item) {

          return {namaItem:item.namaItem,kodeLapak:item.kodeLapak,qty:item.qty,catatan:item.catatan || ''};

        })

      }

    };

  } finally {

    lock.releaseLock();

  }

}

/* ============================================================

   DELETE PENJUALAN

   \============================================================ */

function deletePenjualan(

  idPenjualan, token) {
  requireSession_(token);

  idPenjualan =

    String(

      idPenjualan || ''

    ).trim();

  if (!idPenjualan) {

    throw new Error(

      'ID penjualan tidak ditemukan.'

    );

  }

  var lock =

    LockService.getScriptLock();

  lock.waitLock(10000);

  try {

    var ss = getDb_();

    var sheetP =

      ss.getSheetByName(

        CONFIG.SHEETS.PENJUALAN

      );

    var sheetD =

      ss.getSheetByName(

        CONFIG.SHEETS.DETAIL

      );

    if (!sheetP) {

      throw new Error(

        'Sheet PENJUALAN tidak ditemukan.'

      );

    }

    var pLast =

      sheetP.getLastRow();

    if (pLast <= 1) {

      throw new Error(

        'Transaksi tidak ditemukan.'

      );

    }

    var pData =

      sheetP

        .getRange(

          2,

          1,

          pLast - 1,

          1

        )

        .getValues();

    var targetRow = -1;

    for (

      var i = 0;

      i < pData.length;

      i++

    ) {

      if (

        String(

          pData[i][0] || ''

        ) === idPenjualan

      ) {

        targetRow =

          i + 2;

        break;

      }

    }

    if (targetRow === -1) {

      throw new Error(

        'Transaksi tidak ditemukan.'

      );

    }

    /*

     * Hapus detail terlebih dahulu.

     */

    if (

      sheetD &&

      sheetD.getLastRow() > 1

    ) {

      var dLast =

        sheetD.getLastRow();

      var dData =

        sheetD

          .getRange(

            2,

            1,

            dLast - 1,

            2

          )

          .getValues();

      for (

        var d = dData.length - 1;

        d >= 0;

        d--

      ) {

        if (

          String(

            dData[d][1] || ''

          ) === idPenjualan

        ) {

          sheetD.deleteRow(

            d + 2

          );

        }

      }

    }

    /*

     * Hapus transaksi utama.

     */

    sheetP.deleteRow(

      targetRow

    );

    return {

      success: true,

      message:

        'Transaksi berhasil dihapus.'

    };

  } finally {

    lock.releaseLock();

  }

}

/* ============================================================

   DASHBOARD

   \============================================================ */

function getDashboardData(token) {
  requireSession_(token);

  var ss = getDb_();
  var sheetP =
    ss.getSheetByName(
      CONFIG.SHEETS.PENJUALAN
    );
  var sheetPel =
    ss.getSheetByName(
      CONFIG.SHEETS.PELANGGAN
    );
  var totalPelanggan =
    sheetPel &&
    sheetPel.getLastRow() > 1
      ? sheetPel.getLastRow() - 1
      : 0;
  var omzetMingguIni = 0;
  var inputMingguIni = 0;
  var aktivitasTerbaru = [];
  if (

    sheetP &&

    sheetP.getLastRow() > 1

  ) {

    /*

     * Hanya ambil kolom yang dibutuhkan:

     *

     * B = KODE_STRUK

     * C = TIMESTAMP

     * E = NAMA

     * F = KATEGORI

     * H = TOTAL

     * I = STATUS

     */

    var lastRow =

      sheetP.getLastRow();

    var data =

      sheetP

        .getRange(

          2,

          2,

          lastRow - 1,

          8

        )

        .getValues();

    var now =

      new Date();

    var dayOfWeek =

      now.getDay();

    var distanceToMon =

      dayOfWeek === 0

        ? 6

        : dayOfWeek - 1;

    var startOfWeek =

      new Date(

        now.getFullYear(),

        now.getMonth(),

        now.getDate() -

          distanceToMon,

        0,

        0,

        0

      );

    for (

      var i = data.length - 1;

      i >= 0;

      i--

    ) {

      var row =

        data[i];

      var kodeStruk =

        String(row[0] || '');

      var rowDate =

        row[1] instanceof Date

          ? row[1]

          : new Date(row[1]);

      var nama =

        String(row[3] || '');

      var kategori =

        String(row[4] || '');

      var total =

        Number(row[6]) || 0;

      var status =

        String(row[7] || '')

          .toUpperCase();

              if (
          rowDate instanceof Date &&
          !isNaN(rowDate.getTime()) &&
          rowDate >= startOfWeek
        ) {
          // SEMUA transaksi dihitung sebagai omzet,
          // baik status SELESAI maupun PENDING.
          omzetMingguIni += total;
          inputMingguIni++;
        }

      if (

        aktivitasTerbaru.length < 5

      ) {

        aktivitasTerbaru.push({

          kodeStruk:

            kodeStruk,

          nama:

            nama,

          kategori:

            kategori,

          total:

            total,

          tanggal:

            formatDateDisplay(rowDate)

        });

      }

    }

  }

  return {

    totalPelanggan:

      totalPelanggan,

    omzetMingguIni:

      omzetMingguIni,

    inputMingguIni:

      inputMingguIni,

    aktivitasTerbaru:

      aktivitasTerbaru

  };

}

/* ============================================================

   LAPORAN

   \============================================================ */

function getLaporan(startDateStr, endDateStr, kategoriFilter, itemFilter, token) {
  requireSession_(token);
  var ss = getDb_();
  var sheetP = ss.getSheetByName(CONFIG.SHEETS.PENJUALAN);
  var sheetD = ss.getSheetByName(CONFIG.SHEETS.DETAIL);
  if (!sheetP || sheetP.getLastRow() <= 1) return {totalOmzet:0,totalTransaksi:0,totalInput:0,totalQty:0,items:[]};
  var start = parseDateInput_(startDateStr), end = parseDateInput_(endDateStr);
  if (!start || !end) throw new Error('Tanggal laporan tidak valid.');
  end.setHours(23,59,59,999);
  itemFilter = String(itemFilter || 'ALL').trim().toUpperCase();
  var detailMap = {};
  if (sheetD && sheetD.getLastRow() > 1) {
    var dData = sheetD.getDataRange().getValues();
    for (var d=1; d<dData.length; d++) {
      var did=String(dData[d][1]||'').trim(); if(!did) continue;
      if(!detailMap[did]) detailMap[did]=[];
      detailMap[did].push({namaItem:String(dData[d][3]||'').trim(),kodeLapak:String(dData[d][4]||'').trim(),qty:Number(dData[d][5])||0,harga:Number(dData[d][6])||0,subtotal:Number(dData[d][7])||0,catatan:String(dData[d][8]||'')});
    }
  }
  function matchItem(item){
    if(itemFilter==='ALL') return true;
    if(itemFilter==='TENDA') return item.namaItem==='TENDA' || item.namaItem==='TENDA PROMO';
    return item.namaItem===itemFilter;
  }
  var rows=[], grandTotal=0, totalQty=0, pData=sheetP.getDataRange().getValues();
  for(var i=1;i<pData.length;i++){
    var rowDate=pData[i][2] instanceof Date?pData[i][2]:new Date(pData[i][2]);
    if(isNaN(rowDate.getTime())||rowDate<start||rowDate>end) continue;
    var kategori=String(pData[i][5]||'').trim();
    if(kategoriFilter && kategoriFilter!=='ALL' && kategoriFilter!==kategori) continue;
    var id=String(pData[i][0]||'').trim(), allItems=detailMap[id]||[], matched=allItems.filter(matchItem);
    if(itemFilter!=='ALL' && !matched.length) continue;
    var amount=0; matched.forEach(function(x){amount+=x.subtotal; totalQty+=x.qty;});
    if(itemFilter==='ALL'){amount=Number(pData[i][7])||0; totalQty+=0;}
    grandTotal+=amount;
    rows.push({idPenjualan:id,kodeStruk:String(pData[i][1]||''),idPelanggan:String(pData[i][3]||''),nama:String(pData[i][4]||''),tanggal:formatDateDisplay(rowDate),kategori:kategori,metodeBayar:String(pData[i][6]||''),status:String(pData[i][8]||''),items:matched,summaryItems:matched.map(function(x){return x.namaItem+(x.kodeLapak?' ('+x.kodeLapak+')':'')+' x'+x.qty+(x.catatan?' — '+x.catatan:'');}).join(', '),total:amount});
  }
  rows.sort(function(a,b){return String(b.kodeStruk).localeCompare(String(a.kodeStruk));});
  return {totalOmzet:grandTotal,totalTransaksi:rows.length,totalInput:rows.length,totalQty:totalQty,itemFilter:itemFilter,items:rows};
}

/* ============================================================
   PDF LAPORAN
   \============================================================ */
function generatePDF(startDateStr, endDateStr, kategoriFilter, itemFilter, token) {
  requireSession_(token);
  var data=getLaporan(startDateStr,endDateStr,kategoriFilter,itemFilter,token);
  function esc(v){return String(v==null?'':v).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;').replace(/'/g,'&#39;');}
  var title=itemFilter==='TENDA'?'Tenda (termasuk Tenda Promo)':(itemFilter&&itemFilter!=='ALL'?itemFilter:'Semua Barang');
  var html='<!DOCTYPE html><html><head><meta charset="UTF-8"><style>@page{size:A4 landscape;margin:12mm}html,body{font-family:Arial,sans-serif;color:#111827}body{font-size:9pt}h1{text-align:center;font-size:18pt;margin:0 0 5px;font-weight:700}.subtitle{text-align:center;font-size:9pt;color:#555;margin-bottom:16px}table{width:100%;border-collapse:collapse;table-layout:fixed}th,td{border:1px solid #333;padding:6px 7px;vertical-align:top;word-wrap:break-word}th{background:#e5e7eb;text-align:center;font-size:8pt}td{font-size:8.5pt}.num{text-align:center;width:4%}.name{width:17%}.date{width:14%}.item{width:34%}.qty{width:8%;text-align:center}.lapak{width:13%}.total{width:14%;text-align:right}.summary{margin-top:15px;text-align:right;font-weight:700}</style></head><body><h1>PPM AKSES</h1><div class="subtitle">Laporan Riwayat Input<br>Periode: '+esc(startDateStr)+' s/d '+esc(endDateStr)+' | Kategori: '+esc(kategoriFilter||'ALL')+' | Barang: '+esc(title)+'</div><table><thead><tr><th class="num">No</th><th class="name">Nama</th><th class="date">Tanggal / Jam</th><th class="item">Barang / Catatan</th><th class="qty">Qty</th><th class="lapak">Nomor Lapak</th><th class="total">Total</th></tr></thead><tbody>';
  data.items.forEach(function(row,idx){
    var itemText=row.items.map(function(x){return esc(x.namaItem)+(x.catatan?' — '+esc(x.catatan):'');}).join('<br>')||'-';
    var qty=row.items.map(function(x){return x.qty;}).join('<br>')||'-';
    var lapak=row.items.map(function(x){return esc(x.kodeLapak||'-');}).join('<br>')||'-';
    html+='<tr><td class="num">'+(idx+1)+'</td><td class="name">'+esc(row.nama||'-')+'</td><td class="date">'+esc(row.tanggal||'-')+'</td><td class="item">'+itemText+'</td><td class="qty">'+qty+'</td><td class="lapak">'+lapak+'</td><td class="total">Rp '+esc(formatRupiah(row.total||0))+'</td></tr>';
  });
  html+='</tbody></table><div class="summary">Grand Total: Rp '+esc(formatRupiah(data.totalOmzet||0))+'<br>Total Qty: '+esc(data.totalQty||0)+'<br>Total Input: '+esc(data.totalInput||0)+'</div></body></html>';
  var blob=HtmlService.createHtmlOutput(html).getAs('application/pdf');
  var filename='Laporan_PPM_AKSES_'+startDateStr+'_sd_'+endDateStr+'.pdf'; blob.setName(filename);
  return {success:true,base64:Utilities.base64Encode(blob.getBytes()),filename:filename};
}

/* ============================================================
   HELPERS
   \============================================================ */

function previewKrisnaExcelImport(rawRows, transactionDate, token, manualMappings) {
  requireSession_(token);
  var ss = getDb_();
  var result = prepareKrisnaExcelImport_(ss, rawRows, transactionDate, manualMappings);
  return {
    success: true,
    date: result.dateText,
    validCount: result.validCount,
    errorCount: result.errorCount,
    totalAmount: result.totalAmount,
    rows: result.rows.map(function (r) {
      return {
        sourceRow: r.sourceRow,
        nama: r.nama,
        kodeLapak: r.kodeLapakRaw,
        kodeLapakParsed: r.codes,
        lapakQty: r.lapakQty,
        tendaQty: r.tendaQty,
        mejaQty: r.mejaQty,
        produk: r.produk,
        jenisProduk: r.jenisProduk,
        catatan: r.catatan,
        sourceKey: r.sourceKey || '',
        customerStatus: r.customerStatus,
        customerId: r.customerIdPreview || '',
        itemCount: r.items.length,
        subtotal: r.total,
        valid: r.errors.length === 0,
        errors: r.errors
      };
    }),
    mappingGroups: result.mappingGroups || []
  };
}

function commitKrisnaExcelImport(rawRows, transactionDate, token, manualMappings) {
  requireSession_(token);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  var ss;
  var sheetPel;
  var sheetP;
  var sheetD;
  var initialPel = 0;
  var initialP = 0;
  var initialD = 0;
  var wrote = false;
  var categoryUpdatesApplied = [];

  try {
    ss = getDb_();
    sheetPel = ss.getSheetByName(CONFIG.SHEETS.PELANGGAN);
    sheetP = ss.getSheetByName(CONFIG.SHEETS.PENJUALAN);
    sheetD = ss.getSheetByName(CONFIG.SHEETS.DETAIL);
    if (!sheetPel || !sheetP || !sheetD) {
      throw new Error('Sheet PELANGGAN, PENJUALAN, atau DETAIL_PENJUALAN tidak ditemukan.');
    }
    ensureDetailCatatanColumn_(sheetD);
    initialPel = sheetPel.getLastRow();
    initialP = sheetP.getLastRow();
    initialD = sheetD.getLastRow();

    // Validasi ulang di backend tepat sebelum penyimpanan.
    var prepared = prepareKrisnaExcelImport_(ss, rawRows, transactionDate, manualMappings);
    var validRows = prepared.rows.filter(function (r) { return r.errors.length === 0; });
    if (!validRows.length) {
      return {
        success: false,
        message: 'Tidak ada baris valid untuk diimpor. Periksa kesalahan pada pratinjau.',
        imported: 0,
        skipped: prepared.errorCount,
        errors: prepared.rows.filter(function (r) { return r.errors.length; }).map(function (r) {
          return { sourceRow: r.sourceRow, nama: r.nama, errors: r.errors };
        })
      };
    }

    var customers = sheetPel.getLastRow() > 1
      ? sheetPel.getRange(2, 1, sheetPel.getLastRow() - 1, 5).getValues()
      : [];
    var settings = getSettingsMap_();
    var now = new Date();
    var saleRows = [];
    var detailRows = [];
    var newCustomerByName = {};
    var existingCategoryUpdates = {};
    var imported = 0;

    validRows.forEach(function (r) {
      var nameKey = normalizeKrisnaName_(r.nama);
      var customerMatch = r.customerMatch;
      var customerId = '';
      var customerName = cleanKrisnaCustomerName_(r.nama);

      if (customerMatch) {
        customerId = customerMatch.id;
        customerName = cleanKrisnaCustomerName_(customerMatch.nama || r.nama);
        var update = existingCategoryUpdates[customerId];
        if (!update) {
          update = {
            rowIndex: customerMatch.rowIndex,
            oldValue: customerMatch.jenisProduk || '',
            value: customerMatch.jenisProduk || ''
          };
          existingCategoryUpdates[customerId] = update;
        }
        update.value = mergeKrisnaProductCategories_(update.value, r.jenisProduk);
      } else {
        var planned = newCustomerByName[nameKey];
        if (!planned) {
          planned = {
            id: r.customerIdPreview,
            nama: customerName,
            jenisProduk: r.jenisProduk || ''
          };
          if (!planned.id) throw new Error('ID pelanggan baru tidak berhasil ditentukan untuk ' + customerName + '.');
          newCustomerByName[nameKey] = planned;
        } else {
          planned.jenisProduk = mergeKrisnaProductCategories_(planned.jenisProduk, r.jenisProduk);
        }
        customerId = planned.id;
        customerName = planned.nama;
      }

      var idSeed = [r.dateText, r.sourceRow, r.sourceNameRaw || r.nama, r.kodeLapakRaw, r.lapakQty, r.tendaQty, r.mejaQty, r.produk, r.catatan].join('|');
      var shortHash = hashKrisnaImport_(idSeed).substring(0, 12).toUpperCase();
      var saleId = 'PENJ-IMP-KR-' + shortHash;
      var receiptCode = 'STR-IMP-KR-' + shortHash;
      var total = 0;
      var calculatedItems = [];

      r.items.forEach(function (item) {
        var price = Number(settings[item.namaItem]);
        if (!isFinite(price) || price < 0) {
          throw new Error('Harga ' + item.namaItem + ' belum tersedia pada PENGATURAN.');
        }
        var subtotal = price * item.qty;
        total += subtotal;
        calculatedItems.push({
          namaItem: item.namaItem,
          kodeLapak: item.kodeLapak,
          qty: item.qty,
          harga: price,
          subtotal: subtotal,
          catatan: r.catatan
        });
      });

      saleRows.push([
        saleId,
        receiptCode,
        r.transactionDate,
        customerId,
        customerName,
        'KRISNA',
        'CASH',
        total,
        'PENDING',
        'IMPORT KRISNA ONLINE',
        now
      ]);

      calculatedItems.forEach(function (item, index) {
        detailRows.push([
          'DET-IMP-' + shortHash + '-' + (index + 1),
          saleId,
          receiptCode,
          item.namaItem,
          item.kodeLapak,
          item.qty,
          item.harga,
          item.subtotal,
          item.catatan
        ]);
      });
      imported++;
    });

    var customerRows = Object.keys(newCustomerByName).map(function (key) {
      var customer = newCustomerByName[key];
      return [customer.id, customer.nama, '', prepared.transactionDate, customer.jenisProduk || ''];
    });

    // Batch write ke sheet utama. JENIS_PRODUK pelanggan baru berisi kategori hasil klasifikasi.
    if (customerRows.length) {
      wrote = true;
      sheetPel.getRange(sheetPel.getLastRow() + 1, 1, customerRows.length, 5).setValues(customerRows);
    }
    if (saleRows.length) {
      wrote = true;
      sheetP.getRange(sheetP.getLastRow() + 1, 1, saleRows.length, 11).setValues(saleRows);
    }
    if (detailRows.length) {
      wrote = true;
      sheetD.getRange(sheetD.getLastRow() + 1, 1, detailRows.length, 9).setValues(detailRows);
    }

    // Perbarui kategori pelanggan lama. Simpan nilai lama untuk rollback bila ada kegagalan.
    Object.keys(existingCategoryUpdates).forEach(function (id) {
      var update = existingCategoryUpdates[id];
      if (!update.rowIndex || String(update.value || '') === String(update.oldValue || '')) return;
      categoryUpdatesApplied.push({ rowIndex: update.rowIndex, oldValue: update.oldValue });
      wrote = true;
      sheetPel.getRange(update.rowIndex, 5).setValue(update.value);
    });

    return {
      success: true,
      imported: imported,
      skipped: prepared.errorCount,
      customerAdded: customerRows.length,
      customerCategoriesUpdated: categoryUpdatesApplied.length,
      detailCount: detailRows.length,
      totalAmount: saleRows.reduce(function (sum, row) { return sum + Number(row[7] || 0); }, 0),
      message: imported + ' transaksi berhasil diimpor; ' + customerRows.length + ' pelanggan baru dibuat; ' + categoryUpdatesApplied.length + ' kategori pelanggan diperbarui.' + (prepared.errorCount ? ' ' + prepared.errorCount + ' baris bermasalah dilewati.' : '')
    };
  } catch (err) {
    // Pulihkan kategori pelanggan yang sempat diperbarui dan hapus baris yang baru ditambahkan.
    categoryUpdatesApplied.slice().reverse().forEach(function (entry) {
      try { if (sheetPel) sheetPel.getRange(entry.rowIndex, 5).setValue(entry.oldValue); } catch (restoreError) {}
    });
    if (ss && wrote) {
      try { rollbackAddedRows_(sheetD, initialD); } catch (e1) {}
      try { rollbackAddedRows_(sheetP, initialP); } catch (e2) {}
      try { rollbackAddedRows_(sheetPel, initialPel); } catch (e3) {}
    }
    throw new Error('Impor Krisna Online gagal: ' + (err && err.message ? err.message : err));
  } finally {
    lock.releaseLock();
  }
}

function rollbackAddedRows_(sheet, initialLastRow) {
  if (!sheet) return;
  var last = sheet.getLastRow();
  var start = Number(initialLastRow || 0) + 1;
  if (last >= start) sheet.deleteRows(start, last - start + 1);
}

function prepareKrisnaExcelImport_(ss, rawRows, transactionDate, manualMappings) {
  if (!Array.isArray(rawRows) || !rawRows.length) throw new Error('File Excel kosong atau belum terbaca.');
  if (rawRows.length > 1000) throw new Error('Maksimal 1.000 baris per proses impor.');
  var dateText = String(transactionDate || '').trim();
  var dateMatch = dateText.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!dateMatch) throw new Error('Tanggal transaksi tidak valid.');
  var transactionDateObj = new Date(Number(dateMatch[1]), Number(dateMatch[2]) - 1, Number(dateMatch[3]), 12, 0, 0);
  if (isNaN(transactionDateObj.getTime()) || transactionDateObj.getFullYear() !== Number(dateMatch[1]) || transactionDateObj.getMonth() !== Number(dateMatch[2]) - 1 || transactionDateObj.getDate() !== Number(dateMatch[3])) {
    throw new Error('Tanggal transaksi tidak valid.');
  }

  var sheetPel = ss.getSheetByName(CONFIG.SHEETS.PELANGGAN);
  var sheetP = ss.getSheetByName(CONFIG.SHEETS.PENJUALAN);
  var sheetD = ss.getSheetByName(CONFIG.SHEETS.DETAIL);
  if (!sheetPel || !sheetP || !sheetD) throw new Error('Database PPM AKSES belum lengkap.');
  var customerData = sheetPel.getLastRow() > 1 ? sheetPel.getRange(2, 1, sheetPel.getLastRow() - 1, 5).getValues() : [];
  var customerByName = {};
  var customerById = {};
  var customerRecords = [];
  var maxNm = 0;
  customerData.forEach(function (row, index) {
    var id = String(row[0] || '').trim();
    var namaClean = cleanKrisnaCustomerName_(row[1]);
    var key = normalizeKrisnaName_(row[1]);
    var record = {
      id: id,
      nama: namaClean,
      noHp: String(row[2] || '').replace(/^'+/, '').trim(),
      jenisProduk: String(row[4] || '').trim(),
      rowIndex: index + 2,
      key: key
    };
    if (key) {
      if (!customerByName[key]) customerByName[key] = [];
      customerByName[key].push(record);
      customerRecords.push(record);
    }
    if (id) customerById[id] = record;
    var idMatch = id.toUpperCase().match(/^NM-(\d+)$/);
    if (idMatch) maxNm = Math.max(maxNm, Number(idMatch[1]) || 0);
  });
  manualMappings = manualMappings || {};

  var settings = getSettingsMap_();
  var existingSales = sheetP.getLastRow() > 1 ? sheetP.getRange(2, 1, sheetP.getLastRow() - 1, 11).getValues() : [];
  var salesById = {};
  var existingReceipts = {};
  var existingIds = {};
  existingSales.forEach(function (row) {
    var id = String(row[0] || '').trim();
    var receipt = String(row[1] || '').trim();
    var d = row[2] instanceof Date ? row[2] : new Date(row[2]);
    salesById[id] = d;
    if (receipt) existingReceipts[receipt] = true;
    if (id) existingIds[id] = true;
  });
  var existingDetails = sheetD.getLastRow() > 1 ? sheetD.getRange(2, 1, sheetD.getLastRow() - 1, Math.min(9, sheetD.getLastColumn())).getValues() : [];
  var usedLapak = {};
  var targetWeek = getWeekKey_(transactionDateObj);
  existingDetails.forEach(function (row) {
    var saleId = String(row[1] || '').trim();
    var saleDate = salesById[saleId];
    if (!saleDate || isNaN(saleDate.getTime()) || getWeekKey_(saleDate) !== targetWeek) return;
    var itemName = String(row[3] || '').trim().toUpperCase();
    var code = normalizeKrisnaCode_(row[4]);
    if (['OPP', 'OPR', 'OPK', 'EVENT'].indexOf(itemName) !== -1 && code) usedLapak[code] = true;
  });

  var rows = [];
  var plannedNewCustomers = {};
  rawRows.forEach(function (source, index) {
    source = Array.isArray(source) ? source : [];
    if (!source.some(function (v) { return String(v == null ? '' : v).trim() !== ''; })) return;
    // Bila file sumber mempunyai header, lewati baris header.
    var joined = source.slice(0, 6).join(' ').toLowerCase();
    if (index === 0 && /nama|kode lapak|produk jualan/.test(joined)) return;

    var explicitNote = '';
    for (var noteCol = 6; noteCol < source.length; noteCol++) {
      var noteValue = String(source[noteCol] == null ? '' : source[noteCol]).trim();
      if (noteValue) explicitNote = noteValue;
    }
    var sourceNameRaw = String(source[0] == null ? '' : source[0]).trim();
    var produkValue = String(source[5] == null ? '' : source[5]).trim();
    var normalizedProductCategory = getKrisnaProductCategory_(produkValue);
    var lapakQtyCellBlank = String(source[2] == null ? '' : source[2]).trim() === '';
    var r = {
      sourceRow: index + 1,
      sourceNameRaw: sourceNameRaw,
      nama: cleanKrisnaCustomerName_(sourceNameRaw),
      sourceKey: normalizeKrisnaName_(sourceNameRaw),
      kodeLapakRaw: String(source[1] == null ? '' : source[1]).trim(),
      lapakQty: parseKrisnaQty_(source[2], 'Lapak', true),
      tendaQty: parseKrisnaQty_(source[3], 'Tenda', false),
      mejaQty: parseKrisnaQty_(source[4], 'Meja', false),
      produk: produkValue,
      jenisProduk: normalizedProductCategory,
      catatan: explicitNote,
      codes: [],
      items: [],
      total: 0,
      errors: [],
      customerStatus: 'BELUM DIPERIKSA',
      customerIdPreview: '',
      customerMatch: null,
      customerCandidates: [],
      manualSelection: '',
      dateText: dateText,
      transactionDate: transactionDateObj
    };
    if (!r.nama) r.errors.push('Nama pelanggan kosong.');
    if (!r.kodeLapakRaw) r.errors.push('Kode lapak kosong.');
    if (r.tendaQty === null) r.errors.push('Kolom Tenda harus berupa bilangan bulat 0 atau lebih.');
    if (r.mejaQty === null) r.errors.push('Kolom Meja harus berupa bilangan bulat 0 atau lebih.');
    if (produkValue && !normalizedProductCategory) r.errors.push('Kategori jenis produk tidak berhasil ditentukan.');

    var codeResult = parseKrisnaLapakCodes_(r.kodeLapakRaw);
    r.codes = codeResult.codes;
    codeResult.errors.forEach(function (e) { r.errors.push(e); });
    if (lapakQtyCellBlank && r.codes.length) r.lapakQty = r.codes.length;
    if (r.lapakQty === null && !lapakQtyCellBlank) r.errors.push('Kolom Lapak harus berupa bilangan bulat positif.');
    if (r.lapakQty !== null && r.codes.length && r.lapakQty !== r.codes.length) {
      r.errors.push('Jumlah pada kolom Lapak (' + r.lapakQty + ') tidak sama dengan jumlah kode lapak (' + r.codes.length + ').');
    }
    if (r.tendaQty !== null && r.tendaQty > r.codes.length) {
      r.errors.push('Jumlah tenda tidak boleh melebihi jumlah lapak yang dipesan.');
    }

    var customerKey = normalizeKrisnaName_(r.nama);
    var customerMatches = customerByName[customerKey] || [];
    var manualKey = r.sourceKey || customerKey;
    var manualChoice = String(manualMappings[manualKey] || '').trim();
    r.customerCandidates = getKrisnaCustomerCandidates_(customerRecords, r.nama);
    if (manualChoice) r.manualSelection = manualChoice;

    if (manualChoice) {
      if (manualChoice === '__NEW__') {
        if (!plannedNewCustomers[customerKey]) {
          maxNm++;
          plannedNewCustomers[customerKey] = {
            id: 'NM-' + padNumber_(maxNm, 4),
            nama: r.nama,
            jenisProduk: r.jenisProduk
          };
        } else {
          plannedNewCustomers[customerKey].jenisProduk = mergeKrisnaProductCategories_(plannedNewCustomers[customerKey].jenisProduk, r.jenisProduk);
        }
        r.customerIdPreview = plannedNewCustomers[customerKey].id;
        r.customerStatus = 'Dipetakan manual — buat pelanggan baru ' + r.customerIdPreview;
      } else if (customerById[manualChoice]) {
        r.customerMatch = customerById[manualChoice];
        r.customerIdPreview = customerById[manualChoice].id;
        r.customerStatus = 'Dipetakan manual ke ID ' + customerById[manualChoice].id + ' — ' + customerById[manualChoice].nama;
      } else {
        r.errors.push('Pemetaan manual tidak valid. ID pelanggan ' + manualChoice + ' tidak ditemukan.');
        r.customerStatus = 'Pemetaan manual tidak valid';
      }
    } else if (customerMatches.length === 1) {
      r.customerMatch = customerMatches[0];
      r.customerIdPreview = customerMatches[0].id;
      r.customerStatus = 'Ditemukan ID ' + customerMatches[0].id + ' — gunakan pelanggan ini';
    } else if (customerMatches.length > 1) {
      r.errors.push('Nama cocok dengan beberapa ID pelanggan di database. Perlu diperiksa manual.');
      r.customerStatus = 'Nama ganda — pilih pelanggan secara manual';
    } else {
      if (!plannedNewCustomers[customerKey]) {
        maxNm++;
        plannedNewCustomers[customerKey] = {
          id: 'NM-' + padNumber_(maxNm, 4),
          nama: r.nama,
          jenisProduk: r.jenisProduk
        };
      } else {
        plannedNewCustomers[customerKey].jenisProduk = mergeKrisnaProductCategories_(plannedNewCustomers[customerKey].jenisProduk, r.jenisProduk);
      }
      r.customerIdPreview = plannedNewCustomers[customerKey].id;
      r.customerStatus = 'Belum cocok otomatis — akan buat ID baru ' + r.customerIdPreview + ' (bisa dipetakan manual)';
    }

    var itemCodeSeen = {};
    r.codes.forEach(function (code) {
      if (itemCodeSeen[code]) r.errors.push('Kode lapak ' + code + ' tercantum lebih dari sekali dalam baris ini.');
      itemCodeSeen[code] = true;
      var prefixMatch = code.match(/^([A-Z]+)/);
      var prefix = prefixMatch ? prefixMatch[1] : '';
      var itemName = ['A','B','E','F'].indexOf(prefix) !== -1 ? 'OPR' : (['C','D','G','H'].indexOf(prefix) !== -1 ? 'OPP' : '');
      if (!itemName) {
        r.errors.push('Awalan kode lapak ' + code + ' belum memiliki aturan OPP/OPR.');
      } else {
        r.items.push({ namaItem: itemName, kodeLapak: code, qty: 1 });
      }
    });
    // Tempatkan setiap tenda pada satu kode lapak berbeda; jangan menggandakan tenda.
    if (r.codes.length && r.tendaQty > 0) {
      for (var tentIndex = 0; tentIndex < r.tendaQty; tentIndex++) {
        r.items.push({ namaItem: 'TENDA', kodeLapak: r.codes[tentIndex], qty: 1 });
      }
    }
    // Meja boleh lebih dari satu; seluruh qty ditempatkan pada kode lapak pertama.
    if (r.codes.length && r.mejaQty > 0) r.items.push({ namaItem: 'MEJA', kodeLapak: r.codes[0], qty: r.mejaQty });

    r.items.forEach(function (item) {
      var price = Number(settings[item.namaItem]);
      if (!isFinite(price) || price < 0) {
        r.errors.push('Harga ' + item.namaItem + ' tidak tersedia di PENGATURAN.');
      } else {
        r.total += price * item.qty;
      }
    });

    var seed = [dateText, r.sourceRow, r.sourceNameRaw || r.nama, r.kodeLapakRaw, r.lapakQty, r.tendaQty, r.mejaQty, r.produk, r.catatan].join('|');
    var shortHash = hashKrisnaImport_(seed).substring(0, 12).toUpperCase();
    r.saleId = 'PENJ-IMP-KR-' + shortHash;
    r.receiptCode = 'STR-IMP-KR-' + shortHash;
    if (existingIds[r.saleId] || existingReceipts[r.receiptCode]) r.errors.push('Baris ini sudah pernah diimpor (kode transaksi sudah ada).');
    r.codes.forEach(function (code) {
      if (usedLapak[code]) r.errors.push('Kode lapak ' + code + ' sudah digunakan pada minggu transaksi yang dipilih.');
    });
    rows.push(r);
  });

  // Deteksi lapak ganda antarbaris dalam file yang sama.
  var owners = {};
  rows.forEach(function (r) {
    r.codes.forEach(function (code) {
      if (!owners[code]) owners[code] = [];
      owners[code].push(r.sourceRow);
    });
  });
  Object.keys(owners).forEach(function (code) {
    if (owners[code].length > 1) {
      var message = 'Kode lapak ' + code + ' muncul di beberapa baris Excel (' + owners[code].join(', ') + ').';
      rows.forEach(function (r) {
        if (owners[code].indexOf(r.sourceRow) !== -1 && r.errors.indexOf(message) === -1) r.errors.push(message);
      });
    }
  });

  var mappingGroupMap = {};
  rows.forEach(function (r) {
    var key = r.sourceKey || normalizeKrisnaName_(r.nama);
    if (!key) return;
    var group = mappingGroupMap[key];
    if (!group) {
      group = mappingGroupMap[key] = {
        sourceKey: key,
        displayName: r.nama,
        excelNames: [],
        rowRefs: [],
        selectedId: r.manualSelection || (r.customerMatch ? r.customerMatch.id : (r.customerIdPreview ? '__NEW__' : '')),
        status: r.customerStatus,
        candidates: r.customerCandidates || []
      };
    }
    if (r.sourceNameRaw && group.excelNames.indexOf(r.sourceNameRaw) === -1) group.excelNames.push(r.sourceNameRaw);
    group.rowRefs.push(r.sourceRow);
    if ((!group.candidates || !group.candidates.length) && r.customerCandidates && r.customerCandidates.length) group.candidates = r.customerCandidates;
    if (!group.selectedId && (r.manualSelection || r.customerMatch || r.customerIdPreview)) {
      group.selectedId = r.manualSelection || (r.customerMatch ? r.customerMatch.id : '__NEW__');
    }
    if (group.status === 'BELUM DIPERIKSA' && r.customerStatus) group.status = r.customerStatus;
  });
  var mappingGroups = Object.keys(mappingGroupMap).map(function (key) {
    var g = mappingGroupMap[key];
    g.rowRefs.sort(function (a, b) { return a - b; });
    return g;
  }).sort(function (a, b) {
    return String(a.displayName || '').localeCompare(String(b.displayName || ''), 'id', { sensitivity: 'base' });
  });

  var validCount = rows.filter(function (r) { return r.errors.length === 0; }).length;
  var errorCount = rows.length - validCount;
  var totalAmount = rows.reduce(function (sum, r) { return sum + (r.errors.length === 0 ? r.total : 0); }, 0);
  return { dateText: dateText, transactionDate: transactionDateObj, rows: rows, validCount: validCount, errorCount: errorCount, totalAmount: totalAmount, mappingGroups: mappingGroups };
}

function parseKrisnaQty_(value, label, requiredPositive) {
  var text = String(value == null ? '' : value).trim();
  if (!text) return requiredPositive ? null : 0;
  var n = Number(text.replace(',', '.'));
  if (!isFinite(n) || Math.floor(n) !== n || n < (requiredPositive ? 1 : 0) || n > 999) return null;
  return n;
}

function parseKrisnaLapakCodes_(value) {
  var raw = String(value == null ? '' : value).toUpperCase().trim();
  var result = { codes: [], errors: [] };
  if (!raw) return result;
  // Koma, titik koma, garis miring, baris baru, dan spasi dapat memisahkan kode.
  // Bentuk singkat seperti A115,116 tetap mewarisi awalan A pada kode kedua.
  var parts = raw.replace(/[,;\n\/]+/g, ' ').trim().split(/\s+/).filter(Boolean);
  var previousPrefix = '';
  parts.forEach(function (part) {
    var match = part.match(/^([A-Z]+)[-]?([0-9]+)$/);
    if (match) {
      previousPrefix = match[1];
      result.codes.push(match[1] + match[2]);
      return;
    }
    var shorthand = part.match(/^([0-9]+)$/);
    if (shorthand && previousPrefix) {
      result.codes.push(previousPrefix + shorthand[1]);
      return;
    }
    result.errors.push('Format kode lapak "' + part + '" tidak dikenali.');
  });
  return result;
}

function normalizeKrisnaCode_(value) {
  return String(value == null ? '' : value).toUpperCase().trim().replace(/\s+/g, '');
}

function cleanKrisnaCustomerName_(value) {
  // Angka 1/2 di ujung nama pada file online adalah penanda struk, bukan bagian nama.
  return String(value == null ? '' : value).trim().replace(/\s+[12]$/, '').replace(/\s+/g, ' ');
}

function normalizeKrisnaName_(value) {
  return cleanKrisnaCustomerName_(value).toLowerCase().trim().replace(/\s+/g, ' ');
}

function getKrisnaProductCategory_(value) {
  var raw = String(value == null ? '' : value).toLowerCase().trim().replace(/\s+/g, ' ');
  if (!raw) return '';
  if (/^(kuliner|fashion|aksesori|aksesories|aksesoris|accessories|lainnya)$/.test(raw)) {
    if (raw === 'aksesori' || raw === 'aksesories' || raw === 'aksesoris' || raw === 'accessories') return 'Aksesori';
    return raw.charAt(0).toUpperCase() + raw.slice(1);
  }
  var foodTerms = ['makanan','kuliner','roti','basreng','sayur','buah','dessert','brownies','roll','juss','jus','banana','susu','salad','ayam','sate','salak','pisang','matcha','kebab','cake','bowl','dawet','lumpia','tebu','dimsum','cincau','donat','risol','makaroni','kukis','ketupat','ktupat','ubi','sus','bacang','eskrim','es krim','nasi','kopi','kerak','potacik','moci','mochi','bolen','susu','makanan','dubai','dubay','dawet','pudding','puding','minuman','teh','cokelat','coklat','nasi cokot'];
  var fashionTerms = ['fashion','thrift','pakaian','pkaian','baju','celana','daster','tas','rok','hijab','kerudung','kaos','dress','busana'];
  var accessoryTerms = ['aksesori','aksesories','aksesoris','accessor','ganci','gantungan','jepet','kuku','gelang','kalung','cincin','bros','anting','jepit'];
  function containsTerm_(terms) {
    return terms.some(function (term) {
      var escaped = term.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
      return new RegExp('(^|[^a-z])' + escaped + '([^a-z]|$)').test(raw);
    });
  }
  if (containsTerm_(foodTerms)) return 'Kuliner';
  if (containsTerm_(fashionTerms)) return 'Fashion';
  if (containsTerm_(accessoryTerms)) return 'Aksesori';
  return 'Lainnya';
}

function mergeKrisnaProductCategories_(existing, incoming) {
  var categories = [];
  function addCategory_(value) {
    var text = String(value == null ? '' : value).trim();
    if (!text) return;
    text.split(/[;,|]+/).forEach(function (part) {
      var rawPart = String(part || '').trim();
      if (!rawPart || /^(krisna|batara|bima)$/i.test(rawPart)) return;
      var category = getKrisnaProductCategory_(rawPart);
      if (category && categories.indexOf(category) === -1) categories.push(category);
    });
  }
  addCategory_(existing);
  addCategory_(incoming);
  return categories.join(', ');
}

function getKrisnaCustomerCandidates_(customerRecords, value) {
  var key = normalizeKrisnaName_(value);
  if (!key) return [];
  var tokens = key.split(' ').filter(Boolean);
  var scored = [];
  (customerRecords || []).forEach(function (record) {
    if (!record || !record.key) return;
    var candidateKey = record.key;
    var score = 0;
    if (candidateKey === key) score = 100;
    else if (candidateKey.indexOf(key) !== -1 || key.indexOf(candidateKey) !== -1) score = 80;
    else {
      var overlap = 0;
      tokens.forEach(function (token) { if (token && candidateKey.indexOf(token) !== -1) overlap++; });
      if (overlap) score = 40 + Math.min(30, overlap * 10);
      if (tokens.length && candidateKey.charAt(0) === key.charAt(0)) score += 5;
    }
    if (score > 0) {
      scored.push({
        id: record.id,
        nama: record.nama,
        noHp: record.noHp || '',
        jenisProduk: record.jenisProduk || '',
        score: score
      });
    }
  });
  scored.sort(function (a, b) {
    if (b.score !== a.score) return b.score - a.score;
    return String(a.nama || '').localeCompare(String(b.nama || ''), 'id', { sensitivity: 'base' });
  });
  var used = {};
  var result = [];
  scored.forEach(function (item) {
    if (used[item.id]) return;
    used[item.id] = true;
    result.push({ id: item.id, nama: item.nama, noHp: item.noHp, jenisProduk: item.jenisProduk });
  });
  return result.slice(0, 8);
}

function hashKrisnaImport_(value) {
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(value), Utilities.Charset.UTF_8);
  return Utilities.base64EncodeWebSafe(digest).replace(/=+$/g, '');
}
