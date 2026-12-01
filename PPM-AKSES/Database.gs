// PPM AKSES | Database.gs

/* ============================================================

   CONFIG

   \============================================================ */

var CONFIG = {

  SPREADSHEET_ID_PROPERTY: 'SPREADSHEET_ID',

  SHEETS: {

    ADMIN: 'ADMIN',

    PELANGGAN: 'PELANGGAN',

    PENJUALAN: 'PENJUALAN',

    DETAIL: 'DETAIL_PENJUALAN',

    PENGATURAN: 'PENGATURAN'

  },

  SESSION_DURATION: 21600, // 6 jam

  KATEGORI_VALID: [

    'BATARA',

    'KRISNA',

    'BIMA'

  ],

  METODE_BAYAR_VALID: [

    'CASH',

    'QRIS'

  ],

  CACHE_MENU_SECONDS: 300,

  CACHE_SETTINGS_SECONDS: 300

};

/* ============================================================

   DATABASE

   \============================================================ */

function getDb_() {

  var props = PropertiesService.getScriptProperties();

  var spreadsheetId = props.getProperty(

    CONFIG.SPREADSHEET_ID_PROPERTY

  );

  if (spreadsheetId) {

    return SpreadsheetApp.openById(spreadsheetId);

  }

  var active = SpreadsheetApp.getActiveSpreadsheet();

  if (active) {

    return active;

  }

  throw new Error(

    'Spreadsheet database tidak ditemukan. Jalankan setupDatabase_() terlebih dahulu.'

  );

}

/* ============================================================

   WEB APP

   \============================================================ */

function ensureSheet_(ss, name, headers) {

  var sheet = ss.getSheetByName(name);

  if (!sheet) {

    sheet = ss.insertSheet(name);

  }

  if (sheet.getLastRow() === 0) {

    sheet

      .getRange(1, 1, 1, headers.length)

      .setValues([headers]);

  }

  return sheet;

}

function setupDatabase_() {

  var ss = getDb_();

  /* ADMIN */

  var adminSheet = ensureSheet_(

    ss,

    CONFIG.SHEETS.ADMIN,

    [

      'USERNAME',

      'PASSWORD_HASH',

      'STATUS'

    ]

  );

  if (adminSheet.getLastRow() <= 1) {
    var props = PropertiesService.getScriptProperties();
    var adminUsername = props.getProperty('INITIAL_ADMIN_USERNAME');
    var adminPassword = props.getProperty('INITIAL_ADMIN_PASSWORD');
    if (!adminUsername || !adminPassword || adminPassword.length < 12) {
      throw new Error('Set INITIAL_ADMIN_USERNAME and INITIAL_ADMIN_PASSWORD (min. 12 characters) in Script Properties.');
    }

    adminSheet.appendRow([

      adminUsername,
      passwordDigest_(adminPassword),

      'ACTIVE'

    ]);

  }

  /* PELANGGAN */

  ensureSheet_(

    ss,

    CONFIG.SHEETS.PELANGGAN,

    [

      'ID_PELANGGAN',

      'NAMA',

      'NO_HP',

      'TANGGAL_DIDAFTARKAN',

      'JENIS_PRODUK'

    ]

  );

  /* PENJUALAN */

  ensureSheet_(

    ss,

    CONFIG.SHEETS.PENJUALAN,

    [

      'ID_PENJUALAN',

      'KODE_STRUK',

      'TIMESTAMP',

      'ID_PELANGGAN',

      'NAMA',

      'KATEGORI',

      'METODE_BAYAR',

      'TOTAL',

      'STATUS',

      'DIUBAH_OLEH',

      'UPDATED_AT'

    ]

  );

  /* DETAIL */

  ensureSheet_(

    ss,

    CONFIG.SHEETS.DETAIL,

    [

      'ID_DETAIL',

      'ID_PENJUALAN',

      'KODE_STRUK',

      'NAMA_ITEM',

      'KODE_LAPAK',

      'QTY',

      'HARGA',

      'SUBTOTAL',
      'CATATAN'

    ]

  );

  /* PENGATURAN */

  var settingsSheet = ensureSheet_(

    ss,

    CONFIG.SHEETS.PENGATURAN,

    [

      'KEY',

      'VALUE'

    ]

  );

  if (settingsSheet.getLastRow() <= 1) {

    var defaultSettings = [

      ['OPP', '30000'],

      ['OPR', '50000'],

      ['TENDA', '50000'],

      ['TENDA PROMO', '45000'],

      ['MEJA', '15000'],

      ['FLAYERING', '30000'],

      ['OPK', '10000'],
      ['EVENT', '0'],

      [

        'QRIS_IMAGE_URL',

        'https\://via.placeholder.com/300x300?text=QRIS'

      ]

    ];

    settingsSheet

      .getRange(

        2,

        1,

        defaultSettings.length,

        2

      )

      .setValues(defaultSettings);

  }

  clearApplicationCaches_();

  return {

    success: true,

    message: 'Database PPM AKSES berhasil disiapkan.'

  };

}

/* ============================================================

   CACHE

   \============================================================ */

function clearApplicationCaches_() {

  var cache = CacheService.getScriptCache();

  cache.remove('PPM_MENU');

  cache.remove('PPM_SETTINGS');

}

/* ============================================================

   SESSION

   \============================================================ */

function getSettingsMap_() {

  var cache =

    CacheService.getScriptCache();

  var cached =

    cache.get('PPM_SETTINGS');

  if (cached) {

    try {

      return JSON.parse(cached);

    } catch (err) {}

  }

  var ss = getDb_();

  var sheet =

    ss.getSheetByName(

      CONFIG.SHEETS.PENGATURAN

    );

  var result = {};

  if (

    !sheet ||

    sheet.getLastRow() <= 1

  ) {

    return result;

  }

  var data =

    sheet

      .getRange(

        2,

        1,

        sheet.getLastRow() - 1,

        2

      )

      .getValues();

  for (var i = 0; i < data.length; i++) {

    var key =

      String(data[i][0] || '').trim();

    if (!key) {

      continue;

    }

    result[key] = data[i][1];

  }

  cache.put(

    'PPM_SETTINGS',

    JSON.stringify(result),

    CONFIG.CACHE_SETTINGS_SECONDS

  );

  return result;

}

function ensureDetailCatatanColumn_(sheet) {
  var lastCol = sheet.getLastColumn();
  if (lastCol < 9) {
    sheet.getRange(1, 9).setValue('CATATAN');
  }
}

function clearMenuCache_() {
  CacheService.getScriptCache().remove('PPM_MENU');
  CacheService.getScriptCache().remove('PPM_SETTINGS');
}
