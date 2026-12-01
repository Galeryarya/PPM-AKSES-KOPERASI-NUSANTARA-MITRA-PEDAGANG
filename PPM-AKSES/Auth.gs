// PPM AKSES | Auth.gs

function loginAdmin(username, password) {

  username = String(username || '').trim();

  password = String(password || '');

  if (!username || !password) {

    return {

      success: false,

      message: 'Username dan password wajib diisi.'

    };

  }

  var ss = getDb_();

  var sheet = ss.getSheetByName(

    CONFIG.SHEETS.ADMIN

  );

  if (!sheet || sheet.getLastRow() <= 1) {

    return {

      success: false,

      message: 'Data Admin belum tersedia.'

    };

  }

  var data = sheet

    .getRange(

      2,

      1,

      sheet.getLastRow() - 1,

      3

    )

    .getValues();

  for (var i = 0; i < data.length; i++) {

    var savedUsername =

      String(data[i][0] || '').trim();

    var savedPassword =

      String(data[i][1] || '');

    var status =

      String(data[i][2] || 'ACTIVE')

        .trim()

        .toUpperCase();

    if (

      savedUsername === username &&

      savedPassword === passwordDigest_(password)

    ) {

      if (status !== 'ACTIVE') {

        return {

          success: false,

          message: 'Akun Admin tidak aktif.'

        };

      }

      var token =

        'SESS_' + Utilities.getUuid() + Utilities.getUuid();

      var sessionData = {

        username: username,

        createdAt: Date.now()

      };

      CacheService

        .getScriptCache()

        .put(

          token,

          JSON.stringify(sessionData),

          CONFIG.SESSION_DURATION

        );

      return {

        success: true,

        token: token,

        username: username

      };

    }

  }

  return {

    success: false,

    message: 'Username atau password salah.'

  };

}

function validateSession(token) {

  if (!token) {

    return {

      valid: false

    };

  }

  var cached =

    CacheService

      .getScriptCache()

      .get(token);

  if (!cached) {

    return {

      valid: false

    };

  }

  try {

    var session = JSON.parse(cached);

    return {

      valid: true,

      username: session.username || 'admin'

    };

  } catch (err) {

    return {

      valid: false

    };

  }

}

function logout(token) {

  if (token) {

    CacheService

      .getScriptCache()

      .remove(token);

  }

  return {

    success: true

  };

}

function logoutSession(token) {

  return logout(token);

}

/**

 * Dipertahankan untuk keamanan internal.

 *

 * BELUM dipaksa ke seluruh fungsi publik agar

 * kompatibel dengan Index.html yang sekarang.

 */

function requireSession_(token) {

  if (!token) {

    throw new Error(

      'Sesi tidak ditemukan. Silakan login kembali.'

    );

  }

  var cached =

    CacheService

      .getScriptCache()

      .get(token);

  if (!cached) {

    throw new Error(

      'Sesi telah berakhir. Silakan login kembali.'

    );

  }

  try {

    return JSON.parse(cached);

  } catch (err) {

    throw new Error(

      'Sesi tidak valid.'

    );

  }

}

/* ============================================================

   PELANGGAN

   \============================================================ */


// Basic digest for portfolio setup; not a production-grade password KDF.
function passwordDigest_(password) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(password), Utilities.Charset.UTF_8).map(function(b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}
