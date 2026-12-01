// PPM AKSES | Utils.gs

function getWeekKey_(date) {
  date = date || new Date();
  var d = new Date(date.getFullYear(), date.getMonth(), date.getDate());
  var day = d.getDay();
  var diff = day === 0 ? -6 : 1 - day;
  d.setDate(d.getDate() + diff);
  return Utilities.formatDate(d, Session.getScriptTimeZone() || 'Asia/Jakarta', 'yyyy-MM-dd');
}

function normalizeSearch_(value) {

  return String(value || '')

    .toLowerCase()

    .trim()

    .replace(/\s+/g, ' ');

}

function normalizePhone_(value) {

  var phone =

    String(value || '')

      .replace(/\D/g, '');

  if (

    phone.indexOf('62') === 0

  ) {

    phone =

      '0' +

      phone.substring(2);

  }

  if (

    phone.indexOf('8') === 0

  ) {

    phone =

      '0' +

      phone;

  }

  return phone;

}

function formatDateDisplay(date) {

  if (!date) {

    return '-';

  }

  var d =

    date instanceof Date

      ? date

      : new Date(date);

  if (

    isNaN(d.getTime())

  ) {

    return '-';

  }

  return (

    padNumber_(d.getDate(), 2) +

    '/' +

    padNumber_(d.getMonth() + 1, 2) +

    '/' +

    d.getFullYear() +

    ' ' +

    padNumber_(d.getHours(), 2) +

    ':' +

    padNumber_(d.getMinutes(), 2)

  );

}

function formatDateCompact(date) {

  var d =

    date instanceof Date

      ? date

      : new Date(date);

  return (

    d.getFullYear() +

    padNumber_(d.getMonth() + 1, 2) +

    padNumber_(d.getDate(), 2) +

    padNumber_(d.getHours(), 2) +

    padNumber_(d.getMinutes(), 2) +

    padNumber_(d.getSeconds(), 2)

  );

}

function parseDateInput_(value) {

  value =

    String(value || '')

      .trim();

  if (!value) {

    return null;

  }

  var parts =

    value.split('-');

  if (parts.length !== 3) {

    return null;

  }

  var year =

    parseInt(parts[0], 10);

  var month =

    parseInt(parts[1], 10) - 1;

  var day =

    parseInt(parts[2], 10);

  if (

    isNaN(year) ||

    isNaN(month) ||

    isNaN(day)

  ) {

    return null;

  }

  return new Date(

    year,

    month,

    day,

    0,

    0,

    0,

    0

  );

}

function padNumber_(

  number,

  length

) {

  var value =

    String(number);

  while (

    value.length < length

  ) {

    value =

      '0' + value;

  }

  return value;

}

function formatRupiah(number) {

  number =

    Number(number) || 0;

  return number

    .toLocaleString(

      'id-ID'

    );

}

function escapeHtml_(value) {

  return String(value || '')

    .replace(/&/g, '&')

    .replace(/</g, '<')

    .replace(/>/g, '>')

    .replace(/"/g, '"')

    .replace(/'/g, '&#39;');

}

/* ============================================================
   IMPORT MASSAL KRISNA ONLINE
   Menambahkan transaksi dari Excel tanpa mengubah struktur sheet.
   ============================================================ */
