// PPM AKSES | Code.gs

function doGet() {

  return HtmlService

    .createTemplateFromFile('Index').evaluate()

    .setTitle('PPM AKSES')

    .addMetaTag(

      'viewport',

      'width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no'

    );

}

/* ============================================================

   OPTIONAL INCLUDE

   \============================================================ */

function include_(filename) {

  return HtmlService

    .createHtmlOutputFromFile(filename)

    .getContent();

}

/* ============================================================

   SHEET SETUP

   \============================================================ */
