/** Kirjoittaa debug-viestin `log`-nimetyn alueen loppuun. */
function db(value)
{
  writeToEndOfRange(value,  'log')
}

function onkoArvo(value) {
  return value != "";
}

function onkoJasen(row) {
  return row[7] >= 1
}

function onkoNimi(row) {
  return row[1] == value
}

function getBetween(str, after, before)
{
  return str.substring(str.indexOf(after)+after.length, str.indexOf(before)-1).trim()
}


/**
 * Muuntaa 2D-taulukon (otsikkorivi + data) avain-arvo-rakenteeksi.
 *
 * Esim. [[A,B],[1,2]] -> {A:[1], B:[2]}
 */
function transposeToDict(array)
{
  let temp = array[0].map((_, colIndex) => array.map(row => row[colIndex]));
  var output = {}
  for (i = 0; i < temp.length; i++)
  {
    output[temp[i][0]] = temp[i].slice(1)
  }
  return output
}

/**
 * Muuntaa sarakepohjaisen olion takaisin 2D-taulukoksi.
 */
function dictToRange(dict)
{
  var output = []
  for (const [key, value] of Object.entries(dict)) 
  {
    output.push([key].concat(value))
  }

  return output[0].map((_, colIndex) => output.map(row => row[colIndex]));
}

/** Hakee sarakkeen indeksin otsikkoriviltä. */
function getColumn(values, columnName)
{
  var col = 0
  for (col = 0; values[0].length; col++)
    if (values[0][col] == columnName)
      return col
  console.log("column name " + columnName + " no present in values")
  return null
}

function getRow(values, rowName)
{
  var row = 0
  for (row = 0; values.length; row++)
    if (values[row][0] == rowName)
      return 0
  console.log("row name " + rowName + " no present in values")
  return null
}

function col(values, row, columnName)
{
  return values[row][getColumn(values, columnName)]
}

function row(values, col, rowName)
{
  return values[getRow(values, rowName)][col]
}

/** Poistaa merkkijonon alusta ylimääräiset nollat. */
function removeLeadingZeros(str)
{
  // Regex to remove leading
  // zeros from a string
  const regex = new RegExp("^0+(?!$)",'g');

  // Replaces the matched
  // value with given string
  str = str.toString().replaceAll(regex, "");

  return str
}

function testShrink()
{
  shrinkNRToValues("Bills")
}

function expandNRToData(namedRange, data)
{
  const ss = SpreadsheetApp.getActiveSpreadsheet();

//  let fValues = data.filter(r => r.every((x) => x == ""));

  let nr = ss.getRangeByName(namedRange)
  var h  = nr.getHeight(); 
  var row= nr.getRow(); 
  var w  = nr.getWidth(); 
  var col= nr.getColumn(); 
  var sh = nr.getSheet(); 
  var howMany = data.length

  var updateNR = sh.getRange(row,col, h+Math.abs(h-howMany),w);
  ss.setNamedRange(namedRange,updateNR); 
}

/**
 * Pienentää nimetyn alueen poistamalla lopusta täysin tyhjät rivit.
 */
function shrinkNRToValues(namedRange)
{
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let values = ss.getRangeByName(namedRange).getValues()
  let fValues = values.filter(r => r.every((x) => x == ""));

  let nr = ss.getRangeByName(namedRange)
  var h  = nr.getHeight(); 
  var row= nr.getRow(); 
  var w  = nr.getWidth(); 
  var col= nr.getColumn(); 
  var sh = nr.getSheet(); 
  var howMany = fValues.length

  var updateNR = sh.getRange(row,col,h-howMany,w);
  ss.setNamedRange(namedRange,updateNR); 
}

function addRowToNR(namedRange, howMany = 1){
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  let nr = ss.getRangeByName(namedRange)
  var h  = nr.getHeight(); 
  var row= nr.getRow(); 
  var w  = nr.getWidth(); 
  var col= nr.getColumn(); 
  var sh = nr.getSheet(); 

  var updateNR = sh.getRange(row,col,h+howMany,w);
  ss.setNamedRange(namedRange,updateNR); 

  return ss.getRangeByName(namedRange).getValues();
}

function setRowToNR(namedRange, row)
{
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let values = addRowToNR(namedRange)
  try {
    values[values.length-1] = row
    ss.getRangeByName(namedRange).setValues(values)
  }
  catch (except)
  {
    db('Could not add row to range:' + except.toString())
    addRowToNR(namedRange, -1)
  }
}

/** Lisää useita rivejä nimetyn alueen loppuun. */
function setRowsToNR(namedRange, rows)
{
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let values = ss.getRangeByName(namedRange).getValues();
  addRowToNR(namedRange, rows.length)
  values = values.concat(rows)
  ss.getRangeByName(namedRange).setValues(values);
}

function stringToHash(string) {

    let hash = 0;

    if (string.length == 0) return hash;

    for (i = 0; i < string.length; i++) {
        char = string.charCodeAt(i);
        hash = ((hash << 5) - hash) + char;
        hash = hash & hash;
    }

    return hash;
}

/** Lukee nimetyn alueen arvot ja suodattaa ne annetulla funktiolla. */
function valuesFromRange(range, filterFunc) {
  return SpreadsheetApp.getActive().getRangeByName(range).getValues().filter(filterFunc)
}

function writeToEndOfRange(value, range) {
  let row = getFirstEmptyRowFromRange(range)
  let rng = SpreadsheetApp.getActive().getRangeByName(range)
  let values = rng.getValues()
  //for (let i = 0; i < value.length; i++)
  values[row][0] = value
  rng.setValues(values)
}

/** Kirjoittaa taulukon arvot nimetyn alueen ensimmäisestä tyhjästä rivistä alkaen. */
function writeArrayToEndOfRange(value, range) {
  let row = getFirstEmptyRowFromRange(range)
  let rng = SpreadsheetApp.getActive().getRangeByName(range)
  let values = rng.getValues()
  for (let i = 0; i < value.length; i++)
    values[row+i][0] = value[i]
  rng.setValues(values)
}

function getFirstEmptyRowFromRange(range) {
  return findFromRange(range, '')
}

function findFromRange(range, str) {
  var spr = SpreadsheetApp.getActiveSpreadsheet();
  var column = spr.getRange(range);
  var values = column.getValues(); // get all data in one call
  var ct = 0;
  while ( values[ct] && values[ct][0] != str ) {
    ct++;
  }
  return (ct);
}

/** Kevyt placeholder-korvaus: {0}, {1}, ... */
function strFormat(str, args)
{
  return str.replace(/{(\d+)}/g, (match, index) => args[index])
}


/**
 * Tests if a file exists within a given folder.
 * 
 * @param {string} fileName - Name of the file to test for.
 * @param {object} objFolder - Folder object in which to search.
 * @return {boolean} true if found in folder, false if not.
 */
function fileExists_(fileName, objFolder) {

  let files = objFolder.getFilesByName(fileName);

  while (files.hasNext()) {
    let file = files.next();
    console.log(`${file.getName()} already exists.`)
    return true;
  }
  return false;
}

/** 
 * Returns folder named in folderName parameter. 
 * Checks if folder already exists,  creates it if it doesn't.
 *
 * @param {string} folderName - Name of the Drive folder. 
 * @return {object} Google Drive Folder
 */
function getFolder_(folderName) {

  // Gets the primary folder for the application.
  const parentFolder = getApplicationFolder_();

  // Iterates subfolders to check if folder already exists.
  const subFolders = parentFolder.getFolders();
  while (subFolders.hasNext()) {
    let folder = subFolders.next();

    // Returns the existing folder if found.
    if (folder.getName() === folderName) {
      return folder;
    }
  }
  // Creates a new folder if one doesn't already exist.
  return parentFolder.createFolder(folderName)
    .setDescription(`Karlu created`);
}

function getApplicationFolder_() {

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var SSID=ss.getId();

  var fileInDrive = DriveApp.getFolderById(SSID);
  return fileInDrive.getParents().next()
}



/**
 * Palauttaa aliansion nimellä tai luo sen, jos puuttuu.
 */
function getFolderByName_(folderName) {

  // Gets the Drive Folder of where the current spreadsheet is located.
  const ssId = SpreadsheetApp.getActiveSpreadsheet().getId();
  const parentFolder = DriveApp.getFileById(ssId).getParents().next();

  var folders = []
  // Iterates the subfolders to check if the PDF folder already exists.
  const subFolders = parentFolder.getFolders();
  while (subFolders.hasNext()) {
    let folder = subFolders.next();

    folders.push(folder.getName())
    // Returns the existing folder if found.
    if (folder.getName() === folderName) {
      return folder;
    }
  }
  // Creates a new folder if one does not already exist.
  return parentFolder.createFolder(folderName)
    .setDescription(`Vuoden ` + folderName + 'Jäsenkortit');
}


/**
 * Creates a PDF for the customer given sheet.
 * @param {string} ssId - Id of the Google Spreadsheet
 * @param {object} sheet - Sheet to be converted as PDF
 * @param {string} pdfName - File name of the PDF being created
 * @return {file object} PDF file as a blob
 */
/**
 * Luo annetusta sheetistä PDF-tiedoston Driveen.
 */
function createPDF(ssId, sheet, pdfName) {
  const fr = 1, fc = 1, lc = 5, lr = 7;
  const url = "https://docs.google.com/spreadsheets/d/" + ssId + "/export" +
    "?format=pdf&" +
    "size=statement&" +
    "fzr=true&" +
    "portrait=false&" +
    "fitw=true&" +
    "gridlines=false&" +
    "printtitle=false&" +
    "top_margin=0.5&" +
    "bottom_margin=0.25&" +
    "left_margin=0.5&" +
    "right_margin=0.5&" +
    "horizontal_alignment=CENTER&" + 
    "vertical_alignment=MIDDLE&" + 
    "scale=2&" + // fit to width
    "sheetnames=false&" +
    "pagenum=UNDEFINED&" +
    "attachment=true&" +
    "gid=" + sheet.getSheetId() + '&' +
    "r1=" + fr + "&c1=" + fc + "&r2=" + lr + "&c2=" + lc;

  const params = { method: "GET", headers: { "authorization": "Bearer " + ScriptApp.getOAuthToken() } };
  const blob = UrlFetchApp.fetch(url, params).getBlob().setName(pdfName + '.pdf');

  // Gets the folder in Drive where the PDFs are stored.
  const folder = getFolderByName_(new Date().getFullYear().toString());

  const pdfFile = folder.createFile(blob);
  return pdfFile;
}

function fileIdFromUrl(url)
{
  return url.match(/[-\w]{25,}(?!.*[-\w]{25,})/)
}

function pad(num, size) {
    num = num.toString();
    while (num.length < size) num = "0" + num;
    return num;
}

/** Luo virtuaaliviivakoodin annetusta laskudatasta. */
function teeVVK(tiliN, summa, viite, eraPaiva)
{
  let p = 4
  let p1 = tiliN
  let p2 = pad(Math.floor(summa), 6)
  let p3 = pad(Math.round((summa-Math.floor(summa))*100), 2)
  let p4 = pad(viite, 20)
  let p5 = pad(eraPaiva.getFullYear()-2000, 2) + pad(eraPaiva.getMonth()+1, 2) + pad(eraPaiva.getDate(), 2)
  return p+p1+p2+p3+p4+p5
}

/** Luo suomalaisen viitenumeron lasku- ja jäsennumerosta. */
function teeViite(lasku, jasenNro) {
   var pohja = ''+ lasku + '' + pad(jasenNro, 4)
 
   // tarkistetta käytetään painotetun summan laskemiseen
   var tarkiste = 0;
   //  tänne sijoitetaan lopullinen, muotoiltu merkkijono:
   var muotoiltu="";
   // Tarvittavat kertoimet löytyvät tästä:
   var kerroin = "731";
   // Käydään merkkijono läpi lopusta alkuun:
   for( var i=pohja.length - 1, j=0, k=1 ; i >= 0 ; i--, j++, k++) {
       // Käsiteltävä merkki:
       var merkki = pohja.charAt(i, 10);
       // Lasketaan painotettua summaa:
       tarkiste += parseInt(kerroin.charAt( j % 3 ), 10)
                   * parseInt(merkki);
       // Muotoillaan samalla tulosmerkkijonoa:
       if( k%5 == 0) {
           muotoiltu = "" + muotoiltu;
       }
       muotoiltu = merkki + muotoiltu;
   }
   // Muodostetaan tarkistusnumero
   tarkiste = (10 - tarkiste % 10) % 10;
   // Palautetaan täydellinen viitenumero:
   return muotoiltu + tarkiste.toString();
}
