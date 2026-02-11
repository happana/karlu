// Aseta false, jos haluat testata sähköpostien muodostuksen ilman lähetystä.
const SEND_EMAILS = true

const jasenMaksuSaate = 'Karjalohjan urheilijat ry:n jäsenmaksu vuodelle {0}'

const tilioteFolder = 'Tiliotteet'
const eventsFolder = 'Tapahtumat'

const laskuSubject = '{0}Lasku / {1} / {2}'

const vaihdaPerhe = 'Mikäli haluat vaihtaa jäsenenyytesi perhejäsenyydeksi, maksa 15€ sijaan 30€<br><br>'
const laskuBody = 'Hei, {0}<br><br>{1}<br><br> Tässä maksutiedot:<br>Saaja: Karjalohjan Urheilijat ry<br>Tilinumero: FI17 5410 0220 5170 91 , BIC: OKOYFIHH<br>Viite: {2}<br>Summa: {3}<br>Eräpäivä: {4}<br>Virtuaaliviivakoodi: {5}<br><br>{6}Liikunnallisin terveisin,<br>Karjalohjan Urheilijat'

const mobilePayLink = '<a href = https://mobilepay.fi/Yrityksille/Maksulinkki/maksulinkki-vastaus?phone=10308&amount={0}&comment={1}&lock=1>Mobilepay maksu</a>'



const tiliNro = '1754100220517091'

function Test()
{


}

/**
 * Tuo tapahtumien osallistujalistat (CSV) Drive-kansiosta taulukkoon.
 *
 * Jokainen tiedosto käsitellään vain kerran: käsitellyt file-id:t kirjataan
 * nimettyyn alueeseen `ImportedFiles`.
 */
function importEvents() {
  let folder = getFolder_(eventsFolder)
  let cvsFiles = folder.getFilesByType(MimeType.CSV);
  let oldFiles = valuesFromRange("ImportedFiles", onkoArvo).flat()
  let filesProcessed = []

  while (cvsFiles.hasNext()) {

    let csvFile = cvsFiles.next();
    if (oldFiles.indexOf(csvFile.getId()) != -1)
      continue

    let isSuccess = processEventCsv(csvFile);

    if (isSuccess) {
      filesProcessed.push(csvFile.getId());
      db(`Successfully processed: ${csvFile.getName()}`);

    } else if (!isSuccess) {
      db(`Not processed: ${csvFile.getName()}`);
    }
  }
  writeArrayToEndOfRange(filesProcessed, 'ImportedFiles')
}

/**
 * Luo uuden tapahtumasivun `<template>`-pohjasta ja kirjoittaa CSV-datan sinne.
 *
 * @param {GoogleAppsScript.Drive.File} csvFile
 * @param {boolean} hasHeader Poistetaanko ensimmäinen rivi datasta.
 * @returns {boolean} true jos käsittely onnistui.
 */
function processEventCsv(csvFile, hasHeader = false) {
  try {

    // Parses CSV file into data array.
    let data = Utilities.parseCsv(csvFile.getBlob().getDataAsString('UTF-16'),'\t');

    // Omits header row if application variable CSV_HEADER_EXIST is set to 'true'.
    if (hasHeader) {
      data.splice(0, 1);
    }


    var destination = SpreadsheetApp.openById(SpreadsheetApp.getActiveSpreadsheet().getId());
    let sheet = SpreadsheetApp.getActive().getSheetByName('<template>').copyTo(destination)

    let eventName = getBetween(csvFile.getName(), 'Guest list ', '.csv')
    sheet.setName(eventName)
    sheet.showSheet()

    // Gets the row and column coordinates for next available range in the spreadsheet. 
    let startRow = 1;
    let startCol = 8;
    // Determines the incoming data size.
    let numRows = data.length;
    let numColumns = data[0].length;

    // Appends data into the sheet.
    sheet.getRange(startRow, startCol, numRows, numColumns).setValues(data);
    return true; // Success.
  } catch (error) {
    db(error.toString())
    return false; // Failure. Checks for CSV data file error.
  }
}

/**
 * Lukee Gmailista uudet jäsenhakemukset ja lisää puuttuvat henkilöt
 * jäsenrekisteriin (`JasenTaulukko`).
 */
function checkNewMembers() {
  var members = GmailApp.search('ilmoitan [Karlu] Contacts - new submission').map(function(item) { return item.getMessages()[0].getPlainBody()})
 
  var spr = SpreadsheetApp.getActiveSpreadsheet();
  var jasenluettelo = spr.getRange('JasenTaulukko').getValues()
  var nimiluettelo = jasenluettelo.map(function(item){ return item[1] });

  shrinkNRToValues('JasenTaulukko')
  let uudet = []
  let jnro = parseInt(jasenluettelo.at(-1)[0])
  for (var i = 0; i < members.length; i++)
  {
    let sukunimi = getBetween(members[i], 'Sukunimi:', 'Etunimi:')
    let etunimi = getBetween(members[i], 'Etunimi:', 'Syntymävuosi')
    let svuosi = getBetween(members[i], 'Syntymävuosi (vvvv):', 'Puhelinnumero:')
    let phone = getBetween(members[i], 'Puhelinnumero:', 'Jäsenyyden hallintaan käytettävä sähköposti:')
    let email = getBetween(members[i], 'sähköposti:', 'Huoltajan')

    // Lomaketekstin avainsanat -> jäsenluokka.
    // Ilmoitan perhejäsenyyden 4
    // Ilmoitan itseni jäseneksi 1
    // Ilmoitan jäseneksi alle 2
    // Ilmoitan itseni kannatusjäseneksi 3
    
    var jasentyyppi = 0
    if (members[i].indexOf('perhejäsenyyden') != -1)
      jasentyyppi = 4
    else if (members[i].indexOf('itseni jäseneksi') != -1)
      jasentyyppi = 1
    else if (members[i].indexOf('jäseneksi alle') != -1)
      jasentyyppi = 2
    else if (members[i].indexOf('itseni kannatusjäseneksi') != -1)
      jasentyyppi = 3
    
    let kokonimi = etunimi + ' ' + sukunimi
    let alreadyJasen = (nimiluettelo.indexOf(kokonimi) == -1) ? false : true
    
    if (alreadyJasen == false)
    {
        let uusiJasen = [[jnro+uudet.length+1, //Jäsennumero
                      kokonimi, // Nimi
                      Utilities.formatDate(new Date(), "GMT+", "dd.MM.yyyy"), // Liittynyt
                      phone, //Puhelin
                      email, // Sähköposti
                      jasentyyppi, //Jäsen
                      svuosi, //Syntymävuosi
                      "",
                      ""]] 
        uudet = uudet.concat(uusiJasen)
    }
  }
  setRowsToNR('JasenTaulukko', uudet)
  //spr.getRange('Members').setValues(jasenluettelo)
}

/**
 * Luo laskurivit aktiivisen Laskut-välilehden syötealueen perusteella.
 */
function LuoLaskut() {
  const subjectAlue = 'B2'
  const osallistujaAlue = 'B9:B49'
  const hintaAlue = 'E9:E49'
  const saateAlue= 'B4'
  const emailAlue= 'C9:C49'
  const jasenNroAlue = 'D9:D49'
  const laskutLuotuAlue = 'F9:F49'
  const erapaivaAlue = 'B7'

  shrinkNRToValues('Bills')
  var laskut = SpreadsheetApp.getActive().getRangeByName('Bills').getValues()
  let laskunNro = laskut.length

  var spr = SpreadsheetApp.getActiveSpreadsheet();
  var osallistujat = spr.getRange(osallistujaAlue).getValues();
  var emailit = spr.getRange(emailAlue).getValues();
  var jasenNro = spr.getRange(jasenNroAlue).getValues();
  var hinnat = spr.getRange(hintaAlue).getValues();
  var laskutLuotu = spr.getRange(laskutLuotuAlue).getValues();
  var saate = spr.getRange(saateAlue).getValues()[0][0];
  var subject = spr.getRange(subjectAlue).getValues()[0][0];
  var erapaivaPost = spr.getRange(erapaivaAlue).getValues()[0][0];



  var bills = []

  for (var i = 0; i < osallistujat.length; i++) 
  {
    if (osallistujat[i][0] == "" || laskutLuotu[i][0] != "")
      continue

    var nimi = osallistujat[i][0]
    var email = emailit[i][0]
    var jnumero = jasenNro[i][0]
    var hinta = hinnat[i][0]
    var erapaiva = new Date();
    erapaiva.setDate(erapaiva.getDate()+erapaivaPost);

    let viite = teeViite(laskunNro, jnumero)
    let vvk = teeVVK(tiliNro, hinta, viite, erapaiva)

    bills = bills.concat([[laskunNro, viite, vvk, jnumero, nimi, email, subject, saate, hinta, erapaiva, 0,0,0]])
    laskutLuotu[i][0] = 1
    laskunNro += 1
  }
  
  shrinkNRToValues('Bills')
  setRowsToNR('Bills', bills)

  spr.getRange(laskutLuotuAlue).setValues(laskutLuotu)
}

function createContactsFromCurrentJasenluettelo()
{
  var spr = SpreadsheetApp.getActiveSpreadsheet();
  var jasenTaulukko = spr.getRange('JasenTaulukko').getValues();

  for (var i = 0; i < jasenTaulukko.length; i++)
  {
    if (jasenTaulukko[i][getColumn(jasenTaulukko, "Eronnut")] == "")
    {
      var resource = {
      names: [
        {
          givenName: jasenTaulukko[i][getColumn(jasenTaulukko, "Nimi")]
        }
      ],
      emailAddresses: [
        {
          value: jasenTaulukko[i][getColumn(jasenTaulukko, "Sähköposti")]
        }
      ]
      };
      //create contact
      People.People.createContact(resource);
      return
    }
  }
}

function removeEronneetFromJasenLuettelo()
{
  var spr = SpreadsheetApp.getActiveSpreadsheet();
  var eronneetNro = spr.getRange('Eronneet').getValues().map(function(column){ return column[0];});
  var jasenTaulukko = spr.getRange('JasenTaulukko').getValues();
  for (var i = 0; i < eronneetNro.length; i++)
  {
    for (var j = 0; j < jasenTaulukko.length; j++)
    {
      if (eronneetNro[i] == jasenTaulukko[j][0])
      {
        jasenTaulukko[j][12] = 2024
      }
    }
  }
  spr.getRange("JasenTaulukko").setValues(jasenTaulukko)
}

function checkPaidMembers()
{
  shrinkNRToValues('JäsenkorttiData')


  var spr = SpreadsheetApp.getActiveSpreadsheet()
  var vuosi = spr.getRangeByName('Vuosi').getValue()
  var alreadyBrought = spr.getRange("JäsenkorttiData").getValues().map(function(column){ return column[0];});

  var jasenTaulukko = transposeToDict(spr.getRange("JasenTaulukko").getValues())
  var laskut = transposeToDict(SpreadsheetApp.getActive().getRangeByName('Bills').getValues())

  var uudet = {'Jäsenet':[],
                'Sähköposti':[],
                'Vuosi': [],
                'Jäsen':[],
                'Url':[],
                'Lähetetty':[]
                }

  for (var i = 0; i < laskut['LaskuNro'].length; i++)
  {
    if (laskut['Maksanut'][i] == 1 && laskut['Selite'][i].indexOf('äsenmaksu') != -1 && laskut['Selite'][i].indexOf(vuosi) != -1)
    {
      if (alreadyBrought.indexOf(laskut['Nimi'][i]) != -1)
        continue
      
      jIndex = jasenTaulukko['Nimi'].indexOf(laskut['Nimi'][i])
      uudet['Jäsenet'].push(laskut['Nimi'][i])
      uudet['Vuosi'].push(vuosi)
      uudet['Sähköposti'].push(laskut['Email'][i])
      uudet['Jäsen'].push(jasenTaulukko['Jäsen'][jIndex])
    }
  }
  let data = dictToRange(uudet).splice(1)

  setRowsToNR('JäsenkorttiData', data)
}

function createMemberBills()
{
  var selitteet = [
    'Jäsenmaksu aikuinen/ ' + vuosi,
    'Jäsenmaksu lapselle / ' + vuosi,
    'Kannatusjäsenmaksu / ' + vuosi,
    'Jäsenmaksu perhe / ' + vuosi
    ]

  var spr = SpreadsheetApp.getActiveSpreadsheet()
  var vuosi = spr.getRangeByName('Vuosi').getValue()

  shrinkNRToValues('Bills')
  shrinkNRToValues('JasenTaulukko')
  var laskut = SpreadsheetApp.getActive().getRangeByName('Bills').getValues()
  let laskunNro = laskut.length

  let saate = 'Karjalohjan urheilijat ry:n jäsenmaksu vuodelle ' + vuosi

  var erapaiva = new Date();
  erapaiva.setDate(erapaiva.getDate()+14);

  let members = transposeToDict(spr.getRangeByName('JasenTaulukko').getValues())
  let hinnasto = spr.getRangeByName('JäsenHinta').getValues()

  let bills = []
  for (var i = 0; i < members['Nimi'].length; i++)
  {
    if (members['LaskuLuotu'][i] >= vuosi || members['Eronnut'][i] != "")
      continue

    let jasenNro = members['Jäsennumero'][i]
    let nimi = members['Nimi'][i]
    let jasentyyppi = members['Jäsen'][i]
    let email = members['Sähköposti'][i]
    let hinta = col(hinnasto, jasentyyppi, vuosi)

    members['LaskuLuotu'][i] = vuosi

    let viite = teeViite(laskunNro, jasenNro)
    let vvk = teeVVK(tiliNro, hinta, viite, erapaiva)

    bills = bills.concat([[laskunNro, viite, vvk, jasenNro, nimi, email, selitteet[parseInt(jasentyyppi-1)], saate, hinta, erapaiva, 0, 0, 0]])
  }
  shrinkNRToValues('Bills')
  setRowsToNR('Bills', bills)
  spr.getRangeByName('JasenTaulukko').setValues(members)
}



/**
 * Tuo OP:n CSV-tiliotteet ja lisää vain aiemmin käsittelemättömät tiedostot.
 */
function importCsv_OP() {
  let folder = getFolder_(tilioteFolder)

  let cvsFiles = folder.getFilesByType(MimeType.CSV);

  let oldFiles = valuesFromRange("ImportedFiles", onkoArvo).flat()

  let filesProcessed = []

  while (cvsFiles.hasNext()) {

    let csvFile = cvsFiles.next();
    if (oldFiles.indexOf(csvFile.getId()) != -1)
      continue

    let isSuccess = processCsv_(csvFile);

    if (isSuccess) {
      // Moves the processed file to the processed folder to prevent future duplicate data imports.
      //csvFile.moveTo(folderProcessed);
      // Logs the successfully processed file to the filesProcessed array.
      filesProcessed.push(csvFile.getId());
      db(`Successfully processed: ${csvFile.getName()}`);

    } else if (!isSuccess) {
      // Doesn't move the unsuccesfully processed file so that it can be corrected and reprocessed later.
      // Logs the unsuccessfully processed file to the filesNotProcessed array.
      //filesNotProcessed.push(csvFile.getName());
      db(`Not processed: ${csvFile.getName()}`);
    }
  }
  
  SpreadsheetApp.getActive().getRangeByName('Tilitapahtumat').removeDuplicates();
  writeArrayToEndOfRange(filesProcessed, 'ImportedFiles')
}

function processCsv_(csvFile, hasHeader = true) {

  try {
    // Gets the first sheet of the destination spreadsheet.
    let sheet = SpreadsheetApp.getActive().getSheetByName("Tilitapahtumat");

    // Parses CSV file into data array.
    let data = Utilities.parseCsv(csvFile.getBlob().getDataAsString(),';');

    // Omits header row if application variable CSV_HEADER_EXIST is set to 'true'.
    if (hasHeader) {
      data.splice(0, 1);
    }
    // Gets the row and column coordinates for next available range in the spreadsheet. 
    let startRow = sheet.getLastRow() + 1;
    let startCol = 1;
    // Determines the incoming data size.
    let numRows = data.length;
    let numColumns = data[0].length;

    // Appends data into the sheet.
    sheet.getRange(startRow, startCol, numRows, numColumns).setValues(data.reverse());

    return true; // Success.

  } catch {
    return false; // Failure. Checks for CSV data file error.
  }
}

/**
 * Päivittää Bills-rivien maksutilan viitetietojen perusteella.
 */
function checkPayments() {
  importCsv_OP()

  shrinkNRToValues('Bills')

  var bills = SpreadsheetApp.getActive().getRangeByName('Bills').getValues()
  var billsC = transposeToDict(bills)
  var tilitapahtumat = transposeToDict(SpreadsheetApp.getActive().getRangeByName('Tilitapahtumat').getValues())

  for (var i = 0; i < billsC['Maksanut'].length; i++)
  {
    if (billsC['Maksanut'][i] == "1")
      continue

    let index = tilitapahtumat['VIITE'].indexOf(billsC['Viite'][i])
    if (index != -1)
    {
      billsC['Maksanut'][i] = 1
      billsC['Maksamatta'][i] = billsC['Hinta'][i] - tilitapahtumat['SUMMA'][index]
    }
  }

  var range = dictToRange(billsC)
  SpreadsheetApp.getActive().getRangeByName('Bills').setValues(range)
}


/**
 * Lähettää nimetyllä alueella `Lähtevät` olevat lähettämättömät viestit.
 */
function sendEmails() {
  unsent = SpreadsheetApp.getActive().getRangeByName('Lähtevät').getValues().filter(function(row)  { return row[3] == 0 && row[0] != '' })

  var confirm = Browser.msgBox('Haluatko varmasti lähettää lähettämättömät laskut ('+unsent.length+'kpl)?', Browser.Buttons.YES_NO); 
  if(confirm!='yes'){return};// if user click NO then exit the function, else move data

  values = SpreadsheetApp.getActive().getRangeByName('Lähtevät').getValues()
  for (let i = 1; i < values.length; i++)
  {
    if (values[i][3] == 1) // skip already sent
      continue

    if (SEND_EMAILS && values[i][0] != "")
      MailApp.sendEmail({to: values[i][0],subject: values[i][1],htmlBody: values[i][2]})
    values[i][3] = 1
  }
  SpreadsheetApp.getActive().getRangeByName('Lähtevät').setValues(values)
}

/**
 * Muodostaa laskusähköpostit `Bills`-datasta nimettyyn alueeseen `Lähtevät`.
 */
function createEmails() {
  var lastCreated = getFirstEmptyRowFromRange('Bills')

  var laskuTiedot = SpreadsheetApp.getActive().getRangeByName('LaskuTiedot').getValues()
  var bills = SpreadsheetApp.getActive().getRangeByName('Bills').getValues()

  let colViite = getColumn(laskuTiedot, "Viite") 
  let colVVK = getColumn(laskuTiedot, "VVK") 

  // Bills-taulukon sarakkeet (otsikkorivi):
  // JäsenNro | Nimi | Email | Selite | Saate | Hinta | Eräpäivä | Lähetetty | Maksanut | Maksamatta
  let colNimi = getColumn(bills, "Nimi")
  let colSelite = getColumn(bills, "Selite")
  let colSaate = getColumn(bills, "Saate")
  let colHinta = getColumn(bills, "Hinta")
  let colMaksamatta = getColumn(bills, "Maksamatta")
  let colEP = getColumn(bills, "Eräpäivä")
  let colLahetetty = getColumn(bills, "Lähetetty")
  let colMaksanut = getColumn(bills, "Maksanut")
  let colEmail = getColumn(bills, "Email")

  var sheet = SpreadsheetApp.getActive().getSheetByName("Laskut");

  var pending = []

  for(var row = 1; row < lastCreated; row++)
  {
    var osallistuja = bills[row][colNimi]
    var viite = removeLeadingZeros(laskuTiedot[row][colViite])
    var vvk = laskuTiedot[row][colVVK]
    var selite = bills[row][colSelite]
    var hinta = bills[row][colHinta]
    var maksamatta = bills[row][colMaksamatta]

    if (maksamatta > 0)
      hinta = maksamatta
    var lahetetty = bills[row][colLahetetty]
    var maksanut = bills[row][colMaksanut]
    var email = bills[row][colEmail].trim()
    var muistutus = ''
    var erapaivaDate = bills[row][colEP]

    if (maksanut == 1 || (lahetetty >= 1 && erapaivaDate > (new Date() - (7 * (1000 * 60 * 60 * 24)))))
      continue
    else if (lahetetty >= 1)
    {
      muistutus = 'MUISTUTUS: '
      var today = new Date()
      erapaivaDate = new Date(Date.now() + 5 * 86400000);
      //erapaivaDate = today.setDate(new Date() + 7)
      //erapaivaDate = erapaivaDate.setDate(new Date() + 7)
    }

    var subject = strFormat(laskuSubject, [muistutus, selite, osallistuja])
    var saate = bills[row][colSaate]
    //var mobilepay = strFormat(mobilePayLink, [summa, viite])
    var erapaiva = Utilities.formatDate(erapaivaDate, "GMT+2", "dd.MM.yyyy")

    let extraInfo = ""
    if (hinta == 15)
      extraInfo = vaihdaPerhe
    var body = strFormat(laskuBody, [osallistuja, saate, viite, hinta, erapaiva, vvk, extraInfo])

    pending = pending.concat([[email, subject, body, 0]])
    //db(`${sent} mail: ${osallistuja} to:${email}`)
    bills[row][colLahetetty] = bills[row][colLahetetty] + 1
    bills[row][colEP] = erapaivaDate
  }
  shrinkNRToValues('Lähtevät')
  setRowsToNR('Lähtevät', pending)
  SpreadsheetApp.getActive().getRangeByName('Bills').setValues(bills)
}

function checkJasenet()
{

}

function checkJasen(who)
{
  const jasenetAlue = 'Jasenluettelo'
  var spr = SpreadsheetApp.getActiveSpreadsheet();
  var jasenluettelo = spr.getRange(jasenetAlue).getValues().filter(function (row){
    return row[1] == who && row[7] >= 1
  });

  return len(jasenluettelo) >= 1
}

function checkJasenHinta(who)
{
  const jasenNro = SpreadsheetApp.getActive().getRangeByName('JäsenNro').getValues(); 
  const jasenet = SpreadsheetApp.getActive().getRangeByName('Jäsenet').getValues().filter(onkoArvo);
  const isJasen = SpreadsheetApp.getActive().getRangeByName('JäsenHinta').getValues().filter(onkoArvo);

  for (var i = 0; i < jasenet.length; i++)
  {
    if (jasenet[i] == who)
      return [isJasen[i][0], jasenNro[i][0]]
  }
  
  db('Osallistuja ei ole jäsenluettelossa')
}


function writeCell(value, cell = 'A27', sheet = 'current')
{
  if (sheet == 'current')
    var spreadsheet = SpreadsheetApp.getActive().getActiveSheet();
  else 
    var spreadsheet = SpreadsheetApp.getActive().getSheetByName(sheet);

  var valueRange = spreadsheet.getRange(cell).getValues();
  valueRange[0][0] = value
  spreadsheet.getActiveSheet().getRange(cell).setValues(valueRange);
}

function createCards()
{
  var spr = SpreadsheetApp.getActiveSpreadsheet()
  var vuosi = spr.getRangeByName('Vuosi').getValue()

  var names = SpreadsheetApp.getActive().getRangeByName('JäsenkorttiData').getValues()

  for (let i = 1; i < names.length; i++) {
    if (names[i][0] == "")
      break;
    if (names[i][2] < vuosi)
      continue
    if (names[i][5] == 1)
      continue
    if (names[i][4] != "")
      continue

    let types = [
      'aikuinen',
      'lapsi',
      'kannatus',
      'perhe'
    ]

    names[i][4] = createMemberCard(names[i][0], types[names[i][3]-1])
    SpreadsheetApp.getActive().getRangeByName('JäsenkorttiData').setValues(names)
    Utilities.sleep(1000);
  }
}

function createMemberCard(name, type)
{
  let jasenNimi = SpreadsheetApp.getActive().getRangeByName('CardName').getValues();
  jasenNimi[0][0] = name
  SpreadsheetApp.getActive().getRangeByName('CardName').setValues(jasenNimi)
  
  let typeArea = SpreadsheetApp.getActive().getRangeByName('CardType').getValues();
  typeArea[0][0] = type
  SpreadsheetApp.getActive().getRangeByName('CardType').setValues(typeArea)

  SpreadsheetApp.flush()

  var sheet = SpreadsheetApp.getActive().getSheetByName('Jäsenkortti');
  var pdf = createPDF(SpreadsheetApp.getActiveSpreadsheet().getId(), sheet, 'jasenkortti_'+name)

  let url = pdf.getUrl()
  return url
}

function sendCards()
{
  var names = SpreadsheetApp.getActive().getRangeByName('JäsenkorttiData').getValues()

  for (var i = 1; i < names.length; i++)
  {
    if (names[i][1] == "" || names[i][5] == 1)
      continue

    var fileId = fileIdFromUrl(names[i][4])
    var file = DriveApp.getFileById(fileId[0]);

    try {
      MailApp.sendEmail({to: names[i][1], subject: 'Karlu Jäsenkortti',htmlBody: 'Karjalohjan urheilijat ry:n jäsenkortti vuodelle ' + names[i][2], attachments: [file.getAs(MimeType.PDF)]})
      names[i][5] = 1
    }
    catch (e)
    {
      db ('Email sending failed: ' + e.toString())
    }    
  }
  SpreadsheetApp.getActive().getRangeByName('JäsenkorttiData').setValues(names)
}















