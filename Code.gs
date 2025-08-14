 function doGet() {
  return HtmlService.createTemplateFromFile('index').evaluate()
      .setTitle('Soc App ระบบตรวจเช็ค Soc ที่เกิดขึ้น')
      .addMetaTag('viewport','width=device-width , initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
}

/**ดึง html แต่ละหน้ามาแสดงร่วมกัน */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename)
      .getContent();
}


/** ตัวนับและแสดงตัวเลขโชว์บน navbar */
function setAuto() {
  var cou = SpreadsheetApp.getActive().getSheetByName("CountData")
  var success = cou.getRange("D2").getValue()
  var wait = cou.getRange("D3").getValue()
  var wait2 = cou.getRange("D3").getValue()
  var all = cou.getRange("D4").getValue()

  return [success, wait, wait2, all]
}



var ss = SpreadsheetApp.getActive().getSheets()[0]
var data = ss.getDataRange().getValues()
var id = data.map(r => r[0])

/**คำสั่งดึงข้อมูลจาก sheet setting*/
var ss1= SpreadsheetApp.getActive()
var sht1 = ss1.getSheetByName('setting');
var fd = sht1.getRange(2,2).getValue(); //id folder
var credit = sht1.getRange(5,2).getValue();
var youtube = sht1.getRange(6,2).getValue();
var facebook = sht1.getRange(7,2).getValue();


/**บันทึกข้อมูล */
function sendTelegramMessage(msg, token, chatId) {
  var url = "https://api.telegram.org/bot" + token + "/sendMessage";
  var payload = {
    "chat_id": chatId,
    "text": msg,
    "parse_mode": "HTML"
  };

  var options = {
    "method": "post",
    "contentType": "application/json",
    "payload": JSON.stringify(payload),
    "muteHttpExceptions": true
  };

  var response = UrlFetchApp.fetch(url, options);
  Logger.log(response.getContentText()); // ตรวจสอบผลลัพธ์
}

function addRecord(obj) {
  var folder = DriveApp.getFolderById(fd);
  var bookno = uuid();
  var pad = "000000";
  var runid = pad.substring(0, pad.length - bookno.length) + bookno;

  file = folder.createFile(obj.myFile).getId();
  ucFile = "https://lh3.googleusercontent.com/d/" + file;

  var rowData = ["'" + runid, "'" + obj.fname, "'" + obj.status, "'" + obj.subject, "'" + obj.details, "'" + obj.email, "'" + obj.phone, daytime, ucFile];

  var index = id.indexOf(obj.numid);
  var output = {};

  if (index > -1) {
    output.result = false;
  } else {
    output.result = true;
    ss.appendRow(rowData);
    data = ss.getRange(ss.getLastRow(), 1, 1, ss.getLastColumn()).getDisplayValues()[0];
    output.data = data;

    var subject = "ระบบแจ้งเตือนการแจ้งซ่อม Soc App";
    var message = "\n😘✌️ ชื่อ สกุล " + obj.fname + "\n👍สถานะ: " + obj.status + "\n◴ รายละเอียด: " + obj.details + "\n✓ ID แจ้งซ่อมสำหรับติดตาม: " + runid + "\n🖼️ ลิงก์ภาพที่พบเจอ: " + ucFile;
    MailApp.sendEmail(obj.email, subject, message);

    var OnOffTelegram = sht1.getRange(4, 2).getValue(); // เปิดหรือปิดแจ้งเตือน
    if (OnOffTelegram == true) {
      var token = sht1.getRange(3, 2).getValue(); // Telegram Bot Token
      var chatId = sht1.getRange(5, 2).getValue(); // Telegram Chat ID
      var msg = '\n' + 'ชื่อผู้แจ้ง: ' + obj.fname + '\nรายการ: ' + obj.subject + '\nรายละเอียด: ' + obj.details + '\nอีเมล์: ' + obj.email + '\nเบอร์โทร: ' + obj.phone + '\nภาพ: ' + ucFile + '\nวันที่แจ้ง: ' + daytime + '\n📝 สถานะ: ' + obj.status;
      sendTelegramMessage(msg, token, chatId);
    }
  }
  return output;
}

/**ค้นหาข้อมูล */
function findRecord(record){
  var index = id.indexOf(record) 
  var output = {}
  if(index > -1){
    data = ss.getRange(index+1,1,1,ss.getLastColumn()).getDisplayValues()[0]
    output.result = true
    output.data = data
  }else{
    output.result = false
  }
  return output
}

/**ดำเนินการ */
function updateRecord(obj) {
  var folder = DriveApp.getFolderById(fd);
  var file = '';
  if (obj.imagedata) {
    var datafile = Utilities.base64Decode(obj.imagedata);
    var blob = Utilities.newBlob(datafile, obj.filetype, obj.filename);
    file = folder.createFile(blob).getId();
    var ucFile = "https://lh3.googleusercontent.com/d/" + file;
  }

  var index = id.indexOf(obj.numid);
  if (index > -1) {
    ss.getRange(index + 1, 1, 1, ss.getLastColumn() - 1).setValues
      ([["'" + obj.numid, "'" + obj.fname, "'" + obj.status, "'" + obj.subject, "'" + obj.details, "'" + obj.email, "'" + obj.phone, obj.date, obj.pic, daytime, ucFile]]);
  }

  var subject = "ระบบแจ้งซ่อมดำเนินการเสร็จสิ้น Soc App";
  var messagedata = "\n😘✌️ ชื่อ สกุล " + obj.fname + "\n👍สถานะ: " + obj.status + "\n🎯รายละเอียด: " + obj.details + "\n🖼️ ลิงก์ภาพหลังแก้ไข: " + ucFile;
  MailApp.sendEmail(obj.email, subject, messagedata);

  data = ss.getRange(index + 1, 1, 1, ss.getLastColumn()).getDisplayValues()[0];

  var OnOffTelegram = sht1.getRange(4, 2).getValue(); // เปิดหรือปิดแจ้งเตือน
  if (OnOffTelegram == true) {
    var token = sht1.getRange(3, 2).getValue(); // Telegram Bot Token
    var chatId = sht1.getRange(5, 2).getValue(); // Telegram Chat ID
    var msg = '\n' + 'ชื่อผู้แจ้ง: ' + obj.fname + '\nรายการ: ' + obj.subject + '\nรายละเอียด: ' + obj.details + '\nอีเมล์: ' + obj.email + '\nเบอร์โทร: ' + obj.phone + '\nภาพ: ' + data[10] + '\nวันที่แจ้ง: ' + data[9] + '\n📌📌 สถานะ: ' + obj.status;
    sendTelegramMessage(msg, token, chatId);
  }
  return data;
}


/** DataTable รายการทั้งหมด*/
function getData() {
  var ss3 = SpreadsheetApp.getActive()
  var sheet = ss3.getSheetByName('Data')
  var range = sheet.getDataRange()
  var values = range.getDisplayValues()
 Logger.log(values)
  return values
  }


/** DataTable ดำเนินการแล้ว */
function getData2() {
  var ss4 = SpreadsheetApp.getActive()
  var sheet = ss4.getSheetByName('ดำเนินการแล้ว')
  var range = sheet.getDataRange()
  var values = range.getDisplayValues()
 Logger.log(values)
  return values
  }

/** DataTable รอซ่อม */
function getData3() {
  var ss5 = SpreadsheetApp.getActive()
  var sheet = ss5.getSheetByName('รอซ่อม')
  var range = sheet.getDataRange()
  var values = range.getDisplayValues()
 Logger.log(values)
  return values
  }

/** dropdown เลือก id มาแก้ไข ลบ */
function getDw() { 
  var getLastRow = ss.getLastRow(); 
  var data = ss.getRange(2, 1, getLastRow - 1, 1).getValues();
 Logger.log(data)
  return data;
}

/**เลขไอดีอัตโนมัติ */
function genBookno(numrow){ 
  var str ="";
      if(numrow < 10){  
      str += "00"+numrow;  
      }   
      else if(numrow >= 10 && numrow <100){
      str += "0"+ numrow; 
      }
      else{
      str += numrow;
      }
  return str          
}

function uuid(){
  var uuid_array = [];  
  var ss = SpreadsheetApp.getActive();
  var dataSheet = ss.getSheetByName("Data");
  var getLastRow = dataSheet.getLastRow();
  if(getLastRow > 1){
    var uuid_values = dataSheet.getRange(1, 1, getLastRow - 1, 1).getValues(); 
    for(i = 0; i < uuid_values.length; i++){
      uuid_array.push(uuid_values[i][0]);
    }
    var x_count = 1;
    do{
    var y = 'false';
    var uuid_value = genBookno(getLastRow);

    if(uuid_array.indexOf(uuid_value) == -1.0){
      y = 'true';
     // Logger.log(uuid_value);
      return uuid_value;   
    } 
    x_count++;
    }
    while (y == 'false' && x_count < 5);
  } else {
    var uuid_newvalue = genBookno(getLastRow);
   // Logger.log(uuid_newvalue);
    return uuid_newvalue;
  }
}

/**ชุดวันที่/เวลา */ 
  var d = new Date(); 
  var curdate=d.getDate(); 
  var monthcur=d.getMonth(); 
  var yearcur =d.getFullYear()+543;
  var time = Utilities.formatDate(d, "Asia/Bangkok", "HH:mm:ss"); 
  var monthCut = ["ม.ค.", "ก.พ.", "มี.ค.", "เม.ย.", "พ.ค.", "มิ.ย.", "ก.ค.", "ส.ค.", "ก.ย.", "ต.ค.", "พ.ย.", "ธ.ค."]
  var monthThai = monthCut[monthcur];
  var daytime = curdate+' '+monthThai+' '+yearcur+ ',  '+time;

/**คำสั่งส่งไลน์ */
function sendNotify(msg,token){
let payloadJson = {
  "message":msg
    };    
    let options = {
        "method": "post",
        "payload": payloadJson,
        "headers": {
        "Authorization": "Bearer " + token
        }
    };
    UrlFetchApp.fetch("https://notify-api.line.me/api/notify", options);
}

/**ติดต่อไลน์ฉุกเฉิน ตัวนี้จะใช้ Libary หรือปรับใช้ Line เดียวกันได้ (อันนี้ใช้ตัวเดียวกัน var token = sht1.getRange(3, 2).getValue() ) */

function savedata(objForm) {
  var ss = SpreadsheetApp.openById("1QaIy7hTLVLRoSBPAcFkBkBgaBKmdyDJ_6KcXkrBtqcc") //ใส่ ID สเปรดชีต
  var x = ss.getSheetByName("contact")
  x.appendRow([
    objForm.Name,
    "'" + objForm.Email,
    objForm.Message,
    new Date()
  ]);
  MailApp.sendEmail(objForm.Email, "ได้รับข้อความของท่านแล้ว", objForm.Name, objForm.Message)
  var token = sht1.getRange(3, 2).getValue();//Token  
  var msg = 'มีคนติดต่แจ้งซ่อม👨‍🔬 ชื่อ :' + objForm.Name + ' \n📝 ติดต่อกลับ :' + objForm.Email + ' \n📰 รายละเอียด :' + objForm.Message
  sendNotify(msg, token)
}


