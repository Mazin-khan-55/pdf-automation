// ==========================
// PDF AUTOMATION SYSTEM
// ==========================



// ==========================
// CONFIG
// ==========================
var FOLDER_ID = "1PnVz9aMgoC1zGfjUOHbiSpGKuK6OjWGX";



// ==========================
// MENU
// ==========================
function onOpen() {

  SpreadsheetApp.getUi()
    .createMenu("⚙️ PDF Automation")
    .addItem("Generate PDFs", "msgPush")
    .addToUi();

}



// ==========================
// MAIN FUNCTION
// ==========================
function msgPush() {

  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var dumpSheet =
    ss.getSheetByName("Temp - NY");

  var templateSheet =
    ss.getSheetByName("Letter Except AP/TS - NY");



  if (!dumpSheet) {

    SpreadsheetApp.getUi()
      .alert("Temp - NY sheet not found");

    return;

  }



  if (!templateSheet) {

    SpreadsheetApp.getUi()
      .alert("Template sheet not found");

    return;

  }



  // ==========================
  // GET DATA
  // ==========================
  var data =
    dumpSheet
      .getDataRange()
      .getValues();



  // ==========================
  // LOOP
  // ==========================
  for (var i = 1; i < data.length; i++) {

    var row = data[i];



    // ==========================
    // STATUS COLUMN A
    // ==========================
    var status = row[0];



    Logger.log(
      "ROW " + (i + 1) +
      " STATUS = " + status
    );



    // ==========================
    // ONLY PROCESS 2
    // ==========================
    if (status == 2) {



      Logger.log(
        "PROCESSING ROW " + (i + 1)
      );



      // ==========================
      // FETCH VALUES
      // ==========================

      var studentContact = row[2] || "";

      var studentEmail = row[3] || "";

      var studentName = row[4] || "";

      var course = row[11] || "";

      var centre = row[14] || "";



      // ==========================
      // FEES
      // ==========================
      var totalFees =
        Number(row[22]) || 0;

      var paidTillDate =
        Number(row[18]) || 0;

      var pendingFees =
        totalFees - paidTillDate;



      // ==========================
      // EXTRA COLUMNS
      // ==========================
      dumpSheet
        .getRange(i + 1, 97)
        .setValue("Pending");


      dumpSheet
        .getRange(i + 1, 98)
        .setValue(pendingFees);


      dumpSheet
        .getRange(i + 1, 99)
        .setValue(studentName);




      // ==========================
      // CLEAR ONLY VALUE CELLS
      // ==========================
      templateSheet
        .getRangeList([
          "C8",
          "F8",
          "F9",
          "C10",
          "F10",
          "C12",
          "E12",
          "G12",
          "B13",
          "C15:F21"
        ])
        .clearContent();




      // ==========================
      // MAIN DETAILS
      // ==========================
      templateSheet
        .getRange("C8")
        .setValue(studentName);


      templateSheet
        .getRange("F8")
        .setValue(course);


      templateSheet
        .getRange("F9")
        .setValue(centre);


      templateSheet
        .getRange("C10")
        .setValue(studentContact);


      templateSheet
        .getRange("F10")
        .setValue(studentEmail);




      // ==========================
      // FEES
      // ==========================
      templateSheet
        .getRange("C12")
        .setValue(totalFees);


      templateSheet
        .getRange("E12")
        .setValue(paidTillDate);


      templateSheet
        .getRange("G12")
        .setValue(pendingFees);




      // ==========================
      // RUPEES IN WORDS
      // ==========================
      templateSheet
        .getRange("B13")
        .setValue(
          INR(pendingFees)
        );




      // ==========================
      // EMI LOOP
      // ==========================
      for (var emi = 1; emi <= 7; emi++) {

        var sheetRow = 14 + emi;



        // ==========================
        // CORRECT EMI INDEXES
        // ==========================
        var dueDateIndex =
          40 + ((emi - 1) * 4);

        var amountIndex =
          41 + ((emi - 1) * 4);

        var pendingIndex =
          42 + ((emi - 1) * 4);




        // ==========================
        // FETCH EMI VALUES
        // ==========================
        var dueDate =
          row[dueDateIndex] || "";

        var emiAmount =
          row[amountIndex] || "";

        var emiPending =
          row[pendingIndex] || "";



        // ==========================
        // EMI DUE DATE
        // ==========================
        templateSheet
          .getRange("C" + sheetRow)
          .setValue(dueDate);



        // ==========================
        // EMI AMOUNT
        // ==========================
        templateSheet
          .getRange("D" + sheetRow)
          .setValue(emiAmount);



        // ==========================
        // EMI PENDING
        // ==========================
        templateSheet
          .getRange("E" + sheetRow)
          .setValue(emiPending);



        // ==========================
        // EMI STATUS
        // ==========================
        templateSheet
          .getRange("F" + sheetRow)
          .setValue(
            Number(emiPending) > 0
              ? "Pending"
              : "No Due"
          );

      }




      // ==========================
      // WAIT FOR SHEET UPDATE
      // ==========================
      SpreadsheetApp.flush();

      Utilities.sleep(3000);




      // ==========================
      // SAFE FILE NAME
      // ==========================
      var safeStudentName =
        String(studentName)
          .replace(/[\\\/:*?"<>|]/g, "")
          .trim();




      // ==========================
      // CREATE PDF
      // ==========================
      var pdfUrl =
        createPDF(safeStudentName);




      // ==========================
      // SAVE PDF LINK
      // ==========================
      dumpSheet
        .getRange(i + 1, 100)
        .setValue(pdfUrl);




      // ==========================
      // CHANGE STATUS
      // ==========================
      dumpSheet
        .getRange(i + 1, 1)
        .setValue(1);




      Logger.log(
        "DONE ROW " + (i + 1)
      );

    }

  }



  SpreadsheetApp.getUi()
    .alert("PDF Generation Completed");

}




// ==========================
// CREATE PDF
// ==========================
function createPDF(fileName) {

  var ss =
    SpreadsheetApp
      .getActiveSpreadsheet();

  var sheet =
    ss.getSheetByName(
      "Letter Except AP/TS - NY"
    );

  var folder =
    DriveApp.getFolderById(
      FOLDER_ID
    );



  var spreadsheetId =
    ss.getId();

  var sheetId =
    sheet.getSheetId();




  var url =
    "https://docs.google.com/spreadsheets/d/" +
    spreadsheetId +
    "/export?" +
    "format=pdf&" +
    "size=A4&" +
    "portrait=true&" +
    "fitw=true&" +
    "sheetnames=false&" +
    "printtitle=false&" +
    "pagenumbers=false&" +
    "gridlines=false&" +
    "fzr=false&" +
    "gid=" + sheetId;




  var token =
    ScriptApp.getOAuthToken();




  var response =
    UrlFetchApp.fetch(url, {

      headers: {
        Authorization:
          "Bearer " + token
      }

    });




  var blob =
    response
      .getBlob()
      .setName(
        fileName + ".pdf"
      );




  var file =
    folder.createFile(blob);




  file.setSharing(
    DriveApp.Access.ANYONE_WITH_LINK,
    DriveApp.Permission.VIEW
  );




  return file.getUrl();

}



// ==========================
// INR CONVERTER
// ==========================
function INR(input) {

  const rupees = Number(parseInt(input, 10));

  const output = [];


  if (rupees === 0) {

    output.push("Zero");

  } else if (rupees === 1) {

    output.push("One");

  } else {

    const crores =
      Math.floor(rupees / 10000000) % 100;

    if (crores > 0) {

      output.push(
        `${getHundreds(crores)} Crore`
      );

    }


    const lakhs =
      Math.floor(rupees / 100000) % 100;

    if (lakhs > 0) {

      output.push(
        `${getHundreds(lakhs)} Lakh`
      );

    }


    const thousands =
      Math.floor(rupees / 1000) % 100;

    if (thousands > 0) {

      output.push(
        `${getHundreds(thousands)} Thousand`
      );

    }


    const hundreds =
      Math.floor((rupees % 1000) / 100);

    if (hundreds > 0 && hundreds < 10) {

      output.push(
        `${getOnes(hundreds)} Hundred`
      );

    }


    const tens = rupees % 100;

    if (tens > 0) {

      if (rupees > 100)
        output.push("And");

      output.push(
        `${getHundreds(tens)}`
      );

    }

  }



  // ==========================
  // FINAL FORMAT FIXED
  // ==========================
  return [...output, "Rupees", "Only"]

    .join(" ")

    .split(/\s/)

    .filter((e) => e)

    .map(
      (e) =>
        e.substr(0, 1).toUpperCase() +
        e.substr(1)
    )

    .join(" ");

}



// ==========================
// HELPER FUNCTIONS
// ==========================
function getOnes(number) {

  const ones = [
    "",
    "One",
    "Two",
    "Three",
    "Four",
    "Five",
    "Six",
    "Seven",
    "Eight",
    "Nine"
  ];

  return ones[number] || "";

}



function getTeens(number) {

  const teens = [
    "Ten",
    "Eleven",
    "Twelve",
    "Thirteen",
    "Fourteen",
    "Fifteen",
    "Sixteen",
    "Seventeen",
    "Eighteen",
    "Nineteen"
  ];

  return teens[number] || "";

}



function getTens(number) {

  const tens = [
    "",
    "",
    "Twenty",
    "Thirty",
    "Forty",
    "Fifty",
    "Sixty",
    "Seventy",
    "Eighty",
    "Ninety"
  ];

  return tens[number] || "";

}



function getHundreds(num) {

  if (num > 0 && num < 10) {

    return getOnes(num);

  }


  if (num >= 10 && num < 20) {

    return getTeens(num % 10);

  }


  if (num >= 20 && num < 100) {

    return (
      getTens(Math.floor(num / 10)) +
      " " +
      getOnes(num % 10)
    );

  }


  return "";

}