var USERS_SHEET_NAME = "Users";
var WO_SHEET_NAME = "Data_WorkOrder";
var LOGS_SHEET_NAME = "Data_ActivityLogs";

function doGet(e) {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      return HtmlService.createHtmlOutput("Error: Buka script ini dari dalam Google Sheets (Ekstensi > Apps Script).");
    }
    initDatabase(ss);
    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('Sistem Produksi Machining')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1');
  } catch (err) {
    return HtmlService.createHtmlOutput("Error doGet: " + err.message);
  }
}

function initDatabase(ss) {
  if (!ss.getSheetByName(USERS_SHEET_NAME)) {
    var sheetUsers = ss.insertSheet(USERS_SHEET_NAME);
    sheetUsers.appendRow(["Username", "Password", "Role", "Nama Lengkap"]);
    sheetUsers.getRange("A1:D1").setFontWeight("bold").setBackground("#3A86FF").setFontColor("white");
    sheetUsers.appendRow(["admin", "admin", "Admin", "Administrator Utama"]);
    sheetUsers.appendRow(["ppc", "ppc123", "PPC", "Tim PPC Planner"]);
    sheetUsers.appendRow(["operator", "123", "Operator", "Budi Santoso"]);
  }
  if (!ss.getSheetByName(WO_SHEET_NAME)) {
    var sheetWO = ss.insertSheet(WO_SHEET_NAME);
    sheetWO.appendRow([
      "ID_WO", "Status", "Tgl_Plan", "Shift", "Part_Name", "Qty_Target", 
      "Std_Cycle_Time_Pc", "Target_Waktu_Total_Min", "Created_At", "Finished_At", "Mesin", "Total_Qty_OK"
    ]);
    sheetWO.getRange("A1:L1").setFontWeight("bold").setBackground("#3A86FF").setFontColor("white");
  }
  if (!ss.getSheetByName(LOGS_SHEET_NAME)) {
    var sheetLogs = ss.insertSheet(LOGS_SHEET_NAME);
    sheetLogs.appendRow([
      "ID_Log", "ID_WO", "Tgl_Input", "Operator", "Mesin", "Tahap_Proses", 
      "Qty_OK", "Qty_NG", "Act_Cycle_Time", "Setup_Min", "Downtime_Min", 
      "Total_Waktu_Aktual", "Feeding", "RPM", "Cek_X", "Cek_Y", "Cek_Z", "Keterangan"
    ]);
    sheetLogs.getRange("A1:R1").setFontWeight("bold").setBackground("#FF9F1C").setFontColor("white");
  }
}

function authenticateUser(username, password) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(USERS_SHEET_NAME);
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]).trim() === String(username).trim() && String(data[i][1]).trim() === String(password).trim()) {
        return {
          success: true,
          user: { username: data[i][0], role: data[i][2], nama: data[i][3] }
        };
      }
    }
    return { success: false, message: "Username atau Password salah." };
  } catch (e) {
    return { success: false, message: "Server Error: " + e.message };
  }
}

function createWorkOrder(data) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(WO_SHEET_NAME);
    var timestamp = new Date();
    var idOrder = data.customId && data.customId !== "" ? data.customId : "WO-" + Utilities.formatDate(timestamp, Session.getScriptTimeZone(), "MMddHHmmss");
    
    var allData = sheet.getDataRange().getValues();
    for(var i = 1; i < allData.length; i++) {
      if(String(allData[i][0]) === String(idOrder)) {
        return { success: false, message: "Nomor Work Order " + idOrder + " sudah terdaftar!" };
      }
    }

    var targetTotal = Number(data.qtyTarget) * Number(data.cycleTime);
    sheet.appendRow([
      idOrder, "OPEN", data.tanggal, data.shift, data.part, 
      Number(data.qtyTarget), Number(data.cycleTime), targetTotal, timestamp, "", data.mesin, 0
    ]);
    SpreadsheetApp.flush();
    return { success: true, message: "Work Order " + idOrder + " berhasil diterbitkan." };
  } catch(e) {
    return { success: false, message: "Gagal membuat WO: " + e.message };
  }
}

function addActivityLog(data) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(LOGS_SHEET_NAME);
    var timestamp = new Date();
    var idLog = "LOG-" + Utilities.formatDate(timestamp, Session.getScriptTimeZone(), "HHmmssSSS");
    var actWaktu = (Number(data.qtyOk) * Number(data.actualCycleTime)) + Number(data.setupTime) + Number(data.downtime);
    
    sheet.appendRow([
      idLog, data.idOrder, timestamp, data.operatorName, data.mesin, data.proses, 
      Number(data.qtyOk), Number(data.qtyNg), Number(data.actualCycleTime), 
      Number(data.setupTime), Number(data.downtime), actWaktu,
      data.feeding || "", data.rpm || "", data.cekX || "", data.cekY || "", data.cekZ || "", data.keterangan || ""
    ]);
    SpreadsheetApp.flush();
    return { success: true, message: "Log proses berhasil dicatat ke " + data.idOrder };
  } catch(e) {
    return { success: false, message: "Gagal menyimpan log: " + e.message };
  }
}

function closeWorkOrder(idOrder, totalQtyOk) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(WO_SHEET_NAME);
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(idOrder)) {
        sheet.getRange(i + 1, 2).setValue("FINISHED");
        sheet.getRange(i + 1, 10).setValue(new Date());
        if (totalQtyOk !== undefined) {
           sheet.getRange(i + 1, 12).setValue(Number(totalQtyOk));
        }
        SpreadsheetApp.flush();
        return { success: true, message: "Work Order " + idOrder + " telah diselesaikan." };
      }
    }
    return { success: false, message: "Work Order tidak ditemukan." };
  } catch(e) {
    return { success: false, message: "Gagal menutup WO: " + e.message };
  }
}

function deleteWorkOrder(idOrder) {
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(WO_SHEET_NAME);
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(idOrder)) {
        sheet.deleteRow(i + 1);
        SpreadsheetApp.flush();
        return { success: true, message: "Work Order " + idOrder + " berhasil dihapus." };
      }
    }
    return { success: false, message: "Work Order tidak ditemukan." };
  } catch(e) {
    return { success: false, message: "Gagal menghapus WO: " + e.message };
  }
}

function getAppData() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheetWO = ss.getSheetByName(WO_SHEET_NAME);
    var sheetLogs = ss.getSheetByName(LOGS_SHEET_NAME);
    
    var rawWO = sheetWO ? sheetWO.getDataRange().getValues() : [];
    var rawLogs = sheetLogs ? sheetLogs.getDataRange().getValues() : [];
    
    var logsData = [];
    if (rawLogs.length > 1) {
      for (var i = 1; i < rawLogs.length; i++) {
        var l = rawLogs[i];
        var dObj = new Date(l[2]);
        var mStr = Utilities.formatDate(dObj, Session.getScriptTimeZone(), "MM");
        var yStr = Utilities.formatDate(dObj, Session.getScriptTimeZone(), "yyyy");
        logsData.push({
          idLog: l[0],
          idOrder: l[1],
          tgl: formatDateStr(l[2]),
          month: mStr,
          year: yStr,
          operator: l[3],
          mesin: l[4],
          proses: l[5],
          qtyOk: Number(l[6]) || 0,
          qtyNg: Number(l[7]) || 0,
          actCycle: Number(l[8]) || 0,
          setup: Number(l[9]) || 0,
          downtime: Number(l[10]) || 0,
          totalActTime: (Number(l[6]) * Number(l[8])) + Number(l[9]) + Number(l[10]),
          runTimeOnly: Number(l[6]) * Number(l[8]),
          feeding: l[12] || "",
          rpm: l[13] || "",
          cekX: l[14] || "",
          cekY: l[15] || "",
          cekZ: l[16] || "",
          ket: l[17] || ""
        });
      }
    }
    
    var openWOs = [];
    var finishedWOs = [];
    
    if (rawWO.length > 1) {
      for (var j = rawWO.length - 1; j >= 1; j--) {
        var w = rawWO[j];
        var woId = w[0];
        var woLogs = logsData.filter(function(log) {
          return log.idOrder === woId;
        });
        
        var totalActualTime = 0;
        var totalDowntime = 0;
        
        woLogs.forEach(function(lg) {
          totalActualTime += lg.totalActTime;
          totalDowntime += lg.downtime;
        });
        
        var targetTime = Number(w[7]) || 0;
        var selisih = targetTime - totalActualTime;
        
        var obj = {
          id: woId,
          status: w[1],
          tgl: formatDateStr(w[2]),
          shift: w[3],
          part: w[4],
          qtyTarget: Number(w[5]) || 0,
          targetTotalTime: targetTime,
          totalActualTime: totalActualTime,
          totalDowntime: totalDowntime,
          savedTotalQtyOk: Number(w[11]) || 0, // Mengambil nilai final dari Kolom L
          selisih: selisih,
          finishedAt: w[9] ? formatDateStr(w[9]) : "",
          mesin: w[10] || "-",
          logs: woLogs
        };
        
        if (obj.status === "OPEN") {
          openWOs.push(obj);
        } else if (obj.status === "FINISHED") {
          finishedWOs.push(obj);
        }
      }
    }
    
    return {
      success: true,
      openWOs: openWOs,
      finishedWOs: finishedWOs,
      logsData: logsData
    };
  } catch (err) {
    return { success: false, message: err.message };
  }
}

function formatDateStr(dateObj) {
  if (!dateObj) return "";
  if (typeof dateObj === 'string') return dateObj;
  try {
    return Utilities.formatDate(new Date(dateObj), Session.getScriptTimeZone(), "yyyy-MM-dd HH:mm");
  } catch(e) {
    return dateObj.toString();
  }
}
