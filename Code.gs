// ============================================================
// ENTERPRISE PROJECT & SDLC TRACKER - BACKEND CORE
// Solution by: Dewmin Tikirirathna
// ============================================================

const APP_CONFIG = {
  // Optional: Paste an existing Google Sheet ID here.
  // If left empty or as the placeholder below, a new Google Sheet database
  // will be automatically created in your Google Drive on first load!
  SPREADSHEET_ID: 'YOUR_GOOGLE_SPREADSHEET_ID_HERE',
  COMPANY_NAME: 'Your Company Name',
  DEPARTMENT_NAME: 'Your Department Name',
  PORTAL_TITLE: 'Your Company Name - Project Tracker',
  FAVICON_URL: '' // Optional: Paste a public .ico or .png URL
};

const DB_SCHEMA = {
  'Projects': ['Project_ID', 'Major_Category', 'Department', 'Owner', 'Lead_Developer', 'Current_Status', 'Target_Stage_Date', 'Next_Stage', 'Planned_Live_Date'],
  'CR_BR_Tracker': ['CR_BR_No', 'Project_ID', 'Initiated_Date', 'Developer', 'Description', 'Current_Phase', 'Col_G', 'Col_H', 'BA_Name', 'QA_Name', 'PM_Name'],
  'Remarks_History': ['Timestamp', 'CR_BR_List', 'Updated_By', 'Stage', 'Remark', 'Next_Step'],
  'Firefights': ['FF_No', 'Category', 'Issue_Name', 'Description', 'Reported_Date', 'Resolved_Date', 'Status']
};

function doGet(e) {
  // Pre-initialize database & headers on page open so dashboard calls never fail
  getDatabase();

  let template = HtmlService.createTemplateFromFile('Index');
  template.COMPANY_NAME = APP_CONFIG.COMPANY_NAME;
  template.DEPARTMENT_NAME = APP_CONFIG.DEPARTMENT_NAME;
  template.PORTAL_TITLE = APP_CONFIG.PORTAL_TITLE;

  let output = template.evaluate()
      .setTitle(APP_CONFIG.PORTAL_TITLE)
      .addMetaTag('viewport', 'width=device-width, initial-scale=1')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);

  if (APP_CONFIG.FAVICON_URL) {
    output.setFaviconUrl(APP_CONFIG.FAVICON_URL);
  }
  return output;
}

/**
 * Self-healing database connector:
 * 1. Uses APP_CONFIG.SPREADSHEET_ID if a valid ID is provided.
 * 2. Otherwise uses the bound Google Sheet (if container-bound) OR auto-creates one in Drive.
 * 3. Automatically creates all required tabs and Row 1 headers if missing or empty.
 */
function getDatabase() {
  let ss = null;
  let configuredId = (APP_CONFIG.SPREADSHEET_ID || '').trim();
  let hasCustomId = configuredId !== '' && configuredId !== 'YOUR_GOOGLE_SPREADSHEET_ID_HERE';

  if (hasCustomId) {
    ss = SpreadsheetApp.openById(configuredId);
  } else {
    ss = SpreadsheetApp.getActiveSpreadsheet();
    if (!ss) {
      let props = PropertiesService.getScriptProperties();
      let savedId = props.getProperty('AUTO_SPREADSHEET_ID');
      if (savedId) {
        try { ss = SpreadsheetApp.openById(savedId); } catch (e) { ss = null; }
      }
      if (!ss) {
        let lock = LockService.getScriptLock();
        lock.waitLock(30000);
        try {
          savedId = props.getProperty('AUTO_SPREADSHEET_ID');
          if (savedId) {
            try { ss = SpreadsheetApp.openById(savedId); } catch (e) { ss = null; }
          }
          if (!ss) {
            ss = SpreadsheetApp.create(APP_CONFIG.PORTAL_TITLE + ' - Database');
            props.setProperty('AUTO_SPREADSHEET_ID', ss.getId());
          }
        } finally {
          lock.releaseLock();
        }
      }
    }
  }

  ensureSchema(ss);
  return ss;
}

/**
 * Verifies all 4 required sheets and their Row 1 headers exist.
 * Safe against concurrent web app requests via LockService.
 */
function ensureSchema(ss) {
  let requiredNames = Object.keys(DB_SCHEMA);
  let needsInit = requiredNames.some(name => {
    let sh = ss.getSheetByName(name);
    return !sh || sh.getLastRow() === 0;
  });

  if (!needsInit) return;

  let lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    requiredNames.forEach(name => {
      let headers = DB_SCHEMA[name];
      let sheet = ss.getSheetByName(name);
      if (!sheet) {
        sheet = ss.insertSheet(name);
      }
      if (sheet.getLastRow() === 0) {
        sheet.appendRow(headers);
        sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
        sheet.setFrozenRows(1);
      }
    });

    // Clean up empty default "Sheet1" if it exists
    let defaultSheet = ss.getSheetByName('Sheet1');
    if (defaultSheet && defaultSheet.getLastRow() === 0 && ss.getSheets().length > 1) {
      ss.deleteSheet(defaultSheet);
    }
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

/**
 * Optional: Run from the Apps Script editor if you want to print your Database URL in Logs.
 */
function setupDatabaseSheets() {
  const ss = getDatabase();
  Logger.log('Database ready! Open your Google Sheet here: ' + ss.getUrl());
}

function safeDate(val, includeTime = false) {
  if (!val || val === "") return 'TBD';
  try {
    let d = new Date(val);
    if (isNaN(d.getTime())) return val.toString(); 
    let format = includeTime ? "yyyy-MM-dd HH:mm" : "yyyy-MM-dd";
    return Utilities.formatDate(d, Session.getScriptTimeZone(), format);
  } catch(e) { return val.toString(); }
}

function getGlobalRoadmapData() {
  const ss = getDatabase();
  const projData = ss.getSheetByName('Projects').getDataRange().getValues();
  const crData = ss.getSheetByName('CR_BR_Tracker').getDataRange().getValues();
  const histData = ss.getSheetByName('Remarks_History').getDataRange().getValues();
  const ffData = ss.getSheetByName('Firefights').getDataRange().getValues(); 

  projData.shift(); crData.shift(); histData.shift(); ffData.shift();

  let projMap = {};
  projData.forEach(r => { if (r[0]) projMap[r[0]] = r[1]; }); 

  let crToProj = {};
  crData.forEach(r => { if (r[0]) crToProj[r[0]] = projMap[r[1]] || 'Unknown Project'; });

  let events = [];
  let now = new Date().getTime();

  projData.forEach(r => {
    if (!r[0] && !r[1]) return;
    let pId = r[0]; let cat = r[1]; let status = r[5];
    let nDate = r[6]; let nStage = r[7]; let gDate = r[8];

    if (status !== 'Live' && status !== 'On Hold') {
       if(nDate && nDate !== '') {
          let t = new Date(nDate).getTime();
          if(!isNaN(t)) events.push({ date: safeDate(nDate), rawDate: t, type: (t >= now ? 'future' : 'delayed'), title: `🎯 Target: ${nStage}`, desc: cat, projId: pId, isFF: false });
       }
       if(gDate && gDate !== '') {
          let t = new Date(gDate).getTime();
          if(!isNaN(t)) events.push({ date: safeDate(gDate), rawDate: t, type: (t >= now ? 'future' : 'delayed'), title: `🏁 Planned Go-Live`, desc: cat, projId: pId, isFF: false });
       }
    }
  });

  let processedHistory = new Set(); 
  histData.forEach(r => {
     if (!r[0]) return;
     let d = r[0]; let crList = r[1]; let phase = r[3];
     if(d && phase && ['BA Process', 'Development', 'QA Testing', 'UAT Testing', 'IS Audit Review', 'Live'].includes(phase)) {
        let t = new Date(d).getTime();
        if(!isNaN(t) && crList) {
            let primaryCr = String(crList).split(',').map(s => s.trim()).filter(s => s)[0];
            if(primaryCr) {
                let pName = crToProj[primaryCr] || crList;
                let uniqKey = `${phase}_${primaryCr}`;
                
                if(!processedHistory.has(uniqKey)) {
                    processedHistory.add(uniqKey);
                    events.push({ date: safeDate(d), rawDate: t, type: 'past', title: `✓ Reached ${phase}`, desc: pName, projId: '', isFF: false });
                }
            }
        }
     }
  });

  ffData.forEach(r => {
     if (!r[0]) return;
     let ffNo = r[0]; let cat = r[1]; let name = r[2]; let repDate = r[4]; let liveDate = r[5]; let status = r[6];
     
     if(repDate && repDate !== '') {
         let t = new Date(repDate).getTime();
         if(!isNaN(t)) events.push({ date: safeDate(repDate), rawDate: t, type: 'ff-reported', title: `🔥 FF Reported`, desc: `${ffNo} - ${name}`, projId: '', ffNo: ffNo, isFF: true });
     }
     
     if(status === 'Resolved' && liveDate && liveDate !== '') {
         let t = new Date(liveDate).getTime();
         if(!isNaN(t)) events.push({ date: safeDate(liveDate), rawDate: t, type: 'ff-resolved', title: `✅ FF Resolved`, desc: `${ffNo} - ${name}`, projId: '', ffNo: ffNo, isFF: true });
     }
  });

  events.sort((a,b) => a.rawDate - b.rawDate);
  return events;
}

function getDashboardMetrics() {
  const ss = getDatabase();
  const projectSheet = ss.getSheetByName('Projects');
  const crSheet = ss.getSheetByName('CR_BR_Tracker');
  const ffSheet = ss.getSheetByName('Firefights');

  let pData = projectSheet.getDataRange().getValues();
  let cData = crSheet.getDataRange().getValues();
  let fData = ffSheet.getDataRange().getValues();
  
  pData.shift(); cData.shift(); fData.shift(); 

  let metrics = { 
    proj: { total: [], ongoing: [], hold: [], uat: [], live: [] },
    cr: { total: [], ongoing: [], hold: [], uat: [], live: [] },
    ff: { active: 0, resolved: 0 }
  };

  pData.forEach(row => {
    if (!row[0] && !row[1]) return;
    let status = row[5] || 'Not Started Yet';
    let pObj = { id: row[0], name: row[1], status: status };
    
    metrics.proj.total.push(pObj);
    if (status === 'Live') metrics.proj.live.push(pObj);
    else metrics.proj.ongoing.push(pObj);

    if (status === 'On Hold') metrics.proj.hold.push(pObj);
    if (status === 'UAT Testing') metrics.proj.uat.push(pObj);
  });

  cData.forEach(row => {
    if (!row[0] && !row[1]) return;
    let status = row[5] || 'Not Started Yet';
    let cObj = { id: row[1], no: row[0], desc: row[4], status: status, dev: row[3], ba: row[8], qa: row[9], pm: row[10] }; 
    
    metrics.cr.total.push(cObj);
    if (status === 'Live') metrics.cr.live.push(cObj);
    else metrics.cr.ongoing.push(cObj);

    if (status === 'On Hold') metrics.cr.hold.push(cObj);
    if (status === 'UAT Testing') metrics.cr.uat.push(cObj);
  });

  fData.forEach(row => {
    if (!row[0] && !row[2]) return;
    if (row[6] === 'Resolved') metrics.ff.resolved++;
    else metrics.ff.active++;
  });

  return metrics;
}

function getExecutiveDashboard() {
  const ss = getDatabase();
  const projectSheet = ss.getSheetByName('Projects');
  const projectData = projectSheet.getDataRange().getValues();
  projectData.shift(); 
  let dashboardData = [];
  projectData.forEach(row => {
    if (!row[0] && !row[1]) return;
    if(row[5] !== 'Live') { 
      dashboardData.push({
        projectId: row[0], majorCategory: row[1], currentStatus: row[5] || 'Not Started Yet',
        nextStageDate: safeDate(row[6]), nextStage: row[7] || 'Financial Approval', plannedLiveDate: safeDate(row[8]) 
      });
    }
  });
  return dashboardData;
}

function getFirefightsData() {
  const ss = getDatabase();
  const ffSheet = ss.getSheetByName('Firefights');
  const data = ffSheet.getDataRange().getValues();
  data.shift(); 
  let ffList = [];
  data.forEach(row => {
    if (!row[0] && !row[2]) return;
    if(row[6] !== 'Resolved') { 
      ffList.push({
        ffNo: row[0], category: row[1], ffName: row[2], description: row[3],
        reportedDate: safeDate(row[4]), status: row[6]
      });
    }
  });
  return ffList;
}

function getHistoryData() {
  const ss = getDatabase();
  const projectSheet = ss.getSheetByName('Projects');
  const crSheet = ss.getSheetByName('CR_BR_Tracker');
  
  const projectData = projectSheet.getDataRange().getValues();
  const crData = crSheet.getDataRange().getValues();
  projectData.shift(); crData.shift();
  
  let completedProjects = [];
  projectData.forEach(row => {
    if (!row[0] && !row[1]) return;
    if(row[5] === 'Live') {
      let pId = row[0]; let relatedCRs = [];
      crData.forEach(crRow => { 
        if(crRow[1] == pId) {
            let splitCRs = crRow[0].toString().split(',').map(s => s.trim()).filter(s => s);
            relatedCRs.push(...splitCRs);
        }
      });
      completedProjects.push({ projectId: pId, majorCategory: row[1], crList: [...new Set(relatedCRs)].join(', ') || 'N/A', liveDate: safeDate(row[8]) });
    }
  });

  const ffSheet = ss.getSheetByName('Firefights');
  const ffData = ffSheet.getDataRange().getValues();
  ffData.shift();
  let completedFFs = [];
  ffData.forEach(row => {
    if (!row[0] && !row[2]) return;
    if(row[6] === 'Resolved') {
      completedFFs.push({ ffNo: row[0], category: row[1], ffName: row[2], description: row[3], liveDate: safeDate(row[5]) });
    }
  });
  return { projects: completedProjects, firefights: completedFFs };
}

function getProjectDetails(projectId) {
  const ss = getDatabase();
  const crSheet = ss.getSheetByName('CR_BR_Tracker');
  const histSheet = ss.getSheetByName('Remarks_History');
  
  let crData = crSheet.getDataRange().getValues(); crData.shift();
  let histData = histSheet.getDataRange().getValues(); histData.shift();
  
  let crList = [];
  crData.forEach(row => {
    if(row[1] == projectId) {
      let rawCrString = (row[0] || '').toString();
      let rowCRs = rawCrString.split(',').map(s => s.trim()).filter(s => s);
      rowCRs.forEach(crNo => {
        let d = new Date(row[2]);
        let iso = isNaN(d.getTime()) ? new Date().toISOString() : d.toISOString();
        crList.push({
          crNo: crNo,
          description: row[4],
          phase: row[5] || 'Not Started Yet',
          developer: row[3],
          ba: row[8] || '',
          qa: row[9] || '',
          pm: row[10] || '',
          initiatedDate: iso
        });
      });
    }
  });

  let historyList = [];
  let crNumbers = crList.map(c => c.crNo);
  histData.forEach(row => {
    let histCrStr = (row[1] || '').toString();
    let matches = crNumbers.some(c => histCrStr.includes(c));
    if(matches) {
      let d = new Date(row[0]);
      let iso = isNaN(d.getTime()) ? new Date().toISOString() : d.toISOString();
      historyList.push({
        rawDate: iso,
        date: safeDate(row[0], true),
        phase: row[3] || 'Not Started Yet',
        user: row[2],
        remark: row[4],
        crList: histCrStr
      });
    }
  });
  
  return { crs: crList, history: historyList.reverse() };
}

function logProgressUpdate(dataObj) {
  try {
    const ss = getDatabase();
    const historySheet = ss.getSheetByName('Remarks_History');
    const crSheet = ss.getSheetByName('CR_BR_Tracker');
    const projectSheet = ss.getSheetByName('Projects');
    
    let timestamp = new Date();
    let currentUser = Session.getActiveUser().getEmail() || 'System User';

    let projData = projectSheet.getDataRange().getValues();
    let currentProjRow = -1;
    let wasOnHold = false;
    
    if(dataObj.projectId) {
      for (let i = 1; i < projData.length; i++) {
        if (projData[i][0] == dataObj.projectId) {
          currentProjRow = i;
          if(projData[i][5] === 'On Hold') wasOnHold = true;
          break;
        }
      }
    }

    let finalRemark = dataObj.remark ? dataObj.remark.trim() : `System logged status update to [${dataObj.newPhase}]`;

    if (wasOnHold && dataObj.newPhase !== 'On Hold') {
      let historyData = historySheet.getDataRange().getValues();
      let lastDate = new Date(); 
      for (let i = historyData.length - 1; i > 0; i--) {
        if (String(historyData[i][1]).includes(dataObj.crBrList.split(',')[0].trim())) {
          lastDate = new Date(historyData[i][0]); break;
        }
      }
      let daysHeld = Math.floor((new Date() - lastDate) / (1000 * 60 * 60 * 24));
      finalRemark = `[Resumed from Hold. Delayed for ${daysHeld} days] ` + finalRemark;
    }

    historySheet.appendRow([timestamp, dataObj.crBrList, currentUser, dataObj.newPhase, finalRemark, dataObj.nextStep]);
    
    let crData = crSheet.getDataRange().getValues();
    let affectedCRs = dataObj.crBrList ? dataObj.crBrList.split(',').map(item => item.trim()).filter(i => i) : [];
    
    if (affectedCRs.length === 0 && dataObj.projectId) {
       for (let i = 1; i < crData.length; i++) {
         if (crData[i][1] == dataObj.projectId) {
            let rowCRs = crData[i][0].toString().split(',').map(s => s.trim()).filter(s => s);
            affectedCRs.push(...rowCRs);
         }
       }
    }

    for (let i = 1; i < crData.length; i++) {
      let rowCRs = crData[i][0].toString().split(',').map(s => s.trim()).filter(s => s);
      let isAffected = rowCRs.some(r => affectedCRs.includes(r));
      if (isAffected) {
        if (dataObj.newPhase && dataObj.newPhase !== "") crSheet.getRange(i + 1, 6).setValue(dataObj.newPhase); 
        if(dataObj.dev && dataObj.dev.trim() !== "") crSheet.getRange(i + 1, 4).setValue(dataObj.dev.trim());
        if(dataObj.ba && dataObj.ba.trim() !== "") crSheet.getRange(i + 1, 9).setValue(dataObj.ba.trim());
        if(dataObj.qa && dataObj.qa.trim() !== "") crSheet.getRange(i + 1, 10).setValue(dataObj.qa.trim());
        if(dataObj.pm && dataObj.pm.trim() !== "") crSheet.getRange(i + 1, 11).setValue(dataObj.pm.trim());
      }
    }

    if(currentProjRow !== -1) {
      if (dataObj.newPhase && dataObj.newPhase !== "") projectSheet.getRange(currentProjRow + 1, 6).setValue(dataObj.newPhase); 
      if (dataObj.targetDate && dataObj.targetDate.trim() !== "") projectSheet.getRange(currentProjRow + 1, 7).setValue(dataObj.targetDate); 
      if (dataObj.nextStep && dataObj.nextStep !== "") projectSheet.getRange(currentProjRow + 1, 8).setValue(dataObj.nextStep); 
      if (dataObj.plannedLiveDate && dataObj.plannedLiveDate.trim() !== "") projectSheet.getRange(currentProjRow + 1, 9).setValue(dataObj.plannedLiveDate); 
    }
    
    SpreadsheetApp.flush(); 
    return { success: true, message: 'System updated successfully.' };
  } catch (err) { return { success: false, message: 'Error: ' + err.toString() }; }
}

function addNewProject(dataObj) {
  try {
    const ss = getDatabase();
    const projectSheet = ss.getSheetByName('Projects');
    const crSheet = ss.getSheetByName('CR_BR_Tracker');
    
    let projData = projectSheet.getDataRange().getValues();
    projData.shift(); 
    let targetProjectId = null;

    for (let i = 0; i < projData.length; i++) {
      if (projData[i][1] && projData[i][1].toString().trim().toLowerCase() === dataObj.majorCategory.trim().toLowerCase()) {
        targetProjectId = projData[i][0]; break;
      }
    }
    
    if (!targetProjectId) {
      targetProjectId = 'PROJ-' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), "yyyyMMddHHmmss");
      projectSheet.appendRow([
        targetProjectId,
        dataObj.majorCategory,
        APP_CONFIG.DEPARTMENT_NAME,
        APP_CONFIG.DEPARTMENT_NAME + ' Management',
        dataObj.developer,
        'Not Started Yet',
        dataObj.targetDate,
        'Requirement Gathering',
        dataObj.plannedLiveDate
      ]);
    }

    let crNos = dataObj.crNo.split(',').map(s => s.trim()).filter(s => s);
    if(crNos.length === 0) crNos = ['CR-TBD'];
    crNos.forEach(cr => {
        crSheet.appendRow([cr, targetProjectId, new Date(), dataObj.developer, dataObj.description, 'Not Started Yet', '', '', dataObj.ba, dataObj.qa, dataObj.pm]);
    });
    
    SpreadsheetApp.flush(); 
    return { success: true, message: 'New Project/CR successfully integrated into database.' };
  } catch (err) { return { success: false, message: err.toString() }; }
}

function logFirefight(dataObj) {
  try {
    const ss = getDatabase();
    const ffSheet = ss.getSheetByName('Firefights');
    ffSheet.appendRow([dataObj.ffNo, dataObj.category, dataObj.ffName, dataObj.description, dataObj.reportedDate, '', 'Active']);
    SpreadsheetApp.flush(); 
    return { success: true, message: 'Critical Firefight logged successfully.' };
  } catch (err) { return { success: false, message: err.toString() }; }
}

function resolveFirefight(dataObj) {
  try {
    const ss = getDatabase();
    const ffSheet = ss.getSheetByName('Firefights');
    const data = ffSheet.getDataRange().getValues();
    for(let i = 1; i < data.length; i++) {
      if(data[i][0] === dataObj.ffNo) {
        ffSheet.getRange(i + 1, 6).setValue(dataObj.liveDate);
        ffSheet.getRange(i + 1, 7).setValue('Resolved'); 
        break;
      }
    }
    SpreadsheetApp.flush(); 
    return { success: true, message: 'Firefight resolved and archived to History.' };
  } catch (err) { return { success: false, message: err.toString() }; }
}

function logFirefightRemark(dataObj) {
  try {
    const ss = getDatabase();
    const historySheet = ss.getSheetByName('Remarks_History');
    let timestamp = new Date();
    let currentUser = Session.getActiveUser().getEmail() || 'System User';
    
    historySheet.appendRow([timestamp, dataObj.ffNo, currentUser, 'Firefight Update', dataObj.remark, '']);
    SpreadsheetApp.flush();
    return { success: true, message: 'Firefight remark logged successfully.' };
  } catch (err) { return { success: false, message: err.toString() }; }
}
