/**
 * BABY HUEY PROJECT ESTIMATOR — automatic per-project workbooks.
 * Run setupBabyHueyEstimator() once, deploy as Web App, then set the /exec URL in index.html.
 *
 * Every client submission creates:
 *  - Private project folder + reference uploads
 *  - Private Internal Cost Sheet (hours, costs, complexity override, notes)
 *  - Separate private Client Quotation spreadsheet (draft)
 *  - Master register row with both links
 *
 * The quotation is NEVER auto-shared. Producer reviews and shares it deliberately.
 */

const CONFIG = {
  MASTER_NAME: 'BABY HUEY — Project Estimator Register',
  MASTER_TAB: 'Project Register',
  ROOT_FOLDER: 'BABY HUEY Projects',
  MAX_FILES: 50,
  MAX_FILE_BYTES: 5 * 1024 * 1024,
  COMPLEXITY: ['Basic','Intermediate','Advanced','Hard','Complex'],
  STATUS: ['New','Reviewing','Quoted','Approved','Declined','On Hold']
};
const MASTER_HEADERS = [
  'Submitted At','Submission ID','Client / Company','Contact','Service','Online Reference',
  'Frame IN URL','Frame OUT URL','Other Screenshot URLs','Duration (sec)','Estimated Shots',
  'Output Resolution','Deadline','Client Visual Complexity','Internal Cost Sheet URL',
  'Client Quotation URL','Producer Status','Producer Notes','Initial Hours','Initial Days','Initial Estimate'
];

function setupBabyHueyEstimator() {
  const props = PropertiesService.getScriptProperties();
  let ss;
  const id = props.getProperty('BH_MASTER_ID');
  if (id) { try { ss = SpreadsheetApp.openById(id); } catch(e) {} }
  if (!ss) {
    ss = SpreadsheetApp.create(CONFIG.MASTER_NAME);
    props.setProperty('BH_MASTER_ID', ss.getId());
  }
  let sh = ss.getSheetByName(CONFIG.MASTER_TAB) || ss.getSheets()[0];
  sh.setName(CONFIG.MASTER_TAB);
  sh.clear();
  sh.getRange(1,1,1,MASTER_HEADERS.length).setValues([MASTER_HEADERS]);
  sh.setFrozenRows(1);
  sh.getRange(1,1,1,MASTER_HEADERS.length).setBackground('#263746').setFontColor('#fff').setFontWeight('bold').setWrap(true);
  sh.setRowHeight(1,44);
  [145,180,180,145,180,240,240,240,300,110,110,140,120,170,300,300,130,260,120,120,170]
    .forEach((w,i)=>sh.setColumnWidth(i+1,w));
  sh.getRange('A:A').setNumberFormat('dd mmm yyyy hh:mm');
  sh.getRange('S:T').setNumberFormat('0.0');
  sh.getRange('U:U').setNumberFormat('"Rp" #,##0');
  sh.getRange('A1:U1').createFilter();
  const folder = getRootFolder_();
  Logger.log('MASTER REGISTER: '+ss.getUrl());
  Logger.log('PROJECTS FOLDER: '+folder.getUrl());
  return {masterUrl:ss.getUrl(),projectsFolderUrl:folder.getUrl()};
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const raw = e && e.postData && e.postData.contents || '';
    if (!raw || raw.length > 18*1024*1024) throw new Error('Invalid or oversized request.');
    const d = JSON.parse(raw);
    if (!d.client || !d.contact || !d.service || !d.submissionId) throw new Error('Missing required fields.');
    const masterId = PropertiesService.getScriptProperties().getProperty('BH_MASTER_ID');
    if (!masterId) throw new Error('Run setupBabyHueyEstimator() first.');

    const projectFolder = getRootFolder_().createFolder(cleanName_(d.submissionId+' - '+d.client));
    const refs = uploadReferences_(d, projectFolder);
    const internal = createInternalWorkbook_(d, projectFolder);
    const quote = createClientQuote_(d, projectFolder, internal);

    const internalSheet = SpreadsheetApp.openById(internal.id).getSheetByName('Internal Costing');
    internalSheet.getRange('Z1').setValue(quote.id);

    const master = SpreadsheetApp.openById(masterId).getSheetByName(CONFIG.MASTER_TAB);
    const frameIn = findRef_(refs,d.frameIn);
    const frameOut = findRef_(refs,d.frameOut);
    const others = refs.filter(x=>x.url!==frameIn && x.url!==frameOut).map(x=>x.name+': '+x.url).join('\n');
    const row = master.getLastRow()+1;
    master.getRange(row,1,1,MASTER_HEADERS.length).setValues([[
      new Date(),d.submissionId,d.client,d.contact,d.service,d.reference||'',
      frameIn,frameOut,others,d.duration||'',d.shotCount||'',d.resolution||'',
      d.deadline||'',d.clientComplexity||'Intermediate',internal.url,quote.url,
      'New','',Number(d.estimatedHours)||0,Number(d.estimatedDays)||0,Number(d.estimatedTotal)||0
    ]]);
    master.getRange(row,1,1,MASTER_HEADERS.length).setVerticalAlignment('top').setWrap(true);
    master.getRange(row,1).setNumberFormat('dd mmm yyyy hh:mm');
    master.getRange(row,21).setNumberFormat('"Rp" #,##0');
    return json_({ok:true,submissionId:d.submissionId,internalCostSheetUrl:internal.url,clientQuotationUrl:quote.url,projectFolderUrl:projectFolder.getUrl()});
  } catch(err) {
    return json_({ok:false,error:String(err && err.message || err)});
  } finally {
    lock.releaseLock();
  }
}

function createInternalWorkbook_(d, folder) {
  const ss = SpreadsheetApp.create('BH INTERNAL - '+cleanName_(d.client)+' - '+d.submissionId);
  DriveApp.getFileById(ss.getId()).moveTo(folder);
  const sh = ss.getSheets()[0];
  sh.setName('Internal Costing');
  const prod = Array.isArray(d.productionRows)?d.productionRows:[];
  const ops = Array.isArray(d.operationalRows)?d.operationalRows:[];
  const clientLevel = normalizeLevel_(d.clientComplexity);
  const baseFactor = factor_(clientLevel);

  sh.getRange('A1:D1').merge().setValue('BABY HUEY PROJECT — INTERNAL COST SHEET')
    .setBackground('#263746').setFontColor('#fff').setFontWeight('bold').setFontSize(14);
  sh.getRange('A2:B13').setValues([
    ['Submission ID',d.submissionId],['Client / Company',d.client],['Contact',d.contact],
    ['Service',d.service],['Online Reference',d.reference||'-'],
    ['Client Visual Complexity',clientLevel],['Producer Visual Complexity Override',''],
    ['Final Visual Complexity',''],['Complexity Factor',''],
    ['Estimated Hours',Number(d.estimatedHours)||0],['Estimated Production Days',Number(d.estimatedDays)||0],
    ['Deadline',d.deadline||'-']
  ]);
  sh.getRange('A2:A13').setFontWeight('bold');
  sh.getRange('B9').setFormula('=IF(B8<>\"\",B8,B7)');
  sh.getRange('B10').setFormula('=IF(B9=\"Basic\",0.55,IF(B9=\"Intermediate\",0.72,IF(B9=\"Advanced\",0.86,IF(B9=\"Hard\",0.93,1))))');
  sh.getRange('B8').setBackground('#FFF2CC').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(CONFIG.COMPLEXITY,true).setAllowInvalid(false).build()
  );
  sh.getRange('B9:B9').setBackground('#E2F0D9');
  sh.getRange('B10').setNumberFormat('0%');
  sh.getRange('B11:B12').setNumberFormat('0.0');

  let r=15;
  sh.getRange(r,1,1,4).setValues([['PRODUCTION BREAKDOWN','Hours','Submitted Cost','Adjusted Cost']]);
  styleHeader_(sh.getRange(r,1,1,4)); r++;
  const prodStart=r;
  prod.forEach(x=>{
    sh.getRange(r,1,1,4).setValues([[String(x.name||'Production task'),Number(x.hours)||0,Number(x.cost)||0,'']]);
    sh.getRange(r,4).setFormula(`=IFERROR(C${r}*$B$10/${baseFactor},C${r})`);
    r++;
  });
  const prodEnd=r-1;
  sh.getRange(r,1,1,4).setValues([['PRODUCTION SUBTOTAL',`=SUM(B${prodStart}:B${prodEnd})`,`=SUM(C${prodStart}:C${prodEnd})`,`=SUM(D${prodStart}:D${prodEnd})`]]);
  sh.getRange(r,1,1,4).setFontWeight('bold').setBackground('#D9EAF7');
  const prodTotalRow=r; r+=2;

  sh.getRange(r,1,1,3).setValues([['OPERATIONAL COSTS','Submitted Cost','Adjusted Cost']]);
  styleHeader_(sh.getRange(r,1,1,3)); r++;
  const opsStart=r;
  ops.forEach(x=>{
    sh.getRange(r,1,1,3).setValues([[String(x.name||'Operational cost'),Number(x.cost)||0,'']]);
    sh.getRange(r,3).setFormula(`=IFERROR(B${r}*$B$10/${baseFactor},B${r})`);
    r++;
  });
  const opsEnd=r-1;
  sh.getRange(r,1,1,3).setValues([['OPERATIONAL SUBTOTAL',`=SUM(B${opsStart}:B${opsEnd})`,`=SUM(C${opsStart}:C${opsEnd})`]]);
  sh.getRange(r,1,1,3).setFontWeight('bold').setBackground('#D9EAF7');
  const opsTotalRow=r; r+=2;

  sh.getRange(r,1,1,3).setValues([['ADDITIONAL COSTS','Quantity / Rate','Amount']]);
  styleHeader_(sh.getRange(r,1,1,3)); r++;
  const includedRow=r;
  sh.getRange(r,1,1,3).setValues([['Included revision rounds',Number(d.includedRevisionRounds)||3,'Included']]); r++;
  const resolutionRow=r;
  sh.getRange(r,1,1,3).setValues([['Output resolution upgrade',Number(d.resolutionRate)||0,'']]);
  sh.getRange(r,3).setFormula(`=D${prodTotalRow}*B${r}`); r++;
  const extraRevisionRow=r;
  sh.getRange(r,1,1,3).setValues([['Additional revision rounds',Number(d.extraRevisionRounds)||0,Number(d.revisionCost)||0]]); r++;
  const rushRow=r;
  sh.getRange(r,1,1,3).setValues([['Rush fee',Number(d.rushRate)||0,Number(d.rushFee)||0]]);
  sh.getRange(r,3).setFormula(`=${Number(d.rushFee)||0}*$B$10/${baseFactor}`); r++;
  const totalRow=r;
  sh.getRange(r,1,1,3).setValues([['PRODUCER ADJUSTED PROJECT TOTAL','',`=D${prodTotalRow}+C${opsTotalRow}+C${resolutionRow}+C${extraRevisionRow}+C${rushRow}`]]);
  sh.getRange(r,1,1,3).setFontWeight('bold').setFontSize(12).setBackground('#D9EAD3');
  r+=2;
  sh.getRange(r,1,1,2).setValues([['Producer Status','New']]);
  sh.getRange(r,2).setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(CONFIG.STATUS,true).build());
  r++;
  sh.getRange(r,1,1,2).setValues([['Producer Notes','']]);

  // Private project file metadata. Column Z is hidden.
  sh.getRange('Z1').setValue('');
  sh.hideColumns(26);
  sh.setFrozenRows(1);
  sh.setColumnWidth(1,320); sh.setColumnWidth(2,160); sh.setColumnWidth(3,170); sh.setColumnWidth(4,170);
  sh.getRange('C:D').setNumberFormat('"Rp" #,##0');
  sh.getRange(`B${prodStart}:B${prodEnd}`).setNumberFormat('0.0');
  sh.getRange(`B${opsStart}:C${opsEnd}`).setNumberFormat('"Rp" #,##0');
  sh.getRange(`B${extraRevisionRow}:C${rushRow}`).setNumberFormat('"Rp" #,##0');
  sh.getRange(`B${resolutionRow}`).setNumberFormat('0%');
  sh.getRange(`C${totalRow}`).setNumberFormat('"Rp" #,##0');
  sh.getRange(`A1:D${r}`).setVerticalAlignment('middle').setWrap(true);
  return {id:ss.getId(),url:ss.getUrl(),prodStart:prodStart,prodTotalRow:prodTotalRow,opsTotalRow:opsTotalRow,resolutionRow:resolutionRow,extraRevisionRow:extraRevisionRow,rushRow:rushRow,totalRow:totalRow};
}

function createClientQuote_(d, folder, internal) {
  const ss = SpreadsheetApp.create('BH QUOTATION DRAFT - '+cleanName_(d.client)+' - '+d.submissionId);
  DriveApp.getFileById(ss.getId()).moveTo(folder);
  const sh=ss.getSheets()[0]; sh.setName('Client Quotation');
  const prod=Array.isArray(d.productionRows)?d.productionRows:[];
  const internalId=internal.id;

  sh.getRange('A1:C1').merge().setValue('BABY HUEY PROJECT')
    .setBackground('#263746').setFontColor('#fff').setFontSize(18).setFontWeight('bold');
  sh.getRange('A2:C2').merge().setValue('PROJECT ESTIMATE / QUOTATION — DRAFT');
  sh.getRange('A3:B9').setValues([
    ['Submission ID',d.submissionId],['Client',d.client],['Service',d.service],
    ['Reference',d.reference||'See project reference attachments'],['Output',d.resolution||'-'],
    ['Duration / Shots',d.duration?d.duration+' seconds':(d.shotCount||'-')+' shots'],
    ['Deadline',d.deadline||'-']
  ]);
  sh.getRange('A11:C11').setValues([['Production Scope','Estimated Cost','Notes']]);
  styleHeader_(sh.getRange('A11:C11'));

  let row=12;
  prod.forEach((x,i)=>{
    sh.getRange(row,1).setValue(String(x.name||'Production task'));
    sh.getRange(row,2).setFormula(`=IMPORTRANGE("${internalId}","'Internal Costing'!D${internal.prodStart+i}")`);
    sh.getRange(row,3).setValue('Subject to Producer review');
    row++;
  });

  const prodSubtotalRow=row;
  sh.getRange(row,1).setValue('Production subtotal');
  sh.getRange(row,2).setFormula(`=IMPORTRANGE("${internalId}","'Internal Costing'!D${internal.prodTotalRow}")`);
  sh.getRange(row,3).setValue('Draft estimate'); row++;

  sh.getRange(row,1).setValue('Operational & project expenses');
  sh.getRange(row,2).setFormula(`=IMPORTRANGE("${internalId}","'Internal Costing'!C${internal.opsTotalRow}")`);
  sh.getRange(row,3).setValue('Included in project estimate'); row++;

  sh.getRange(row,1).setValue('Output resolution upgrade');
  sh.getRange(row,2).setFormula(`=IMPORTRANGE("${internalId}","'Internal Costing'!C${internal.resolutionRow}")`);
  sh.getRange(row,3).setValue((Number(d.resolutionRate)||0)===0?'Included in base price':d.resolution+' upgrade'); row++;

  sh.getRange(row,1).setValue('Included revision rounds');
  sh.getRange(row,2).setValue('Included');
  sh.getRange(row,3).setValue((Number(d.includedRevisionRounds)||3)+' rounds + QC'); row++;

  sh.getRange(row,1).setValue('Additional revisions');
  sh.getRange(row,2).setFormula(`=IMPORTRANGE("${internalId}","'Internal Costing'!C${internal.extraRevisionRow}")`);
  sh.getRange(row,3).setValue('As selected in submission'); row++;

  sh.getRange(row,1).setValue('Rush fee');
  sh.getRange(row,2).setFormula(`=IMPORTRANGE("${internalId}","'Internal Costing'!C${internal.rushRow}")`);
  sh.getRange(row,3).setValue('Based on selected deadline'); row++;

  const totalRow=row;
  sh.getRange(row,1).setValue('ESTIMATED PROJECT TOTAL');
  sh.getRange(row,2).setFormula(`=IMPORTRANGE("${internalId}","'Internal Costing'!C${internal.totalRow}")`);
  sh.getRange(row,3).setValue('Draft — subject to Producer confirmation');
  sh.getRange(row,1,1,3).setFontWeight('bold').setBackground('#D9EAD3');

  sh.getRange(totalRow+2,1,1,3).merge().setValue(
    'Preliminary estimate only. Final scope, schedule, payment terms, revision rounds and quotation are subject to Producer confirmation.'
  );
  sh.getRange(totalRow+2,1,1,3).setWrap(true);
  sh.getRange(totalRow+4,1,1,3).merge().setValue(
    'Producer note: Open this quotation once while signed in as the owner and click “Allow access” on the IMPORTRANGE prompt. After authorization, this client-facing sheet updates automatically when the Producer changes the complexity override or cost figures in the private Internal Cost Sheet.'
  );
  sh.getRange(totalRow+4,1,1,3).setWrap(true).setFontColor('#666666');

  sh.setColumnWidth(1,330);sh.setColumnWidth(2,180);sh.setColumnWidth(3,310);
  sh.getRange(`B12:B${totalRow}`).setNumberFormat('"Rp" #,##0');
  sh.getRange(`A1:C${totalRow+4}`).setVerticalAlignment('middle').setWrap(true);
  return {id:ss.getId(),url:ss.getUrl()};
}

function uploadReferences_(d, folder) {
  const files=Array.isArray(d.files)?d.files:[];
  if(files.length>CONFIG.MAX_FILES) throw new Error('Too many reference files.');
  const links=[];
  files.forEach(f=>{
    if(!f||!f.data||!f.name) return;
    const bytes=Utilities.base64Decode(f.data);
    if(bytes.length>CONFIG.MAX_FILE_BYTES) throw new Error('File exceeds 5 MB: '+f.name);
    const file=folder.createFile(Utilities.newBlob(bytes,f.mimeType||'application/octet-stream',cleanName_(d.submissionId+'_'+f.name)));
    links.push({name:f.name,url:file.getUrl()});
  });
  return links;
}
function findRef_(links,name){if(!name)return '';const f=links.find(x=>x.name===name);return f?f.url:'';}
function normalizeLevel_(v){v=String(v||'Intermediate');return v==='High-end / Complex'?'Complex':(CONFIG.COMPLEXITY.includes(v)?v:'Intermediate');}
function factor_(v){return ({Basic:0.55,Intermediate:0.72,Advanced:0.86,Hard:0.93,Complex:1})[normalizeLevel_(v)];}
function getRootFolder_(){
  const p=PropertiesService.getScriptProperties();const id=p.getProperty('BH_ROOT_FOLDER_ID');
  if(id){try{return DriveApp.getFolderById(id);}catch(e){}}
  const f=DriveApp.createFolder(CONFIG.ROOT_FOLDER);p.setProperty('BH_ROOT_FOLDER_ID',f.getId());return f;
}
function cleanName_(v){return String(v||'Project').replace(/[\\/:*?"<>|#%{}~&]/g,'_').replace(/\s+/g,' ').slice(0,90);}
function styleHeader_(range){range.setBackground('#D9EAF7').setFontWeight('bold').setWrap(true);}
function json_(o){return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);}
