const CFG = {
  schema:  'Schema',
  calc:    'Calc',
  log:     'Log',
  analyse: 'Analyse',

  cbLogTextA1:  'F8',  cbLogA1:  'G8',
  cbClrTextA1:  'F9',  cbClrA1:  'G9',
  cbAnalTextA1: 'F10', cbAnalA1: 'G10',

  colors: {
    grow:'#D7F4D2', bloom:'#FFE3C4',
    core:'#0D47A1', coreLight:'#D7E6FF',
    calmag:'#40E0D0', mono:'#D1C4E9',
    inputBefore:'#FFF3B0', inputAfter:'#FFD966',
    ecHead:'#EFEFEF', zielEC:'#A9D08E',
    borderBefore:'#C00000', borderAfter:'#305496',
    hint:'#FFF2CC'
  },
  
 headersLog: [
    'Timestamp',
    'Wasserprofil','Strain','Breeder','Phase','Woche','Faktor_%',
    'Hahnwasser_L','RO_Wasser_L','Gesamtvolumen_L',
    'ProGrow_proL_g','ProGrow_Gesamt_g',
    'ProBloom_proL_g','ProBloom_Gesamt_g',
    'ProCore_proL_g','ProCore_Gesamt_g',
    'Fade_Gesamt_mL','Cleanse_Gesamt_mL',
    'ZielEC_skaliert_ppm500','IstEC_ppm500','pH_Mix',
    'pH_Soll_MIN','pH_Soll_MAX',
    'CalMag_used_mL_perL','Mono_used_mL_perL',
    'CalMag_used_total_mL','Mono_used_total_mL',
    'CalMag_Ca_add_mgL','CalMag_Mg_add_mgL','Mono_Mg_add_mgL',
    'Ziel_Ca_Mg_Ratio','Ist_Ca_Mg_Ratio','Ratio_Abw_%',
    'Drops_CalMag_total','Drops_Mono_total',
    'Drops_CalMag_perL','Drops_Mono_perL'
  ],

  analysis: { includePHBand: true }
};

const ROWS = {
  inputsTop:3, totalRow:11,
  fertHeader:18, calTop:25, infoTop:52,
  strainRow:15, breederRow:16
};

/* ======================= Einstieg/Trigger ======================= */
function buildAll(){
  let ss = SpreadsheetApp.getActiveSpreadsheet();
  if(!ss){ ss = SpreadsheetApp.create('Athena Pro – Sheet'); SpreadsheetApp.setActiveSpreadsheet(ss); }
  upsertSchema_(ss);
  upsertCalc_(ss);
  ensureLog_(ss);
  buildAnalysis_(ss);
  installButtonsAndMenus_(ss);
  ss.toast('Athena: Aufbau abgeschlossen.','Athena',3);
}

function onOpen(){ 
const ss=SpreadsheetApp.getActiveSpreadsheet(); 
  if(!ss) return; 
  wireButtons_(ss); 
  try{buildMenus_(ss);}catch(e){} 
}

function onEdit(e){ 
  try{ onEdit_buttons_(e); }catch(e){} 
}

/* ======================= Schema ======================= */
function upsertSchema_(ss){
  const C=CFG.colors;
  let sh=ss.getSheetByName(CFG.schema);
  if(!sh){ sh=ss.insertSheet(CFG.schema); }

  if(sh.getMaxRows()<120 || sh.getRange('A1').isBlank()){
    sh.clear(); sh.setColumnWidths(1,14,130);

    // Kopf mit Wochen-Zielen J/K (mg/L)
const H=["Week","Pro Grow (g/10L)","Pro Bloom (g/10L)","Pro Core (g/10L)","Fade (mL/10L)","Cleanse (mL/10L)","EC (ppm500)","pH Coco MIN","pH Coco MAX","Ziel Ca (mg/L)","Ziel Mg (mg/L)"];

    // Clone / Pre-Soak – moderat Ca/Mg damit Coco puffert, pH-Band wie üblich
    sh.getRange('A1').setValue('Clone').setFontWeight('bold');
    sh.getRange('A2:K2').setValues([H]).setFontWeight('bold').setBackground(C.ecHead);
    sh.getRange('A3:K4').setValues([
      // Week, Grow,Bloom,Core,Fade,Cleanse,EC,pHmin,pHmax, ZielCa, ZielMg
      ["Pre-Soak",0,0,0,0,26,0,5.5,6.2,70,28],
      ["Clone",0,12.9,7.7,0,3,1000,5.6,5.8,80,30]
    ]);

    // Veg – schrittweise aufbauen, Ratio ~2.5–3:1
    sh.getRange('A6').setValue('Veg').setFontWeight('bold');
    sh.getRange('A7:K7').setValues([H]).setFontWeight('bold').setBackground(C.ecHead);
    sh.getRange('A8:K11').setValues([
      ["W1",20.3,0,12.2,0,5,1500,5.8,6.2,95,36],
      ["W2",20.3,0,12.2,0,5,1500,5.8,6.2,100,40],
      ["W3",20.3,0,12.2,0,5,1500,5.8,6.2,105,42],
      ["W4",20.3,0,12.2,0,5,1500,5.8,6.2,110,45]
    ]);

// Flower – höheres Ca/Mg, dann zum Ende leicht zurück
    sh.getRange('A13').setValue('Flower').setFontWeight('bold');
    sh.getRange('A14:K14').setValues([H]).setFontWeight('bold').setBackground(C.ecHead);
    sh.getRange('A15:K23').setValues([
      ["W1",0,20.3,12.2,0,5,1500,6.0,6.4,112,45],
      ["W2",0,20.3,12.2,0,5,1500,6.0,6.4,115,46],
      ["W3",0,20.3,12.2,0,5,1500,6.0,6.4,118,48],
      ["W4",0,20.3,12.2,0,5,1500,6.0,6.4,120,50],
      ["W5",0,20.3,12.2,0,5,1500,6.0,6.4,120,50],
      ["W6",0,20.3,12.2,0,5,1500,6.0,6.4,118,48],
      ["W7",0,20.3,12.2,0,5,1500,6.0,6.4,115,46],
      ["W8",0,20.3,0,51,5,1500,6.0,6.4,110,45],
      ["W9",0,20.3,0,51,5,1500,6.0,6.4,105,42]
    ]);

    // Farben
    ['B2:B4','B7:B11','B14:B23'].forEach(r=>sh.getRange(r).setBackground(C.grow));
    ['C2:C4','C7:C11','C14:C23'].forEach(r=>sh.getRange(r).setBackground(C.bloom));
    ['D2:D4','D7:D11','D14:D23'].forEach(r=>sh.getRange(r).setBackground(C.coreLight));
  }

  // Wasserprofile (A25:K…)
  const headerRow=25;
  if(sh.getLastRow()<headerRow){ sh.insertRowsBefore(headerRow, headerRow-sh.getLastRow()); }
  if(sh.getMaxColumns()<11){ sh.insertColumnsAfter(sh.getMaxColumns(), 11-sh.getMaxColumns()); }
  const hdr=["Profil","Ort","Quelle","Ca (mg/L)","Mg (mg/L)","Na (mg/L)","KH (°dH)","GH (°dH)","Notizen","Ziel Ca (mg/L)","Ziel Mg (mg/L)"];
  if(sh.getRange(headerRow,1,1,11).isBlank()){ sh.getRange(headerRow,1,1,11).setValues([hdr]).setFontWeight('bold').setBackground(C.ecHead); }
  const names=sh.getRange(headerRow+1,1,Math.max(0,sh.getLastRow()-headerRow),1).getDisplayValues().map(r=>r[0]);
  if(names.indexOf("Mainz Petersaue (Wallaustraße)")==-1){
    sh.appendRow(["Mainz Petersaue (Wallaustraße)","Mainz","Leitungswasser",82,17,"","","","",100,40]);
  }

  // Percent Engine – editierbar (Defaults aus Produktannahmen, kalibrierbar)
  if(sh.getRange('A30').isBlank()){
    sh.getRange('A30').setValue('Percent Engine – Vorgaben').setFontWeight('bold');
    sh.getRange('A31:D31').setValues([["Produkt","std_dose (mL/L)","Ca_gain@std (mg/L)","Mg_gain@std (mg/L)"]]).setFontWeight('bold').setBackground(C.ecHead);
    sh.getRange('A32:D32').setValues([["Athena CalMag",1.0,25,13]]).setBackground(C.calmag);         // vorher 30/10
    sh.getRange('A33:D33').setValues([["CANNA Mono Mg 7%",1.0,"",50]]).setBackground(C.mono);        // vorher 86
  }

  // Strains
  if(sh.getRange('A36').isBlank()){
    sh.getRange('A36').setValue('Strains').setFontWeight('bold');
    sh.getRange('A37:B37').setValues([["Strain","Breeder"]]).setFontWeight('bold').setBackground(C.ecHead);
    sh.getRange('A38:B42').setValues([["",""],["",""],["",""],["",""],["",""]]);
  }

  // Ratio & Minima (global)
  sh.getRange('D36').setValue('Ziel Ca:Mg Verhältnis – Zahl (z. B. 3 für 3:1)').setFontWeight('bold').setBackground(C.ecHead);
  const e36 = sh.getRange('E36'); if(e36.isBlank()) e36.setValue(3);
  e36.setNumberFormat('0.00').setBackground(C.hint)
     .setNote('Zahl für Ca:Mg, z. B. 3 = 3:1')
     .setDataValidation(SpreadsheetApp.newDataValidation().requireNumberBetween(0.5, 10).setAllowInvalid(false).build());

  if(sh.getRange('D38').isBlank()){
    sh.getRange('D38').setValue('RO-Ziel Ca (mg/L)').setFontWeight('bold');
    sh.getRange('D39').setValue('RO-Ziel Mg (mg/L)').setFontWeight('bold');
    sh.getRange('D40').setValue('Min Ca (mg/L) – global').setFontWeight('bold');
    sh.getRange('D41').setValue('Min Mg (mg/L) – global').setFontWeight('bold');
    sh.getRange('E38').setValue(60);
    sh.getRange('E39').setValue(20);
    sh.getRange('E40').setValue(60);
    sh.getRange('E41').setValue(20);
    sh.getRange('D38:E41').setBackground(C.hint);
  }

  // Tropfengrößen
  if(sh.getRange('D42').isBlank()){
    sh.getRange('D42').setValue('Tropfengröße CalMag (mL/Tropfen)').setFontWeight('bold').setBackground(C.ecHead);
    sh.getRange('E42').setValue(0.055).setNumberFormat('0.000').setBackground(C.hint);
  }
  if(sh.getRange('D43').isBlank()){
    sh.getRange('D43').setValue('Tropfengröße Mono (mL/Tropfen)').setFontWeight('bold').setBackground(C.ecHead);
    sh.getRange('E43').setValue(0.055).setNumberFormat('0.000').setBackground(C.hint)
      .setNote('Wenn leer, wird E42 als Fallback genutzt.');
  }

  // Legende
  if(sh.getRange('K1').isBlank()){
    sh.getRange('K1:L1').merge().setValue('Legende').setFontWeight('bold').setBackground(C.ecHead).setHorizontalAlignment('center');
    sh.getRange('K2').setValue('Eingabe vor Mix'); sh.getRange('L2').setBackground(C.inputBefore);
    sh.getRange('K3').setValue('Eingabe nach Mix'); sh.getRange('L3').setBackground(C.inputAfter);
  }
}
