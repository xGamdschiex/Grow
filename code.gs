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

/* ======================= Calc ======================= */
function upsertCalc_(ss){
  const C=CFG.colors;
  const R=ROWS;
  const S=CFG.schema;
  let sh=ss.getSheetByName(CFG.calc);
  if(!sh){ sh=ss.insertSheet(CFG.calc); }

  // Mobile-freundliche Spaltenbreiten (weniger Spalten, breiter)
  sh.setColumnWidth(1,165);
  sh.setColumnWidth(2,130);
  sh.setColumnWidth(3,110);
  sh.setColumnWidth(4,90);
  sh.setColumnWidth(5,90);
  sh.setColumnWidth(6,155);
  sh.setColumnWidth(7,45);

  // Zeile 1: Titel
  sh.getRange('A1:E1').merge()
    .setValue('Athena Pro – Mix Rechner')
    .setFontWeight('bold').setFontSize(13)
    .setBackground(C.core).setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');

  sh.getRange('A2').setValue('Eingaben').setFontColor('#666666').setFontStyle('italic');

  // === EINGABEN (Zeilen 3–8) ===
  [
    [R.inputsTop,   'Wasserprofil'],
    [R.inputsTop+1, 'Phase'],
    [R.inputsTop+2, 'Woche'],
    [R.inputsTop+3, 'Faktor %'],
    [R.inputsTop+4, 'Hahnwasser (L)'],
    [R.inputsTop+5, 'RO-Wasser (L)'],
  ].forEach(([row,label])=>{
    sh.getRange(row,1).setValue(label).setFontWeight('bold');
    sh.getRange(row,2).setBackground(C.inputBefore);
  });
  if(sh.getRange(R.inputsTop+3,2).isBlank()) sh.getRange(R.inputsTop+3,2).setValue(100);

  // Dropdowns
  const schemaSh=ss.getSheetByName(S);
  if(schemaSh){
    const profileCount=Math.max(1,schemaSh.getLastRow()-25);
    sh.getRange(R.inputsTop,2).setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInRange(schemaSh.getRange(26,1,profileCount,1),true)
        .setAllowInvalid(true).build());
    sh.getRange(R.strainRow,2).setDataValidation(
      SpreadsheetApp.newDataValidation()
        .requireValueInRange(schemaSh.getRange(38,1,5,1),true)
        .setAllowInvalid(true).build());
  }
  sh.getRange(R.inputsTop+1,2).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['Clone','Veg','Flower'],true)
      .setAllowInvalid(false).build());
  sh.getRange(R.inputsTop+2,2).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireValueInList(['Pre-Soak','Clone','W1','W2','W3','W4','W5','W6','W7','W8','W9'],true)
      .setAllowInvalid(true).build());
  sh.getRange(R.inputsTop+3,2).setDataValidation(
    SpreadsheetApp.newDataValidation()
      .requireNumberBetween(1,200).setAllowInvalid(true).build());

  // === BUTTONS als Checkboxen (Zeilen 8–10, Spalten F+G) ===
  // Checkboxen funktionieren auf Mobile (Android/iOS) – Menüs nicht
  sh.getRange(CFG.cbLogTextA1).setValue('Mix loggen').setFontWeight('bold');
  sh.getRange(CFG.cbLogA1).insertCheckboxes().setValue(false).setBackground(C.zielEC);
  sh.getRange(CFG.cbClrTextA1).setValue('Eingaben löschen').setFontWeight('bold');
  sh.getRange(CFG.cbClrA1).insertCheckboxes().setValue(false).setBackground(C.bloom);
  sh.getRange(CFG.cbAnalTextA1).setValue('Zur Analyse').setFontWeight('bold');
  sh.getRange(CFG.cbAnalA1).insertCheckboxes().setValue(false).setBackground(C.mono);

  // Zeilen 9–10: Messwerte nach dem Mischen
  sh.getRange(9,1).setValue('Ist-EC (ppm500)').setFontWeight('bold');
  sh.getRange(9,2).setBackground(C.inputAfter)
    .setNote('Nach dem Mischen messen und eintragen.');
  sh.getRange(10,1).setValue('pH-Mix').setFontWeight('bold');
  sh.getRange(10,2).setBackground(C.inputAfter)
    .setNote('Gemessenen pH nach dem Mischen eintragen.');

  // === GESAMTVOLUMEN (Zeile 11) ===
  sh.getRange(R.totalRow,1).setValue('Gesamtvolumen (L)').setFontWeight('bold');
  sh.getRange(R.totalRow,2)
    .setFormula('=IFERROR(B'+(R.inputsTop+4)+'+B'+(R.inputsTop+5)+',"–")')
    .setFontWeight('bold').setBackground(C.coreLight).setNumberFormat('0.0');

  // === ZIELWERTE (Zeilen 12–14) ===
  sh.getRange(12,1).setValue('Ziel-EC (ppm500)').setFontWeight('bold');
  sh.getRange(12,2).setFormula(_phaseF_(S,R,7,false)).setBackground(C.zielEC).setNumberFormat('0');
  sh.getRange(13,1).setValue('pH-Soll MIN').setFontWeight('bold');
  sh.getRange(13,2).setFormula(_phaseF_(S,R,8,false)).setNumberFormat('0.0');
  sh.getRange(14,1).setValue('pH-Soll MAX').setFontWeight('bold');
  sh.getRange(14,2).setFormula(_phaseF_(S,R,9,false)).setNumberFormat('0.0');

  // === STRAIN / BREEDER (Zeilen 15–16) ===
  sh.getRange(R.strainRow,1).setValue('Strain').setFontWeight('bold');
  sh.getRange(R.strainRow,2).setBackground(C.inputBefore);
  sh.getRange(R.breederRow,1).setValue('Breeder').setFontWeight('bold');
  sh.getRange(R.breederRow,2)
    .setFormula('=IFERROR(INDEX('+S+'!B38:B42,MATCH(B'+R.strainRow+','+S+'!A38:A42,0)),"")')
    .setBackground(C.hint);

  // Zeile 17: Trennzeile
  sh.getRange(17,1,1,7).setBackground('#F0F0F0');
  sh.getRange(17,1).setValue('Dünger-Berechnung').setFontWeight('bold').setFontColor('#444444');

  // === DÜNGER-HEADER (Zeile 18) ===
  sh.getRange(R.fertHeader,1,1,4)
    .setValues([['Produkt','pro 10L','Gesamt','Einheit']])
    .setFontWeight('bold').setBackground(C.ecHead);

  // === DÜNGER-ZEILEN (Zeilen 19–23) ===
  const ferts=[
    ['Pro Grow', 2,C.grow,    'g/10L'],
    ['Pro Bloom',3,C.bloom,   'g/10L'],
    ['Pro Core', 4,C.coreLight,'g/10L'],
    ['Fade',     5,C.hint,    'mL/10L'],
    ['Cleanse',  6,C.hint,    'mL/10L'],
  ];
  ferts.forEach(([name,col,bg,unit],i)=>{
    const r=R.fertHeader+1+i;
    sh.getRange(r,1).setValue(name).setBackground(bg);
    sh.getRange(r,2).setFormula(_phaseF_(S,R,col,true)).setNumberFormat('0.00').setBackground(bg);
    sh.getRange(r,3).setFormula('=IFERROR(B'+r+'/10*B'+R.totalRow+',"–")').setNumberFormat('0.0').setBackground(bg);
    sh.getRange(r,4).setValue(unit);
  });

  // Zeile 24: Trennzeile
  sh.getRange(24,1,1,7).setBackground('#F0F0F0');
  sh.getRange(24,1).setValue('CalMag / Mono').setFontWeight('bold').setFontColor('#444444');

  // === CALMAG / MONO (ab Zeile 25) ===
  // Schema: B32=CalMag std_dose, C32=Ca_gain@std, D32=Mg_gain@std
  //         B33=Mono std_dose,   D33=Mono Mg_gain@std
  //         E42=CalMag Tropfengröße, E43=Mono Tropfengröße, E36=Ziel Ca:Mg
  const ct=R.calTop;
  sh.getRange(ct,1,1,3).setValues([['Parameter','Wert','Einheit']])
    .setFontWeight('bold').setBackground(C.ecHead);

  const calDefs=[
    // [label, formel, einheit, hintergrundfarbe]
    ['Ziel Ca (mg/L)',        _phaseF_(S,R,10,false),                             'mg/L',  null],
    ['Ziel Mg (mg/L)',        _phaseF_(S,R,11,false),                             'mg/L',  null],
    ['Wasser Ca (mg/L)',      '=IFERROR(INDEX('+S+'!D26:D200,MATCH(B3,'+S+'!A26:A200,0)),0)', 'mg/L', null],
    ['Wasser Mg (mg/L)',      '=IFERROR(INDEX('+S+'!E26:E200,MATCH(B3,'+S+'!A26:A200,0)),0)', 'mg/L', null],
    ['Bedarf Ca (mg/L)',      '=MAX(0,B'+(ct+1)+'-B'+(ct+3)+')',                  'mg/L',  C.calmag],
    ['Bedarf Mg (mg/L)',      '=MAX(0,B'+(ct+2)+'-B'+(ct+4)+')',                  'mg/L',  C.mono],
    ['CalMag (mL/L)',         '=IFERROR(B'+(ct+5)+'*'+S+'!B32/'+S+'!C32,0)',      'mL/L',  C.calmag],
    ['CalMag gesamt (mL)',    '=IFERROR(B'+(ct+7)+'*B'+R.totalRow+',0)',           'mL',    C.calmag],
    ['CalMag Ca liefert',     '=IFERROR(B'+(ct+7)+'*'+S+'!C32/'+S+'!B32,0)',      'mg/L',  C.calmag],
    ['CalMag Mg liefert',     '=IFERROR(B'+(ct+7)+'*'+S+'!D32/'+S+'!B32,0)',      'mg/L',  C.calmag],
    ['Mono-Mg-Bedarf',        '=MAX(0,B'+(ct+6)+'-B'+(ct+10)+')',                 'mg/L',  C.mono],
    ['Mono (mL/L)',           '=IFERROR(B'+(ct+11)+'*'+S+'!B33/'+S+'!D33,0)',     'mL/L',  C.mono],
    ['Mono gesamt (mL)',      '=IFERROR(B'+(ct+12)+'*B'+R.totalRow+',0)',          'mL',    C.mono],
    ['Mono Mg liefert',       '=IFERROR(B'+(ct+12)+'*'+S+'!D33/'+S+'!B33,0)',     'mg/L',  C.mono],
    ['Ist Ca (mg/L)',         '=B'+(ct+3)+'+B'+(ct+9),                             'mg/L',  C.hint],
    ['Ist Mg (mg/L)',         '=B'+(ct+4)+'+B'+(ct+10)+'+B'+(ct+14),              'mg/L',  C.hint],
    ['Ist Ca:Mg Ratio',       '=IFERROR(B'+(ct+15)+'/B'+(ct+16)+',"–")',           ':1',    C.hint],
    ['Ziel Ca:Mg Ratio',      '='+S+'!E36',                                        ':1',    C.hint],
    ['Ratio Abw %',           '=IFERROR((B'+(ct+17)+'/B'+(ct+18)+'-1)*100,"–")',   '%',     C.hint],
    ['Drops CalMag (ges.)',   '=IFERROR(B'+(ct+8)+'/'+S+'!E42,0)',                 'Tropfen',C.calmag],
    ['Drops Mono (ges.)',     '=IFERROR(B'+(ct+13)+'/'+S+'!E43,0)',                'Tropfen',C.mono],
    ['Drops CalMag (pro L)',  '=IFERROR(B'+(ct+7)+'/'+S+'!E42,0)',                 'Tr./L', C.calmag],
    ['Drops Mono (pro L)',    '=IFERROR(B'+(ct+12)+'/'+S+'!E43,0)',                'Tr./L', C.mono],
  ];
  calDefs.forEach(([label,formula,unit,bg],i)=>{
    const r=ct+1+i;
    sh.getRange(r,1).setValue(label).setFontWeight('bold');
    sh.getRange(r,2).setFormula(formula).setNumberFormat('0.00');
    sh.getRange(r,3).setValue(unit);
    if(bg) sh.getRange(r,1,1,3).setBackground(bg);
  });

  // Info-Hinweis (Zeile 52)
  sh.getRange(R.infoTop,1).setValue('Hinweise').setFontWeight('bold').setBackground(C.ecHead);
  sh.getRange(R.infoTop+1,1,1,5).merge()
    .setValue('Alle Werte basieren auf Wasserprofil + Athena-Schema.\n'+
              'Faktor 100% = Standard-Dosis. Buttons (G8/G9/G10) auch auf Mobile nutzbar.')
    .setWrap(true).setBackground(C.hint);
}

// Hilfsfunktion: Formel zum Nachschlagen von Phase/Woche-Werten aus dem Schema
// withFaktor=true: multipliziert mit Faktor% (für Dosen), false: Fixwerte (EC, pH, Ca, Mg)
function _phaseF_(S,R,col,withFaktor){
  const pi=R.inputsTop; // Phase ist pi+1, Woche ist pi+2, Faktor ist pi+3
  const fak=withFaktor?('*B'+(pi+3)+'/100'):'';
  return '=IFERROR(IF(B'+(pi+1)+'="Clone",'
    +'INDEX('+S+'!A3:K4,MATCH(B'+(pi+2)+','+S+'!A3:A4,0),'+col+'),'
    +'IF(B'+(pi+1)+'="Veg",'
    +'INDEX('+S+'!A8:K11,MATCH(B'+(pi+2)+','+S+'!A8:A11,0),'+col+'),'
    +'INDEX('+S+'!A15:K23,MATCH(B'+(pi+2)+','+S+'!A15:A23,0),'+col+')'
    +'))'+fak+',"–")';
}

/* ======================= Log ======================= */
function ensureLog_(ss){
  const C=CFG.colors;
  let sh=ss.getSheetByName(CFG.log);
  if(!sh){ sh=ss.insertSheet(CFG.log); }
  if(sh.getLastRow()===0||sh.getRange(1,1).isBlank()){
    sh.getRange(1,1,1,CFG.headersLog.length)
      .setValues([CFG.headersLog])
      .setFontWeight('bold').setBackground(C.ecHead);
    sh.setColumnWidth(1,160);
    sh.setColumnWidths(2,CFG.headersLog.length-1,110);
  }
  sh.setFrozenRows(1);
}

/* ======================= Analyse ======================= */
function buildAnalysis_(ss){
  const C=CFG.colors;
  const L=CFG.log;
  let sh=ss.getSheetByName(CFG.analyse);
  if(!sh){ sh=ss.insertSheet(CFG.analyse); }

  sh.setColumnWidths(1,8,130);

  sh.getRange('A1:E1').merge()
    .setValue('Athena Pro – Analyse')
    .setFontWeight('bold').setFontSize(13)
    .setBackground(C.core).setFontColor('#FFFFFF')
    .setHorizontalAlignment('center');
  sh.getRange('A2:E2').merge()
    .setValue('Auswertung der geloggten Mixes.')
    .setFontStyle('italic').setFontColor('#666666');

  // Zusammenfassung nach Phase
  sh.getRange(4,1,1,6)
    .setValues([['Phase','Mixes','Ø EC-Ziel','Ø EC-Ist','Ø pH-Mix','Ø CalMag mL/L']])
    .setFontWeight('bold').setBackground(C.ecHead);
  ['Clone','Veg','Flower'].forEach((phase,i)=>{
    const r=5+i;
    sh.getRange(r,1).setValue(phase);
    // Log-Spalten: E=Phase(5), S=ZielEC(19), T=IstEC(20), U=pH(21), X=CalMag_mL_perL(24)
    sh.getRange(r,2).setFormula('=COUNTIF('+L+'!E:E,"'+phase+'")');
    sh.getRange(r,3).setFormula('=IFERROR(AVERAGEIF('+L+'!E:E,"'+phase+'",'+L+'!S:S),"–")');
    sh.getRange(r,4).setFormula('=IFERROR(AVERAGEIF('+L+'!E:E,"'+phase+'",'+L+'!T:T),"–")');
    sh.getRange(r,5).setFormula('=IFERROR(AVERAGEIF('+L+'!E:E,"'+phase+'",'+L+'!U:U),"–")');
    sh.getRange(r,6).setFormula('=IFERROR(AVERAGEIF('+L+'!E:E,"'+phase+'",'+L+'!X:X),"–")');
    sh.getRange(r,3,1,4).setNumberFormat('0.00');
  });

  // Letzte Mixes Tabelle
  sh.getRange(10,1,1,8)
    .setValues([['Datum','Profil','Phase','Woche','EC-Ziel','EC-Ist','pH-Mix','CalMag mL/L']])
    .setFontWeight('bold').setBackground(C.ecHead);
  // QUERY: letzte 10 Einträge
  sh.getRange(11,1).setFormula(
    '=IFERROR(QUERY('+L+'!A:X,'
    +'"SELECT Col1,Col2,Col5,Col6,Col19,Col20,Col21,Col24 '
    +'WHERE Col1 IS NOT NULL AND Col1 <> \'Timestamp\' '
    +'ORDER BY Col1 DESC LIMIT 10",0),"")'
  );

  // Mobile-Hinweis
  sh.getRange(25,1,1,5).merge()
    .setValue('Hinweis: Auf mobilen Geräten (PWA/Startseitenverknüpfung) sind Menüs nicht verfügbar. '+
              'Bitte die Checkboxen im Calc-Sheet verwenden (G8 = loggen, G9 = löschen, G10 = Analyse).')
    .setBackground(C.hint).setWrap(true);
}

/* ======================= Buttons & Menüs ======================= */
function installButtonsAndMenus_(ss){
  wireButtons_(ss);
  try{ buildMenus_(ss); }catch(e){}
}

function wireButtons_(ss){
  const calc=ss.getSheetByName(CFG.calc);
  if(!calc) return;
  // Sicherstellen dass Checkboxen vorhanden sind (nicht nur Werte)
  [CFG.cbLogA1,CFG.cbClrA1,CFG.cbAnalA1].forEach(a1=>{
    const cell=calc.getRange(a1);
    const val=cell.getValue();
    if(val!==true && val!==false){ cell.insertCheckboxes().setValue(false); }
  });
}

// BUG FIX: getUi() wirft auf Mobile einen Fehler → try/catch ist Pflicht
function buildMenus_(ss){
  try{
    const ui=SpreadsheetApp.getUi();
    ui.createMenu('Athena Pro')
      .addItem('Alles aufbauen','buildAll')
      .addSeparator()
      .addItem('Mix loggen','logMix')
      .addItem('Eingaben löschen','clearInputs')
      .addSeparator()
      .addItem('Zur Analyse','gotoAnalyse')
      .addToUi();
  }catch(e){
    // Mobile: SpreadsheetApp.getUi() nicht verfügbar – Checkboxen verwenden
  }
}

// Globale Wrapper für Menü-Items
function logMix(){ logMix_(SpreadsheetApp.getActiveSpreadsheet()); }
function clearInputs(){ clearInputs_(SpreadsheetApp.getActiveSpreadsheet()); }
function gotoAnalyse(){
  const ss=SpreadsheetApp.getActiveSpreadsheet();
  const sh=ss.getSheetByName(CFG.analyse);
  if(sh) ss.setActiveSheet(sh);
}

/* ======================= onEdit Button-Handler ======================= */
function onEdit_buttons_(e){
  if(!e||!e.range) return;
  const sh=e.range.getSheet();
  if(sh.getName()!==CFG.calc) return;
  // BUG FIX: e.value kann boolean oder String sein – beide Varianten prüfen
  if(e.value!==true && e.value!=='TRUE') return;
  const a1=e.range.getA1Notation();
  const ss=sh.getParent();
  if(a1===CFG.cbLogA1){
    logMix_(ss);
    sh.getRange(CFG.cbLogA1).setValue(false);
  } else if(a1===CFG.cbClrA1){
    clearInputs_(ss);
    sh.getRange(CFG.cbClrA1).setValue(false);
  } else if(a1===CFG.cbAnalA1){
    const analSh=ss.getSheetByName(CFG.analyse);
    if(analSh) ss.setActiveSheet(analSh);
    sh.getRange(CFG.cbAnalA1).setValue(false);
  }
}

/* ======================= Aktionen ======================= */
function logMix_(ss){
  const calc=ss.getSheetByName(CFG.calc);
  const log=ss.getSheetByName(CFG.log);
  if(!calc||!log){ ss.toast('Fehler: Sheets fehlen.','Fehler',3); return; }
  const R=ROWS;
  const ct=R.calTop;
  const fh=R.fertHeader;
  const v=(row,col)=>{ const val=calc.getRange(row,col).getValue(); return val===''?null:val; };
  const row=[
    new Date(),
    v(R.inputsTop,2),     // Wasserprofil
    v(R.strainRow,2),     // Strain
    v(R.breederRow,2),    // Breeder
    v(R.inputsTop+1,2),   // Phase
    v(R.inputsTop+2,2),   // Woche
    v(R.inputsTop+3,2),   // Faktor_%
    v(R.inputsTop+4,2),   // Hahnwasser_L
    v(R.inputsTop+5,2),   // RO_Wasser_L
    v(R.totalRow,2),      // Gesamtvolumen_L
    v(fh+1,2),            // ProGrow_proL_g
    v(fh+1,3),            // ProGrow_Gesamt_g
    v(fh+2,2),            // ProBloom_proL_g
    v(fh+2,3),            // ProBloom_Gesamt_g
    v(fh+3,2),            // ProCore_proL_g
    v(fh+3,3),            // ProCore_Gesamt_g
    v(fh+4,3),            // Fade_Gesamt_mL
    v(fh+5,3),            // Cleanse_Gesamt_mL
    v(12,2),              // ZielEC_skaliert_ppm500
    v(9,2),               // IstEC_ppm500
    v(10,2),              // pH_Mix
    v(13,2),              // pH_Soll_MIN
    v(14,2),              // pH_Soll_MAX
    v(ct+7,2),            // CalMag_used_mL_perL
    v(ct+12,2),           // Mono_used_mL_perL
    v(ct+8,2),            // CalMag_used_total_mL
    v(ct+13,2),           // Mono_used_total_mL
    v(ct+9,2),            // CalMag_Ca_add_mgL
    v(ct+10,2),           // CalMag_Mg_add_mgL
    v(ct+14,2),           // Mono_Mg_add_mgL
    v(ct+18,2),           // Ziel_Ca_Mg_Ratio
    v(ct+17,2),           // Ist_Ca_Mg_Ratio
    v(ct+19,2),           // Ratio_Abw_%
    v(ct+20,2),           // Drops_CalMag_total
    v(ct+21,2),           // Drops_Mono_total
    v(ct+22,2),           // Drops_CalMag_perL
    v(ct+23,2),           // Drops_Mono_perL
  ];
  log.appendRow(row);
  ss.toast('Mix geloggt ✓','Log',3);
}

function clearInputs_(ss){
  const calc=ss.getSheetByName(CFG.calc);
  if(!calc) return;
  const R=ROWS;
  calc.getRange(R.inputsTop,2,6,1).clearContent();
  calc.getRange(9,2).clearContent();
  calc.getRange(10,2).clearContent();
  calc.getRange(R.strainRow,2).clearContent();
  calc.getRange(R.inputsTop+3,2).setValue(100); // Faktor zurücksetzen
  ss.toast('Eingaben gelöscht.','Reset',2);
}
