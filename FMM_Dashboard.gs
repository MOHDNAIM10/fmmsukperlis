/*******************************************************************
 * FMM DASHBOARD DINAMIK - KOMPLEKS PENTADBIRAN KERAJAAN NEGERI PERLIS
 * Kontrak No: S/PS/02/2025 | Kontraktor: SYNAR SETARA RESOURCES SDN BHD
 *
 * File ini perlu ditampal (paste) ke:
 *   Google Sheet → Extensions → Apps Script → Code.gs
 * kemudian klik Save (Ctrl+S) dan tutup Apps Script editor.
 * Buka semula Google Sheet. Menu baharu "🅵🅼🅼 Dashboard" akan muncul.
 *
 * Disediakan untuk: Mohd Naim, Pengurus Fasiliti SSRSB
 * Versi: 1.0 (Ogos 2026)
 *******************************************************************/

/* ------- KONFIGURASI TAB (jangan tukar nama melainkan tab juga ditukar) ------- */
const TAB = {
  CONFIG:   'CONFIG',
  INTERIM:  'INTERIM_HISTORY',
  CLAIM:    'CLAIM_BULANAN',
  BQ:       'BQ_SUMMARY',
  RNR:      'RNR_TRACKING',
  CSS:      'CSS_BULANAN',
  KPI:      'KPI_PRESTASI',
  DASH:     'DASHBOARD'
};

const WARNA = {
  primary:  '#1F3864',   // navy
  accent:   '#2E75B6',   // biru
  hijau:    '#548235',
  kuning:   '#BF8F00',
  merah:    '#C00000',
  kelabu:   '#F2F2F2',
  putih:    '#FFFFFF'
};

/* ============================================================
 *  MENU ONOPEN – muncul setiap kali sheet dibuka
 * ============================================================ */
function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('🅵🅼🅼 Dashboard')
      .addItem('🔨 Bina / Kemas Semula Dashboard', 'buildDashboard')
      .addSeparator()
      .addItem('➕ Tambah Interim Baharu',        'promptTambahInterim')
      .addItem('💰 Tambah Claim Bulanan',          'promptTambahClaim')
      .addItem('⭐ Kemaskini CSS Score',           'promptKemasCSS')
      .addItem('⚠️  Kemaskini APD',                'promptKemasAPD')
      .addSeparator()
      .addItem('📊 Bina Semula Carta',             'refreshCharts')
      .addItem('📄 Eksport Dashboard ke PDF',      'exportDashboardPDF')
      .addSeparator()
      .addItem('ℹ️  Tentang',                      'aboutDashboard')
    .addToUi();
}

function aboutDashboard() {
  SpreadsheetApp.getUi().alert(
    'FMM Dashboard v1.0',
    'Dashboard dinamik untuk pengurusan kontrak FMM Kompleks SUK Perlis.\n\n' +
    'Data sumber: 7 tab (CONFIG, INTERIM_HISTORY, CLAIM_BULANAN, BQ_SUMMARY, ' +
    'RNR_TRACKING, CSS_BULANAN, KPI_PRESTASI).\n\n' +
    'Untuk sokongan, rujuk PANDUAN_PEMASANGAN_DASHBOARD.docx',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

/* ============================================================
 *  BUILD DASHBOARD – bina tab DASHBOARD dari kosong
 * ============================================================ */
function buildDashboard() {
  const ss  = SpreadsheetApp.getActive();
  let sh    = ss.getSheetByName(TAB.DASH);
  if (sh) ss.deleteSheet(sh);
  sh = ss.insertSheet(TAB.DASH, 0);          // letak di paling kiri

  sh.setHiddenGridlines(true);
  sh.setColumnWidths(1, 12, 95);
  sh.setRowHeights(1, 80, 22);

  _tajuk(sh);
  _projekInfo(sh);
  _kpiCards(sh);
  _bqTable(sh);
  _rnrRingkas(sh);
  _cssApdTable(sh);
  _placeholderCarta(sh);

  refreshCharts();

  SpreadsheetApp.getActive().setActiveSheet(sh);
  SpreadsheetApp.getUi().alert('✅ Dashboard berjaya dibina / dikemaskini.');
}

/* ---------- Seksyen: Tajuk ---------- */
function _tajuk(sh) {
  sh.getRange('A1:L2').merge()
    .setValue('DASHBOARD PRESTASI FMM\nKOMPLEKS PENTADBIRAN KERAJAAN NEGERI PERLIS')
    .setBackground(WARNA.primary).setFontColor(WARNA.putih)
    .setFontWeight('bold').setFontSize(18)
    .setHorizontalAlignment('center').setVerticalAlignment('middle')
    .setWrap(true);
  sh.setRowHeight(1, 40); sh.setRowHeight(2, 40);

  sh.getRange('A3:L3').merge()
    .setFormula(`="Kemaskini terakhir: " & TEXT(NOW(),"dd mmm yyyy hh:mm") & "   |   Interim Terkini: " & '${TAB.CONFIG}'!B10`)
    .setBackground(WARNA.accent).setFontColor(WARNA.putih)
    .setFontStyle('italic').setHorizontalAlignment('center');
}

/* ---------- Seksyen: Info Projek ---------- */
function _projekInfo(sh) {
  const r0 = 5;
  const labels = [
    ['Nama Projek',    `='${TAB.CONFIG}'!B3`],
    ['No. Kontrak',    `='${TAB.CONFIG}'!B4`],
    ['Kontraktor',     `='${TAB.CONFIG}'!B5`],
    ['Harga Kontrak',  `='${TAB.CONFIG}'!B8`],
    ['Tempoh Kontrak', `='${TAB.CONFIG}'!B9`],
    ['SST (8%)',       `='${TAB.CONFIG}'!B7`]
  ];
  labels.forEach((row, i) => {
    const rowIdx = r0 + i;
    sh.getRange(rowIdx, 1, 1, 2).merge().setValue(row[0])
      .setBackground(WARNA.kelabu).setFontWeight('bold')
      .setHorizontalAlignment('right').setVerticalAlignment('middle');
    sh.getRange(rowIdx, 3, 1, 10).merge().setFormula(row[1])
      .setBackground(WARNA.putih).setHorizontalAlignment('left')
      .setVerticalAlignment('middle').setFontWeight('bold');
  });
  // Format Harga Kontrak & SST sebagai RM
  sh.getRange(r0 + 3, 3).setNumberFormat('"RM "#,##0.00');
  sh.getRange(r0 + 5, 3).setNumberFormat('"RM "#,##0.00');
}

/* ---------- Seksyen: KPI Cards ---------- */
function _kpiCards(sh) {
  const r = 13;
  sh.getRange(r, 1, 1, 12).merge().setValue('📊 PETUNJUK PRESTASI UTAMA')
    .setBackground(WARNA.primary).setFontColor(WARNA.putih)
    .setFontWeight('bold').setFontSize(12).setHorizontalAlignment('center');

  const cards = [
    // [tajuk, formula, format, warna]
    ['Bayaran Terkumpul',
      `=INDEX('${TAB.INTERIM}'!G4:G, COUNTA('${TAB.INTERIM}'!G4:G))`,
      '"RM "#,##0.00', WARNA.hijau],
    ['% Nilai Kerja Dilaksanakan',
      `=INDEX('${TAB.INTERIM}'!H4:H, COUNTA('${TAB.INTERIM}'!H4:H))`,
      '0.00%', WARNA.accent],
    ['Baki Kontrak',
      `='${TAB.CONFIG}'!B8 - INDEX('${TAB.INTERIM}'!G4:G, COUNTA('${TAB.INTERIM}'!G4:G))`,
      '"RM "#,##0.00', WARNA.kuning],
    ['APD Terkumpul',
      `=INDEX('${TAB.KPI}'!D:D, MATCH(999999,'${TAB.KPI}'!D:D,1)+1-1)`,
      '"RM "#,##0.00', WARNA.merah],
    ['CSS Terkini',
      `=INDEX('${TAB.CSS}'!C:C, MATCH(1E+300,'${TAB.CSS}'!C:C))`,
      '0.00"%"', WARNA.hijau],
    ['CSS Purata (12 bulan)',
      `=IFERROR(AVERAGE(OFFSET('${TAB.CSS}'!C4,MAX(0,COUNTA('${TAB.CSS}'!C:C)-13),0,12,1)),0)`,
      '0.00"%"', WARNA.accent]
  ];

  cards.forEach((c, i) => {
    const col = 1 + i * 2;
    // tajuk
    sh.getRange(r + 1, col, 1, 2).merge().setValue(c[0])
      .setBackground(c[3]).setFontColor(WARNA.putih)
      .setFontWeight('bold').setFontSize(10)
      .setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setWrap(true);
    // nilai
    sh.getRange(r + 2, col, 1, 2).merge().setFormula(c[1])
      .setNumberFormat(c[2])
      .setBackground(WARNA.putih).setFontWeight('bold').setFontSize(14)
      .setHorizontalAlignment('center').setVerticalAlignment('middle')
      .setBorder(true, true, true, true, false, false, c[3], SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  });
  sh.setRowHeight(r + 1, 30); sh.setRowHeight(r + 2, 45);
}

/* ---------- Seksyen: Jadual BQ Progress ---------- */
function _bqTable(sh) {
  const r = 18;
  sh.getRange(r, 1, 1, 12).merge().setValue('📋 RINGKASAN BILL OF QUANTITIES (BQ) - STATUS SEMASA')
    .setBackground(WARNA.primary).setFontColor(WARNA.putih)
    .setFontWeight('bold').setFontSize(12).setHorizontalAlignment('center');

  // Header
  const hdr = ['Bill', 'Keterangan', 'Contract (RM)', 'Total Claim (RM)', 'Baki (RM)', '% Workdone', 'Bar Kemajuan'];
  sh.getRange(r + 1, 1).setValue(hdr[0]);
  sh.getRange(r + 1, 2, 1, 3).merge().setValue(hdr[1]);
  sh.getRange(r + 1, 5, 1, 2).merge().setValue(hdr[2]);
  sh.getRange(r + 1, 7, 1, 2).merge().setValue(hdr[3]);
  sh.getRange(r + 1, 9, 1, 1).setValue(hdr[4]);
  sh.getRange(r + 1, 10).setValue(hdr[5]);
  sh.getRange(r + 1, 11, 1, 2).merge().setValue(hdr[6]);
  sh.getRange(r + 1, 1, 1, 12).setBackground(WARNA.accent).setFontColor(WARNA.putih)
    .setFontWeight('bold').setHorizontalAlignment('center');

  // Formula – tarik 12 baris dari BQ_SUMMARY (baris 4-15, termasuk JUMLAH)
  const startBQ = 4;
  const nRow    = 12;
  for (let i = 0; i < nRow; i++) {
    const rr = r + 2 + i;
    sh.getRange(rr, 1).setFormula(`='${TAB.BQ}'!A${startBQ + i}`);
    sh.getRange(rr, 2, 1, 3).merge().setFormula(`='${TAB.BQ}'!B${startBQ + i}`);
    sh.getRange(rr, 5, 1, 2).merge().setFormula(`='${TAB.BQ}'!C${startBQ + i}`).setNumberFormat('#,##0.00');
    sh.getRange(rr, 7, 1, 2).merge().setFormula(`='${TAB.BQ}'!D${startBQ + i}`).setNumberFormat('#,##0.00');
    sh.getRange(rr, 9).setFormula(`='${TAB.BQ}'!E${startBQ + i}`).setNumberFormat('#,##0.00');
    sh.getRange(rr, 10).setFormula(`='${TAB.BQ}'!F${startBQ + i}`).setNumberFormat('0.00%');
    // bar kemajuan menggunakan SPARKLINE
    sh.getRange(rr, 11, 1, 2).merge().setFormula(
      `=SPARKLINE('${TAB.BQ}'!F${startBQ + i},{"charttype","bar";"max",1;"color1","${WARNA.accent}"})`
    );
    if (i === nRow - 1) {   // baris JUMLAH
      sh.getRange(rr, 1, 1, 12).setBackground(WARNA.primary).setFontColor(WARNA.putih).setFontWeight('bold');
    } else {
      sh.getRange(rr, 1, 1, 12).setBackground(i % 2 === 0 ? WARNA.putih : WARNA.kelabu);
    }
  }

  // Conditional formatting untuk % workdone
  const pctRange = sh.getRange(r + 2, 10, nRow - 1, 1);
  const rules = sh.getConditionalFormatRules();
  rules.push(
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberLessThan(0.25).setBackground('#FCE4E4').setRanges([pctRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberBetween(0.25, 0.75).setBackground('#FFF2CC').setRanges([pctRange]).build(),
    SpreadsheetApp.newConditionalFormatRule()
      .whenNumberGreaterThan(0.75).setBackground('#E2EFDA').setRanges([pctRange]).build()
  );
  sh.setConditionalFormatRules(rules);
}

/* ---------- Seksyen: R&R Ringkas ---------- */
function _rnrRingkas(sh) {
  const r = 33;
  sh.getRange(r, 1, 1, 6).merge().setValue('🔧 RINGKASAN R&R TRACKING')
    .setBackground(WARNA.primary).setFontColor(WARNA.putih)
    .setFontWeight('bold').setHorizontalAlignment('center');
  sh.getRange(r, 7, 1, 6).merge().setValue('⚠️ TRENDS KPI / APD')
    .setBackground(WARNA.primary).setFontColor(WARNA.putih)
    .setFontWeight('bold').setHorizontalAlignment('center');

  const rrItems = [
    ['Jumlah Item R&R',        `=COUNTA('${TAB.RNR}'!A4:A)`,           '#,##0'],
    ['Item Selesai',           `=COUNTIF('${TAB.RNR}'!H:H,"Selesai*")`, '#,##0'],
    ['Item Dalam Perlaksanaan',`=COUNTIF('${TAB.RNR}'!H:H,"*Perlaksanaan*")+COUNTIF('${TAB.RNR}'!H:H,"*Dijalankan*")`, '#,##0'],
    ['Item Belum Mula',        `=COUNTIF('${TAB.RNR}'!H:H,"Belum Mula")`,'#,##0'],
    ['Nilai BQ Total',         `=SUM('${TAB.RNR}'!J4:J)`,               '"RM "#,##0.00'],
    ['Nilai Boleh Claim',      `=SUM('${TAB.RNR}'!K4:K)`,               '"RM "#,##0.00'],
    ['KKS (Lebihan) Total',    `=SUM('${TAB.RNR}'!L4:L)`,               '"RM "#,##0.00']
  ];

  const kpiItems = [
    ['APD Bulan Terkini',
      `=INDEX('${TAB.KPI}'!C:C, MATCH(1E+300,'${TAB.KPI}'!D:D))`,
      '"RM "#,##0.00'],
    ['APD Terkumpul',
      `=INDEX('${TAB.KPI}'!D:D, MATCH(1E+300,'${TAB.KPI}'!D:D))`,
      '"RM "#,##0.00'],
    ['Had Maks APD (10% MPV)',
      `='${TAB.CONFIG}'!B8*0.1`,
      '"RM "#,##0.00'],
    ['% APD digunakan',
      `=IFERROR(INDEX('${TAB.KPI}'!D:D, MATCH(1E+300,'${TAB.KPI}'!D:D)) / ('${TAB.CONFIG}'!B8*0.1),0)`,
      '0.0000%'],
    ['Bilangan Bulan Ada Penalti',
      `=COUNTIF('${TAB.KPI}'!C:C,">0")`,
      '#,##0'],
    ['CSS Tertinggi',
      `=MAX('${TAB.CSS}'!C4:C)`,
      '0.00"%"'],
    ['CSS Terendah',
      `=MIN(FILTER('${TAB.CSS}'!C4:C,'${TAB.CSS}'!C4:C>0))`,
      '0.00"%"']
  ];

  rrItems.forEach((it, i) => {
    const rr = r + 1 + i;
    sh.getRange(rr, 1, 1, 4).merge().setValue(it[0])
      .setBackground(WARNA.kelabu).setFontWeight('bold')
      .setHorizontalAlignment('right').setVerticalAlignment('middle');
    sh.getRange(rr, 5, 1, 2).merge().setFormula(it[1])
      .setNumberFormat(it[2]).setBackground(WARNA.putih)
      .setFontWeight('bold').setHorizontalAlignment('center');
  });

  kpiItems.forEach((it, i) => {
    const rr = r + 1 + i;
    sh.getRange(rr, 7, 1, 4).merge().setValue(it[0])
      .setBackground(WARNA.kelabu).setFontWeight('bold')
      .setHorizontalAlignment('right').setVerticalAlignment('middle');
    sh.getRange(rr, 11, 1, 2).merge().setFormula(it[1])
      .setNumberFormat(it[2]).setBackground(WARNA.putih)
      .setFontWeight('bold').setHorizontalAlignment('center');
  });
}

/* ---------- Seksyen: Jadual CSS & APD (bulanan) ---------- */
function _cssApdTable(sh) {
  const r = 42;
  sh.getRange(r, 1, 1, 12).merge().setValue('📈 CSS & APD BULANAN (14 INTERIM TERKINI)')
    .setBackground(WARNA.primary).setFontColor(WARNA.putih)
    .setFontWeight('bold').setHorizontalAlignment('center');

  const hdr = ['Interim', 'Bulan', 'CSS (%)', 'APD (RM)', 'APD Kumulatif (RM)', 'Status'];
  hdr.forEach((h, i) => {
    const col = 1 + i * 2;
    sh.getRange(r + 1, col, 1, 2).merge().setValue(h)
      .setBackground(WARNA.accent).setFontColor(WARNA.putih)
      .setFontWeight('bold').setHorizontalAlignment('center');
  });

  const src = 4;   // baris pertama data
  for (let i = 0; i < 14; i++) {
    const rr = r + 2 + i;
    sh.getRange(rr, 1, 1, 2).merge().setFormula(`='${TAB.KPI}'!A${src + i}`);
    sh.getRange(rr, 3, 1, 2).merge().setFormula(`='${TAB.KPI}'!B${src + i}`);
    sh.getRange(rr, 5, 1, 2).merge().setFormula(`='${TAB.CSS}'!C${src + i}`).setNumberFormat('0.00');
    sh.getRange(rr, 7, 1, 2).merge().setFormula(`='${TAB.KPI}'!C${src + i}`).setNumberFormat('#,##0.00');
    sh.getRange(rr, 9, 1, 2).merge().setFormula(`='${TAB.KPI}'!D${src + i}`).setNumberFormat('#,##0.00');
    sh.getRange(rr, 11, 1, 2).merge().setFormula(
      `=IF('${TAB.KPI}'!C${src + i}>0,"⚠️ Ada Penalti", IF('${TAB.CSS}'!C${src + i}<80,"❌ CSS Rendah","✅ OK"))`
    ).setHorizontalAlignment('center');
    sh.getRange(rr, 1, 1, 12).setBackground(i % 2 === 0 ? WARNA.putih : WARNA.kelabu);
  }
}

/* ---------- Placeholder Carta ---------- */
function _placeholderCarta(sh) {
  const r = 59;
  sh.getRange(r, 1, 1, 12).merge().setValue('📉 VISUALISASI TREND')
    .setBackground(WARNA.primary).setFontColor(WARNA.putih)
    .setFontWeight('bold').setHorizontalAlignment('center');
  sh.setRowHeight(r, 25);
  for (let i = r + 1; i <= r + 20; i++) sh.setRowHeight(i, 22);
}

/* ============================================================
 *  REFRESH CHARTS – bina semula 4 carta atas tab DASHBOARD
 * ============================================================ */
function refreshCharts() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(TAB.DASH);
  if (!sh) { SpreadsheetApp.getUi().alert('Sila bina DASHBOARD dahulu.'); return; }

  // Padam carta sedia ada
  sh.getCharts().forEach(c => sh.removeChart(c));

  const interim = ss.getSheetByName(TAB.INTERIM);
  const css     = ss.getSheetByName(TAB.CSS);
  const bq      = ss.getSheetByName(TAB.BQ);
  const kpi     = ss.getSheetByName(TAB.KPI);

  const nInt = interim.getLastRow() - 3;   // data mula baris 4
  const nCss = css.getRange('A:A').getValues().filter(v => v[0] !== '' && !isNaN(Date.parse(v[0]+' 2025'))||v[0]).length;

  // --- Carta 1: Trend Bayaran Terkumpul ---
  const chart1 = sh.newChart()
    .setChartType(Charts.ChartType.COMBO)
    .addRange(interim.getRange(3, 2, nInt + 1, 1))   // Bulan
    .addRange(interim.getRange(3, 3, nInt + 1, 1))   // Bayaran Diperakukan
    .addRange(interim.getRange(3, 7, nInt + 1, 1))   // Terkumpul
    .setPosition(60, 1, 0, 0)
    .setOption('title', 'Trend Bayaran Interim & Kumulatif')
    .setOption('titleTextStyle', { fontSize: 13, bold: true })
    .setOption('width',  620).setOption('height', 320)
    .setOption('legend', { position: 'bottom' })
    .setOption('vAxes', { 0: { format: '#,##0' } })
    .setOption('series', {
      0: { type: 'bars',  color: WARNA.accent },
      1: { type: 'line',  color: WARNA.merah, lineWidth: 3 }
    })
    .build();
  sh.insertChart(chart1);

  // --- Carta 2: Trend CSS Bulanan ---
  const chart2 = sh.newChart()
    .setChartType(Charts.ChartType.LINE)
    .addRange(css.getRange(3, 1, nInt + 1, 1))
    .addRange(css.getRange(3, 3, nInt + 1, 1))
    .setPosition(60, 7, 0, 0)
    .setOption('title', 'Trend CSS Score Bulanan (%)')
    .setOption('titleTextStyle', { fontSize: 13, bold: true })
    .setOption('width', 620).setOption('height', 320)
    .setOption('vAxis', { minValue: 70, maxValue: 100, format: '0.0' })
    .setOption('colors', [WARNA.hijau])
    .setOption('pointSize', 6)
    .setOption('legend', { position: 'none' })
    .build();
  sh.insertChart(chart2);

  // --- Carta 3: BQ Utilization by Bill ---
  const chart3 = sh.newChart()
    .setChartType(Charts.ChartType.BAR)
    .addRange(bq.getRange(4, 2, 11, 1))          // Keterangan
    .addRange(bq.getRange(4, 4, 11, 1))          // Total Claim
    .addRange(bq.getRange(4, 5, 11, 1))          // Baki
    .setPosition(78, 1, 0, 0)
    .setOption('title', 'Contract vs Claim mengikut Bill BQ')
    .setOption('titleTextStyle', { fontSize: 13, bold: true })
    .setOption('width', 620).setOption('height', 380)
    .setOption('isStacked', true)
    .setOption('legend', { position: 'bottom' })
    .setOption('colors', [WARNA.accent, WARNA.kelabu])
    .build();
  sh.insertChart(chart3);

  // --- Carta 4: APD Kumulatif ---
  const chart4 = sh.newChart()
    .setChartType(Charts.ChartType.AREA)
    .addRange(kpi.getRange(4, 2, 14, 1))
    .addRange(kpi.getRange(4, 4, 14, 1))
    .setPosition(78, 7, 0, 0)
    .setOption('title', 'APD Kumulatif (RM)')
    .setOption('titleTextStyle', { fontSize: 13, bold: true })
    .setOption('width', 620).setOption('height', 380)
    .setOption('colors', [WARNA.merah])
    .setOption('legend', { position: 'none' })
    .build();
  sh.insertChart(chart4);
}

/* ============================================================
 *  DATA ENTRY – prompt UI untuk kemas data bulanan
 * ============================================================ */
function promptTambahInterim() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.INTERIM);
  const nextNo   = sh.getLastRow() - 2;   // baris data mula baris 4
  const bulan    = ui.prompt('Bulan (cth: OGOS 2026)').getResponseText();
  const bayaran  = parseFloat(ui.prompt(`Bayaran Diperakukan Interim ${nextNo} (RM)`).getResponseText());
  if (isNaN(bayaran)) { ui.alert('Nilai bayaran tidak sah.'); return; }
  const wjp      = bayaran * 0.10;
  const netto    = bayaran - wjp;
  const sst      = netto * (8/108);         // SST 8% pada nilai kerja
  const terkumpulPrev = sh.getRange(sh.getLastRow(), 7).getValue() || 0;
  const terkumpul     = terkumpulPrev + bayaran;
  const kontrak       = SpreadsheetApp.getActive().getSheetByName(TAB.CONFIG).getRange('B8').getValue();
  const pctKerja      = terkumpul / kontrak;

  sh.appendRow([nextNo, bulan, bayaran, wjp, netto, sst, terkumpul, pctKerja]);
  sh.getRange(sh.getLastRow(), 3, 1, 5).setNumberFormat('#,##0.00');
  sh.getRange(sh.getLastRow(), 8).setNumberFormat('0.00%');
  SpreadsheetApp.getActive().getSheetByName(TAB.CONFIG).getRange('B10').setValue(nextNo);
  refreshCharts();
  ui.alert(`✅ Interim ${nextNo} (${bulan}) berjaya ditambah.\nTerkumpul: RM ${terkumpul.toLocaleString('en-MY',{minimumFractionDigits:2})}`);
}

function promptTambahClaim() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.CLAIM);
  const nextNo = sh.getLastRow() - 2;
  const bulan  = ui.prompt('Bulan (cth: OGOS 2026)').getResponseText();

  const labels = ['Preliminaries','C1 Civil','C2 Mech','C3 Elec','C4 Landscape','C5 CMMS','D1 R&R Civil','D2 R&R Mech','D3 R&R Elec','E Prov Sum'];
  const nilai = [];
  for (let l of labels) {
    const v = parseFloat(ui.prompt(`${l} (RM)`).getResponseText());
    nilai.push(isNaN(v) ? 0 : v);
  }
  const jumlah = nilai.reduce((a,b)=>a+b, 0);
  sh.appendRow([nextNo, bulan, ...nilai, jumlah]);
  sh.getRange(sh.getLastRow(), 3, 1, 11).setNumberFormat('#,##0.00');
  refreshCharts();
  ui.alert(`✅ Claim ${bulan} berjaya ditambah. Jumlah: RM ${jumlah.toLocaleString('en-MY',{minimumFractionDigits:2})}`);
}

function promptKemasCSS() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.CSS);
  const bulan = ui.prompt('Bulan (cth: OGO 2026)').getResponseText();
  const tempoh = ui.prompt('Tempoh (cth: Ogo 2026)').getResponseText();
  const skor   = parseFloat(ui.prompt('CSS Score (%)').getResponseText());
  if (isNaN(skor)) { ui.alert('Skor tidak sah.'); return; }
  const cat    = ui.prompt('Catatan (cth: Bulan 15)').getResponseText();
  sh.appendRow([bulan, tempoh, skor, cat]);
  sh.getRange(sh.getLastRow(), 3).setNumberFormat('0.00');
  refreshCharts();
  ui.alert(`✅ CSS ${bulan}: ${skor}% berjaya ditambah.`);
}

function promptKemasAPD() {
  const ui = SpreadsheetApp.getUi();
  const sh = SpreadsheetApp.getActive().getSheetByName(TAB.KPI);
  const interim = sh.getLastRow() - 2;
  const bulan   = ui.prompt(`Bulan Interim ${interim} (cth: OGOS 2026)`).getResponseText();
  const apd     = parseFloat(ui.prompt('APD Bulan Ini (RM)').getResponseText());
  if (isNaN(apd)) { ui.alert('Nilai tidak sah.'); return; }
  const kum     = (sh.getRange(sh.getLastRow(), 4).getValue() || 0) + apd;
  const cat     = apd > 0 ? ui.prompt('Catatan penalti (cth: bahagian safety)').getResponseText() : 'Tiada penalti';
  sh.appendRow([interim, bulan, apd, kum, cat]);
  sh.getRange(sh.getLastRow(), 3, 1, 2).setNumberFormat('#,##0.00');
  refreshCharts();
  ui.alert(`✅ APD Interim ${interim}: RM ${apd.toFixed(2)} berjaya ditambah.`);
}

/* ============================================================
 *  EKSPORT DASHBOARD KE PDF
 * ============================================================ */
function exportDashboardPDF() {
  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(TAB.DASH);
  if (!sh) { SpreadsheetApp.getUi().alert('Sila bina DASHBOARD dahulu.'); return; }

  const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() +
              '/export?format=pdf' +
              '&gid=' + sh.getSheetId() +
              '&portrait=false' +
              '&size=A3' +
              '&fitw=true' +
              '&gridlines=false' +
              '&printtitle=false' +
              '&sheetnames=false' +
              '&pagenum=CENTER' +
              '&fzr=false';
  const params = { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } };
  const blob   = UrlFetchApp.fetch(url, params).getBlob()
    .setName(`FMM_Dashboard_${Utilities.formatDate(new Date(),'GMT+8','yyyyMMdd_HHmm')}.pdf`);
  const folder = DriveApp.getRootFolder();
  const file   = folder.createFile(blob);
  SpreadsheetApp.getUi().alert(
    '📄 PDF Dashboard tersimpan di Google Drive:\n\n' + file.getUrl()
  );
}
